import json
import logging
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

from PIL import Image, ImageEnhance, ImageOps

logger = logging.getLogger("segok.ocr")

try:
    import pillow_heif

    pillow_heif.register_heif_opener()
except Exception:
    pass

APP_DIR = Path(__file__).resolve().parent
OCR_BIN = APP_DIR / "vision_ocr"
WIN_OCR_PS1 = APP_DIR / "win_ocr.ps1"
WIN_OCR_MAX_DIM = 2500

SKIP_MERCHANT_PATTERNS = [
    r"^\d*\s*NH농협카드$",
    r"^신한카드$",
    r"^삼성카드$",
    r"^현대카드$",
    r"^국민카드$",
    r"^KB국민카드$",
    r"^롯데카드$",
    r"^하나카드$",
    r"^우리카드$",
    r"^BC카드$",
    r"^비씨카드$",
    r"^상세\s*금액$",
    r"^결제\s*정보$",
    r"^승인\s*내역$",
    r"^이용\s*내역$",
    r"^카드\s*매출전표$",
]


def _crop_white_margins(im: Image.Image, threshold: int = 245) -> Image.Image:
    """OCR 전 불필요한 상하좌우 흰 여백(특히 롯데카드 하단 공백)을 잘라낸다."""
    gray = im.convert("L")
    # threshold 미만(글자/내용)을 255, 흰 배경을 0으로 마스크 생성
    mask = gray.point(lambda p: 255 if p < threshold else 0)
    bbox = mask.getbbox()
    if not bbox:
        return im
    w, h = im.size
    pad = max(8, int(w * 0.02))
    left = max(0, bbox[0] - pad)
    top = max(0, bbox[1] - pad)
    right = min(w, bbox[2] + pad)
    bottom = min(h, bbox[3] + pad)
    return im.crop((left, top, right, bottom))


def _run_windows_ocr(image_path: str) -> list[str]:
    if not WIN_OCR_PS1.exists():
        raise FileNotFoundError(f"Windows OCR 스크립트를 찾을 수 없습니다: {WIN_OCR_PS1}")

    target_path = Path(image_path).resolve()
    tmp_file: Path | None = None

    try:
        # 1) 흰 여백 제거 -> 2) 저해상도(폭<900px) 최대 2.5배 확대 / 초대형(>2500px) 축소
        try:
            with Image.open(target_path) as raw_im:
                im = ImageOps.exif_transpose(raw_im).convert("RGB")
                im = _crop_white_margins(im)
                w, h = im.size
                if w < 900:
                    scale = min(2.5, WIN_OCR_MAX_DIM / float(max(w, h)))
                    if scale > 1.05:
                        im = im.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.Resampling.LANCZOS)
                        im = ImageEnhance.Sharpness(im).enhance(1.3)
                elif max(w, h) > WIN_OCR_MAX_DIM:
                    scale = WIN_OCR_MAX_DIM / float(max(w, h))
                    im = im.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.Resampling.LANCZOS)
                fd, tmp_name = tempfile.mkstemp(suffix=".png", prefix="win_ocr_")
                os.close(fd)
                tmp_file = Path(tmp_name)
                im.save(tmp_file, format="PNG")
                target_path = tmp_file
        except Exception:
            pass

        proc = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(WIN_OCR_PS1),
                "-ImagePath",
                str(target_path),
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=45,
        )
        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout).strip()
            raise RuntimeError(f"Windows 내장 OCR 실행 실패 (code {proc.returncode}): {err}")

        raw_out = (proc.stdout or "").strip()
        if not raw_out:
            return []
        data = json.loads(raw_out)
        lines = data.get("lines", [])
        if isinstance(lines, str):
            return [lines] if lines else []
        return list(lines)
    finally:
        if tmp_file is not None and tmp_file.exists():
            try:
                tmp_file.unlink()
            except Exception:
                pass


def run_vision_ocr(image_path: str) -> list[str]:
    if not os.path.exists(image_path):
        raise FileNotFoundError(f"이미지 파일을 찾을 수 없습니다: {image_path}")

    if sys.platform == "win32":
        return _run_windows_ocr(image_path)

    if not OCR_BIN.exists():
        raise FileNotFoundError(f"OCR 실행 파일을 찾을 수 없습니다: {OCR_BIN}")

    proc = subprocess.run(
        [str(OCR_BIN), image_path],
        capture_output=True,
        text=True,
        timeout=30,
    )
    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout).strip()
        raise RuntimeError(f"OCR 실행 실패 (code {proc.returncode}): {err}")

    data = json.loads(proc.stdout)
    return data.get("lines", [])


def extract_amount(lines: list[str]) -> int | None:
    """결제 총액을 추출한다. Windows OCR의 쉼표 주변 공백('161, 700 원')까지 허용한다."""
    amounts: list[int] = []
    for line in lines:
        for m in re.finditer(r"(\d{1,3}(?:\s*,\s*\d{3})+|\d+)\s*원", line):
            cleaned = re.sub(r"[\s,]", "", m.group(1))
            val = int(cleaned)
            if val > 0:
                amounts.append(val)
    if not amounts:
        return None
    # 카드 영수증에서 합계(총액)는 항상 공급가액·부가세보다 크거나 같으며 보통 최상단에 위치
    return max(amounts)


def extract_date(lines: list[str]) -> str | None:
    """거래일자를 YYYY-MM-DD 형식으로 추출한다. Windows OCR의 공백/점 생략 및 시간 밀착 출력까지 지원한다."""
    full_text = "\n".join(lines)

    # 1) 4자리 연도 + 구분자 2개: 2026.10.19 / 2026. 10. 19 / 2026-10-19 / 2026,10.19
    for m in re.finditer(r"(20\d{2})\s*[.,\-/년]\s*(\d{1,2})\s*[.,\-/월]\s*(\d{1,2})", full_text):
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 2020 <= y <= 2035 and 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"

    # 2) 4자리 연도 + 점 일부 생략 + 시간 밀착 (예: 2026.1109094107, 202611.01190524, 2026.110822•각018)
    for m in re.finditer(
        r"(?<!\d)(20\d{2})\s*[.,\-/]?\s*(0[1-9]|1[0-2])\s*[.,\-/]?\s*(0[1-9]|[12]\d|3[01])(?=\D|\d{2,6}(?:\D|$))",
        full_text,
    ):
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 2020 <= y <= 2035 and 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"

    # 3) 2자리 연도 + 구분자 2개: 26.10.18 19:48 / 26. 10. 18
    for m2 in re.finditer(
        r"(?<!\d)(2\d)\s*[.,\-/]\s*(\d{1,2})\s*[.,\-/]\s*(\d{1,2})(?:\s+\d{1,2}\s*:\s*\d{2})?",
        full_text,
    ):
        y, mo, d = 2000 + int(m2.group(1)), int(m2.group(2)), int(m2.group(3))
        if 2020 <= y <= 2035 and 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"

    # 4) 2자리 연도 + 점 일부 생략 + 시각 밀착/동반 (예: 26.11122145, 2611.12 21:45, 26 11 13 11:31)
    for m3 in re.finditer(
        r"(?<!\d)(2\d)\s*[.,\-/]?\s*(0[1-9]|1[0-2])\s*[.,\-/]?\s*(0[1-9]|[12]\d|3[01])\s*(?:[01]\d|2[0-3])\s*:?\s*[0-5]\d(?!\d)",
        full_text,
    ):
        y, mo, d = 2000 + int(m3.group(1)), int(m3.group(2)), int(m3.group(3))
        if 2020 <= y <= 2035 and 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"

    # 5) 공백으로만 구분된 4자리 연도 날짜 (예: 2026 11 12)
    for m4 in re.finditer(r"(?<!\d)(20\d{2})\s+(\d{1,2})\s+(\d{1,2})(?!\d)", full_text):
        y, mo, d = int(m4.group(1)), int(m4.group(2)), int(m4.group(3))
        if 2020 <= y <= 2035 and 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"

    return None


def extract_card_last_digits(lines: list[str]) -> str | None:
    """카드번호 끝 3~4자리를 추출한다."""
    full_text = "\n".join(lines)
    # 패턴 1: 5520-14••-••••-4892, 9411 - **** - **** - 8875 등
    m = re.search(
        r"\d{4}\s*[-.\s]\s*[0-9*•·●xX]{1,4}\s*[-.\s]\s*[0-9*•·●xX]{2,4}\s*[-.\s]\s*(\d{3,4})\b",
        full_text,
    )
    if m:
        return m.group(1)

    # 패턴 2: (*811) 또는 ( * 811 )
    m2 = re.search(r"\(\s*[*•·]+\s*(\d{3,4})\s*\)", full_text)
    if m2:
        return m2.group(1)

    # 패턴 3: ****-1234 또는 **** - 1234
    m3 = re.search(r"[*•·]{3,4}\s*[-.\s]\s*(\d{3,4})\b", full_text)
    if m3:
        return m3.group(1)

    return None


def extract_merchant(lines: list[str]) -> str:
    """가맹점명을 추출한다."""
    for line in lines[:5]:
        s = line.strip()
        if not s:
            continue
        if re.search(r"^\d[\d,]*\s*원$", s):
            continue
        if re.search(r"^\d{2,4}[.\-/]\d{1,2}[.\-/]\d{1,2}", s):
            continue
        if any(re.match(pat, s) for pat in SKIP_MERCHANT_PATTERNS):
            continue
        return s
    return ""


def extract_approval_number(lines: list[str]) -> str | None:
    """영수증 승인번호(보통 7~9자리 숫자)를 추출한다."""
    # 1) '승인번호' 라벨과 같은 줄에 숫자가 있는 경우
    label_idx = -1
    for i, line in enumerate(lines):
        if re.search(r"승인\s*번호", line):
            label_idx = i
            m = re.search(r"승인\s*번호\D*(\d{6,10})\b", line)
            if m:
                return m.group(1)
            break

    # 2) 카드 앱 캡처처럼 라벨 묶음 뒤에 값 묶음이 따로 나오는 경우
    search_lines = lines[label_idx + 1 :] if label_idx >= 0 else lines
    for line in search_lines:
        s = line.strip()
        # 순수 7~9자리 숫자 (날짜/전화번호/카드번호 패턴 제외)
        if re.fullmatch(r"\d{7,9}", s):
            return s

    # 3) 줄 내부에 독립된 8자리 승인번호가 있는 경우 (날짜 2026xxxx 제외)
    for line in search_lines:
        for m in re.finditer(r"(?<![\d\-./*•])(\d{8})(?![\d\-./*•])", line):
            val = m.group(1)
            if not val.startswith(("202", "203", "199")):
                return val
    return None


def parse_receipt(image_path: str, card_owner_map: dict[str, str] | None = None) -> dict[str, Any]:
    lines = run_vision_ocr(image_path)
    amount = extract_amount(lines)
    payment_date = extract_date(lines)
    card_last4 = extract_card_last_digits(lines)
    merchant = extract_merchant(lines)
    approval_no = extract_approval_number(lines)

    if not payment_date:
        logger.warning("OCR 날짜 미인식: %s | lines_count=%d", Path(image_path).name, len(lines))
        print(f"[OCR 날짜 미인식] {Path(image_path).name} | lines={lines}", flush=True)

    matched_owner = ""
    if card_last4 and card_owner_map:
        matched_owner = card_owner_map.get(card_last4, "")

    return {
        "merchant": merchant,
        "amount": amount or 0,
        "payment_date": payment_date or "",
        "card_last4": card_last4 or "",
        "approval_no": approval_no or "",
        "matched_owner": matched_owner,
        "raw_lines": lines,
    }
