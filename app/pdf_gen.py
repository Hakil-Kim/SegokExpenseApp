from __future__ import annotations

import io
import logging
import os
import secrets
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

logger = logging.getLogger("segok.pdf")

from PIL import Image, ImageDraw, ImageFont, ImageOps
from pypdf import PdfReader, PdfWriter
from pypdf.constants import UserAccessPermissions

try:
    import pillow_heif

    pillow_heif.register_heif_opener()
except Exception:
    pass

# A4 세로 (150 DPI): 210mm x 297mm -> 1240 x 1754 px
A4_WIDTH_PX = 1240
A4_HEIGHT_PX = 1754
A4_DPI = 150.0

APP_DIR = Path(__file__).resolve().parent
WIN_XLSX_TO_PDF_PS1 = APP_DIR / "xlsx_to_pdf.ps1"

KOREAN_FONT_CANDIDATES = [
    r"C:\Windows\Fonts\malgun.ttf",
    r"C:\Windows\Fonts\malgunbd.ttf",
    r"C:\Windows\Fonts\gulim.ttc",
    r"C:\Windows\Fonts\batang.ttc",
    "/System/Library/Fonts/AppleSDGothicNeo.ttc",
    "/System/Library/Fonts/Supplemental/AppleGothic.ttf",
    "/Library/Fonts/Arial Unicode.ttf",
]


def find_ieumoffice_cli() -> str:
    """ieumoffice CLI 실행 경로를 찾는다 (Windows: ieumoffice.cmd / macOS: ieumoffice)."""
    if sys.platform == "win32":
        for name in ("ieumoffice.cmd", "ieumoffice.exe", "ieumoffice"):
            found = shutil.which(name)
            if found:
                return found

        launcher_file = Path.home() / ".ieumoffice" / "launcher"
        if launcher_file.exists():
            launcher_dir = launcher_file.read_text(encoding="utf-8", errors="ignore").strip()
            if launcher_dir:
                for name in ("ieumoffice.cmd", "ieumoffice.exe", "ieumoffice"):
                    candidate = Path(launcher_dir) / name
                    if candidate.exists():
                        return str(candidate)

        local_app = Path(os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local")))
        for candidate in (
            local_app / "Programs" / "IeumOffice" / "resources" / "cli" / "ieumoffice.cmd",
            Path(r"C:\Program Files\IeumOffice\resources\cli\ieumoffice.cmd"),
            Path(r"C:\Program Files (x86)\IeumOffice\resources\cli\ieumoffice.cmd"),
        ):
            if candidate.exists():
                return str(candidate)

        raise RuntimeError(
            "ieumoffice CLI를 찾을 수 없습니다. IeumOffice가 설치되어 있는지 확인해 주세요."
        )

    found = shutil.which("ieumoffice")
    if found:
        return found

    launcher_file = Path.home() / ".ieumoffice" / "launcher"
    if launcher_file.exists():
        launcher_dir = launcher_file.read_text(encoding="utf-8").strip()
        if launcher_dir:
            candidate = Path(launcher_dir) / "ieumoffice"
            if candidate.exists():
                return str(candidate)

    for candidate in (
        Path.home() / ".local" / "bin" / "ieumoffice",
        Path("/Applications/IeumOffice.app/Contents/Resources/cli/ieumoffice"),
    ):
        if candidate.exists():
            return str(candidate)

    raise RuntimeError(
        "ieumoffice CLI를 찾을 수 없습니다. IeumOffice 앱이 설치되어 있는지 확인해 주세요."
    )


def _run_ieumoffice_convert(cli: str, xlsx_path: Path, pdf_path: Path) -> None:
    """ieumoffice CLI로 엑셀(.xlsx)을 PDF로 변환한다."""
    cmd = [
        cli,
        "convert",
        str(xlsx_path),
        "--to",
        "pdf",
        "--out",
        str(pdf_path),
        "--force",
        "--json",
    ]
    if sys.platform == "win32" and cli.lower().endswith((".cmd", ".bat")):
        cmd = [os.environ.get("COMSPEC", "cmd.exe"), "/c", *cmd]

    env = os.environ.copy()
    if sys.platform != "win32":
        local_bin = str(Path.home() / ".local" / "bin")
        if local_bin not in env.get("PATH", ""):
            env["PATH"] = f"{local_bin}:{env.get('PATH', '')}"

    proc = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=180,
        env=env,
    )
    if proc.returncode != 0 or not pdf_path.exists():
        err_msg = (proc.stderr or proc.stdout or "").strip()
        raise RuntimeError(f"IeumOffice PDF 변환 실패 (exit={proc.returncode}): {err_msg[:300]}")


def _convert_xlsx_to_pdf_windows_excel(xlsx_path: Path, pdf_path: Path) -> None:
    """Windows에 설치된 Microsoft Excel COM 자동화로 엑셀(.xlsx)을 PDF로 변환한다."""
    if not WIN_XLSX_TO_PDF_PS1.exists():
        raise FileNotFoundError(f"Excel PDF 변환 스크립트를 찾을 수 없습니다: {WIN_XLSX_TO_PDF_PS1}")

    proc = subprocess.run(
        [
            "powershell.exe",
            "-NoProfile",
            "-NonInteractive",
            "-STA",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(WIN_XLSX_TO_PDF_PS1),
            "-XlsxPath",
            str(xlsx_path.resolve()),
            "-PdfPath",
            str(pdf_path.resolve()),
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
    )
    if proc.returncode != 0 or not pdf_path.exists():
        err_msg = (proc.stderr or proc.stdout or "").strip()
        raise RuntimeError(f"Microsoft Excel PDF 변환 실패 (exit={proc.returncode}): {err_msg[:300]}")


def _convert_xlsx_to_pdf_libreoffice(xlsx_path: Path, pdf_path: Path) -> None:
    """LibreOffice(soffice)가 설치된 경우 폴백으로 PDF 변환을 수행한다."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        for candidate in (
            Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
            Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        ):
            if candidate.exists():
                soffice = str(candidate)
                break
    if not soffice:
        raise FileNotFoundError("LibreOffice(soffice)를 찾을 수 없습니다.")

    with tempfile.TemporaryDirectory() as tmpdir:
        proc = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmpdir, str(xlsx_path)],
            capture_output=True,
            text=True,
            timeout=120,
        )
        generated = Path(tmpdir) / f"{xlsx_path.stem}.pdf"
        if proc.returncode != 0 or not generated.exists():
            err_msg = (proc.stderr or proc.stdout or "").strip()
            raise RuntimeError(f"LibreOffice PDF 변환 실패: {err_msg[:300]}")
        shutil.copy2(generated, pdf_path)


def convert_xlsx_to_pdf(xlsx_path: Path, pdf_path: Path) -> None:
    """OS에 맞는 엔진(Windows: IeumOffice -> LibreOffice -> Excel / macOS: IeumOffice)으로 엑셀을 PDF로 변환한다."""
    if sys.platform == "win32":
        errors: list[str] = []
        # 1순위: IeumOffice CLI (headless, 팝업/좀비 프로세스 없음)
        try:
            cli = find_ieumoffice_cli()
            _run_ieumoffice_convert(cli, xlsx_path, pdf_path)
            logger.info("PDF 변환 성공 (IeumOffice): %s", xlsx_path.name)
            return
        except Exception as e:
            logger.warning("IeumOffice PDF 변환 실패 (%s): %s", xlsx_path.name, e)
            errors.append(f"IeumOffice: {e}")

        # 2순위: LibreOffice
        try:
            _convert_xlsx_to_pdf_libreoffice(xlsx_path, pdf_path)
            logger.info("PDF 변환 성공 (LibreOffice): %s", xlsx_path.name)
            return
        except Exception as e:
            logger.warning("LibreOffice PDF 변환 실패 (%s): %s", xlsx_path.name, e)
            errors.append(f"LibreOffice: {e}")

        # 3순위: Microsoft Excel COM
        try:
            _convert_xlsx_to_pdf_windows_excel(xlsx_path, pdf_path)
            logger.info("PDF 변환 성공 (Excel COM): %s", xlsx_path.name)
            return
        except Exception as e:
            logger.error("Excel COM PDF 변환 실패 (%s): %s", xlsx_path.name, e)
            errors.append(f"Excel: {e}")

        err_summary = "엑셀→PDF 변환에 실패했습니다. (" + " / ".join(errors) + ")"
        logger.error(err_summary)
        raise RuntimeError(err_summary)

    cli = find_ieumoffice_cli()
    _run_ieumoffice_convert(cli, xlsx_path, pdf_path)


def _load_korean_font(size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    for path in KOREAN_FONT_CANDIDATES:
        if Path(path).exists():
            try:
                return ImageFont.truetype(path, size=size)
            except Exception:
                continue
    return ImageFont.load_default()


def _open_receipt_image(image_path: Path) -> Image.Image:
    """영수증 이미지를 열어 EXIF 회전을 보정하고 RGB로 반환한다."""
    try:
        with Image.open(image_path) as im:
            im = ImageOps.exif_transpose(im)
            return im.convert("RGB")
    except Exception as orig_err:
        if sys.platform == "darwin":
            # HEIC 등 Pillow 기본 디코더가 열지 못하는 포맷은 macOS sips로 PNG 변환 후 로드
            with tempfile.TemporaryDirectory() as tmpdir:
                converted = Path(tmpdir) / "converted.png"
                proc = subprocess.run(
                    ["sips", "-s", "format", "png", str(image_path), "--out", str(converted)],
                    capture_output=True,
                    text=True,
                    timeout=30,
                )
                if proc.returncode != 0 or not converted.exists():
                    raise RuntimeError(f"영수증 이미지를 읽을 수 없습니다: {image_path.name}")
                with Image.open(converted) as im:
                    im = ImageOps.exif_transpose(im)
                    return im.convert("RGB")
        raise RuntimeError(
            f"영수증 이미지를 읽을 수 없습니다 ({image_path.name}): {orig_err}"
        )


def render_receipt_page_pdf_bytes(image_path: Path, caption: str) -> bytes:
    """A4 세로 1페이지에 상단 캡션 + 영수증 이미지를 비율 유지해 배치한 PDF 바이트를 생성한다."""
    canvas = Image.new("RGB", (A4_WIDTH_PX, A4_HEIGHT_PX), "white")
    draw = ImageDraw.Draw(canvas)

    margin_x = 70
    margin_top = 60
    margin_bottom = 70
    header_height = 68

    # 상단 캡션 영역
    font = _load_korean_font(size=26)
    draw.rectangle(
        [(margin_x, margin_top), (A4_WIDTH_PX - margin_x, margin_top + header_height)],
        fill="#f8fafc",
        outline="#cbd5e1",
        width=2,
    )
    draw.text(
        (margin_x + 20, margin_top + 18),
        caption,
        fill="#0f172a",
        font=font,
    )

    # 이미지 배치 영역
    img_top = margin_top + header_height + 28
    avail_w = A4_WIDTH_PX - margin_x * 2
    avail_h = A4_HEIGHT_PX - img_top - margin_bottom

    receipt_img = _open_receipt_image(image_path)
    src_w, src_h = receipt_img.size
    if src_w > 0 and src_h > 0:
        scale = min(avail_w / src_w, avail_h / src_h)
        new_w = max(1, int(round(src_w * scale)))
        new_h = max(1, int(round(src_h * scale)))
        resized = receipt_img.resize((new_w, new_h), Image.Resampling.LANCZOS)

        paste_x = margin_x + (avail_w - new_w) // 2
        paste_y = img_top + (avail_h - new_h) // 2
        canvas.paste(resized, (paste_x, paste_y))

        # 얇은 테두리로 영수증 경계 구분
        draw.rectangle(
            [(paste_x - 1, paste_y - 1), (paste_x + new_w, paste_y + new_h)],
            outline="#e2e8f0",
            width=1,
        )

    buf = io.BytesIO()
    canvas.save(buf, format="PDF", resolution=A4_DPI)
    return buf.getvalue()


def _resolve_upload_image(image_url: str, upload_dir: Path) -> Path | None:
    """'/uploads/xxxx.png' 형태의 URL을 안전한 로컬 업로드 경로로 해석한다."""
    if not image_url:
        return None
    name = Path(image_url).name
    if not name:
        return None
    candidate = upload_dir / name
    if candidate.exists() and candidate.is_file():
        return candidate
    return None


def build_expenditure_pdf_with_receipts(
    xlsx_path: Path,
    pdf_out_path: Path,
    items: list[dict[str, Any]],
    upload_dir: Path,
) -> int:
    """
    지출결의서(.xlsx)를 PDF로 변환한 뒤(빈 시트 페이지 제외),
    각 항목의 영수증 증빙 이미지를 1페이지에 1장씩 뒤에 붙여 합본 PDF를 생성한다.
    Returns: 총 페이지 수
    """
    with tempfile.TemporaryDirectory() as tmpdir:
        base_pdf = Path(tmpdir) / "base_expenditure.pdf"
        convert_xlsx_to_pdf(xlsx_path, base_pdf)

        writer = PdfWriter()
        base_reader = PdfReader(str(base_pdf))
        for idx, page in enumerate(base_reader.pages):
            text = (page.extract_text() or "").strip()
            has_images = len(page.images) > 0
            # 1페이지는 항상 유지, 이후 완전 빈 페이지(Sheet2/Sheet3 등)는 제외
            if idx == 0 or text or has_images:
                writer.add_page(page)

        # 영수증 이미지가 있는 항목만 순서대로 1페이지씩 추가
        attached_entries: list[tuple[Path, dict[str, Any]]] = []
        for it in items:
            img_path = _resolve_upload_image(str(it.get("image_url") or ""), upload_dir)
            if img_path is not None:
                attached_entries.append((img_path, it))

        total_imgs = len(attached_entries)
        for img_idx, (img_path, it) in enumerate(attached_entries, start=1):
            parts = [f"[증빙 {img_idx}/{total_imgs}]"]
            pay_date = str(it.get("payment_date") or "").strip()
            if pay_date:
                parts.append(pay_date)
            amt = int(it.get("amount") or 0)
            parts.append(f"{amt:,}원")
            desc = str(it.get("description") or "").strip()
            acc = str(it.get("account_name") or "").strip()
            if desc:
                parts.append(desc)
            elif acc:
                parts.append(acc)

            caption = " · ".join(parts)
            if len(caption) > 62:
                caption = caption[:61] + "…"

            page_pdf_bytes = render_receipt_page_pdf_bytes(img_path, caption)
            img_reader = PdfReader(io.BytesIO(page_pdf_bytes))
            for p in img_reader.pages:
                writer.add_page(p)

        # 열기 비밀번호 없이 조회·인쇄만 허용하고, 편집·수정·주석·페이지 조합·텍스트 복사 차단
        writer.encrypt(
            user_password="",
            owner_password=secrets.token_urlsafe(24),
            algorithm="RC4-128",
            permissions_flag=(
                UserAccessPermissions.PRINT
                | UserAccessPermissions.PRINT_TO_REPRESENTATION
            ),
        )

        pdf_out_path.parent.mkdir(parents=True, exist_ok=True)
        with open(pdf_out_path, "wb") as f:
            writer.write(f)

        return len(writer.pages)
