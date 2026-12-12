from __future__ import annotations

import datetime
import hashlib
import json
import logging
from logging.handlers import RotatingFileHandler
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import unicodedata
import uuid
import zipfile
from pathlib import Path
from typing import Any

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from app.excel_gen import (
    extract_confirmed_budget_deposits,
    generate_budget_execution_sheet,
    generate_expenditure_resolution,
    number_to_korean_accounting,
)
from app.ocr import parse_receipt
from app.pdf_gen import build_expenditure_pdf_with_receipts
from app.updater import apply_update, check_for_updates, read_local_version_info

APP_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = APP_DIR.parent
DATA_DIR = APP_DIR / "data"
UPLOAD_DIR = APP_DIR / "uploads"
STATIC_DIR = APP_DIR / "static"
OUTPUT_DIR = PROJECT_ROOT / "output"
RECEIPT_FOLDER = PROJECT_ROOT / "영수증"
LOGS_DIR = PROJECT_ROOT / "logs"
LOG_FILE = LOGS_DIR / "app.log"
RESTART_FLAG_PATH = PROJECT_ROOT / ".restart_requested"
SERVER_BOOT_ID = uuid.uuid4().hex[:12]
CONFIG_PATH = DATA_DIR / "config.json"
DRAFT_PATH = DATA_DIR / "draft.json"

for d in (DATA_DIR, UPLOAD_DIR, STATIC_DIR, OUTPUT_DIR, LOGS_DIR):
    d.mkdir(parents=True, exist_ok=True)


def _setup_logging() -> logging.Logger:
    logger = logging.getLogger("segok")
    if logger.handlers:
        return logger
    logger.setLevel(logging.INFO)
    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    file_handler = RotatingFileHandler(
        LOG_FILE,
        maxBytes=2 * 1024 * 1024,
        backupCount=3,
        encoding="utf-8",
    )
    file_handler.setFormatter(fmt)
    logger.addHandler(file_handler)

    for uv_name in ("uvicorn.error",):
        uv_logger = logging.getLogger(uv_name)
        uv_logger.addHandler(file_handler)

    ver = read_local_version_info(PROJECT_ROOT).get("version", "unknown")
    logger.info(
        "=== 앱 시작 v%s | OS=%s %s | Python=%s ===",
        ver,
        platform.system(),
        platform.release(),
        platform.python_version(),
    )
    return logger


logger = _setup_logging()

DEFAULT_CONFIG: dict[str, Any] = {
    "applicant": "김 학 일",
    "department": "유 치 부",
    "accounts": [
        "유치간식",
        "유치교육",
        "유치친교",
        "유치행사",
        "유치교사수련회",
        "유치예비비",
    ],
    "description_presets": [
        "주일간식",
        "암송시상(상품권)",
        "생일선물(상품권)",
        "문구및기타물품()",
        "교사교재구입",
        "공과구입",
    ],
    "owners": [
        {"name": "백은혜", "bank_account": "", "card_last4": ["3826"]},
        {"name": "황진희", "bank_account": "", "card_last4": ["4892", "8875", "811", "5083"]},
        {"name": "임은혜", "bank_account": "", "card_last4": []},
    ],
}

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".heic", ".bmp", ".tif", ".tiff"}

app = FastAPI(title="세곡사랑의교회 유치부 경비지출 자동화")
app.mount("/uploads", StaticFiles(directory=str(UPLOAD_DIR)), name="uploads")


@app.middleware("http")
async def log_requests_and_errors(request: Request, call_next):
    try:
        response = await call_next(request)
        if request.url.path.startswith("/api/"):
            if response.status_code >= 500:
                logger.error("%s %s -> %d", request.method, request.url.path, response.status_code)
            elif response.status_code >= 400:
                logger.warning("%s %s -> %d", request.method, request.url.path, response.status_code)
            else:
                logger.info("%s %s -> %d", request.method, request.url.path, response.status_code)
        return response
    except Exception as exc:
        logger.exception("Unhandled error on %s %s: %s", request.method, request.url.path, exc)
        return JSONResponse(status_code=500, content={"detail": f"서버 내부 오류: {exc}"})


def load_config() -> dict[str, Any]:
    if not CONFIG_PATH.exists():
        save_config(DEFAULT_CONFIG)
        return json.loads(json.dumps(DEFAULT_CONFIG, ensure_ascii=False))
    try:
        return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except Exception:
        return json.loads(json.dumps(DEFAULT_CONFIG, ensure_ascii=False))


def save_config(cfg: dict[str, Any]) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def build_card_owner_map(cfg: dict[str, Any]) -> dict[str, str]:
    mapping: dict[str, str] = {}
    for owner in cfg.get("owners", []):
        name = owner.get("name", "").strip()
        for digits in owner.get("card_last4", []):
            d = str(digits).strip()
            if d and name:
                mapping[d] = name
    return mapping


def find_template_by_keyword(keyword: str) -> Path | None:
    for p in sorted(PROJECT_ROOT.glob("*.xlsx")):
        if p.name.startswith("~$"):
            continue
        nfc_name = unicodedata.normalize("NFC", p.name)
        if keyword in nfc_name:
            return p
    return None


def _detect_next_ledger_no(folder: Path) -> int:
    """해당 output/{YYYY}_{MM}/ 폴더의 기존 지출결의서 마지막 대장 번호 + 1을 반환한다."""
    pattern = re.compile(r"지출결의서.*?_\d{6}_(\d+)\.(?:xlsx|pdf)$", re.IGNORECASE)
    max_no = 0
    if folder.exists():
        for p in folder.iterdir():
            if not p.is_file() or p.name.startswith("~$"):
                continue
            nfc_name = unicodedata.normalize("NFC", p.name)
            m = pattern.search(nfc_name)
            if m:
                try:
                    max_no = max(max_no, int(m.group(1)))
                except ValueError:
                    pass
    return max_no + 1


def list_budget_base_files() -> list[dict[str, Any]]:
    """append 모드에서 이어쓸 수 있는 output/{YYYY}_{MM}/ 내 생성된 예산 파일 목록을 반환한다."""
    files: list[dict[str, Any]] = []
    if OUTPUT_DIR.exists():
        out_files = sorted(
            OUTPUT_DIR.rglob("*.xlsx"),
            key=lambda x: x.stat().st_mtime,
            reverse=True,
        )
        for p in out_files:
            rel_parts = p.relative_to(OUTPUT_DIR).parts
            if "backup" in rel_parts:
                continue
            nfc_name = unicodedata.normalize("NFC", p.name)
            if "지출결의서" not in nfc_name and not p.name.startswith("~$"):
                rel = unicodedata.normalize("NFC", str(p.relative_to(OUTPUT_DIR)))
                next_no = _detect_next_ledger_no(p.parent)
                files.append({
                    "label": f"output/{rel} (다음 대장 No: {next_no})",
                    "filename": nfc_name,
                    "path": str(p),
                    "next_ledger_no": next_no,
                })
    return files


class OwnerItem(BaseModel):
    name: str
    bank_account: str = ""
    card_last4: list[str] = Field(default_factory=list)


class ConfigPayload(BaseModel):
    applicant: str
    department: str
    accounts: list[str]
    description_presets: list[str]
    owners: list[OwnerItem]


class ReceiptLine(BaseModel):
    account_name: str
    description: str
    amount: int
    payment_date: str = ""
    image_url: str = ""


class LedgerPayload(BaseModel):
    ledger_no: int
    owner_name: str
    bank_account: str = ""
    apply_date: str
    tx_date: str
    items: list[ReceiptLine]


class DepositPayload(BaseModel):
    date: str = ""
    sender: str = "세곡사랑의교회"
    amount: int = 0
    account_name: str = ""
    note: str = ""


class GeneratePayload(BaseModel):
    applicant: str
    department: str
    file_yyyymm: str
    expenditure_format: str = "xlsx"  # 'xlsx' | 'pdf' | 'both'
    budget_mode: str = "reset"  # 'reset' | 'append'
    budget_base_path: str = ""
    budget_output_name: str = ""
    execution_month_label: str = ""
    deposits: list[DepositPayload] = Field(default_factory=list)
    ledgers: list[LedgerPayload]


@app.get("/", response_class=HTMLResponse)
def index() -> HTMLResponse:
    html_path = STATIC_DIR / "index.html"
    if not html_path.exists():
        raise HTTPException(status_code=500, detail="index.html 파일을 찾을 수 없습니다.")
    return HTMLResponse(
        html_path.read_text(encoding="utf-8"),
        headers={"Cache-Control": "no-store, no-cache, must-revalidate"},
    )


@app.get("/api/config")
def get_config() -> dict[str, Any]:
    return load_config()


@app.put("/api/config")
def update_config(payload: ConfigPayload) -> dict[str, Any]:
    data = payload.model_dump()
    save_config(data)
    return {"ok": True, "config": data}


@app.get("/api/draft")
def get_draft() -> dict[str, Any]:
    if not DRAFT_PATH.exists():
        return {"exists": False, "draft": None}
    try:
        draft = json.loads(DRAFT_PATH.read_text(encoding="utf-8"))
        # 첨부했던 확정 예산서 파일이 실제로 남아있는지 확인
        ubp = draft.get("uploaded_budget_path", "")
        if ubp and not Path(ubp).exists():
            draft["uploaded_budget_path"] = ""
            draft["uploaded_budget_filename"] = ""
        return {"exists": True, "draft": draft}
    except Exception:
        return {"exists": False, "draft": None}


@app.put("/api/draft")
def save_draft(payload: dict[str, Any]) -> dict[str, Any]:
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        payload["saved_at"] = now_str
        DRAFT_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return {"ok": True, "saved_at": now_str}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"임시저장 실패: {e}")


@app.delete("/api/draft")
def delete_draft() -> dict[str, Any]:
    if DRAFT_PATH.exists():
        DRAFT_PATH.unlink(missing_ok=True)
    return {"ok": True}


@app.get("/api/templates")
def get_templates() -> dict[str, Any]:
    exp_tpl = find_template_by_keyword("지출결의서")
    bud_tpl = find_template_by_keyword("월별예산신청서")
    receipt_count = 0
    if RECEIPT_FOLDER.exists():
        receipt_count = sum(
            1 for p in RECEIPT_FOLDER.iterdir()
            if p.is_file() and p.suffix.lower() in IMAGE_EXTS
        )
    return {
        "expenditure_template": unicodedata.normalize("NFC", exp_tpl.name) if exp_tpl else None,
        "budget_template": unicodedata.normalize("NFC", bud_tpl.name) if bud_tpl else None,
        "budget_base_files": list_budget_base_files(),
        "receipt_folder_count": receipt_count,
        "receipt_folder_path": unicodedata.normalize("NFC", str(RECEIPT_FOLDER)),
    }


@app.post("/api/open-receipt-folder")
def open_receipt_folder() -> dict[str, Any]:
    """영수증 폴더를 OS 기본 파일 탐색기(Windows 탐색기 / macOS Finder)에서 연다."""
    try:
        RECEIPT_FOLDER.mkdir(parents=True, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(str(RECEIPT_FOLDER))
        else:
            subprocess.Popen(["open", str(RECEIPT_FOLDER)])
        return {"ok": True, "path": unicodedata.normalize("NFC", str(RECEIPT_FOLDER))}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"폴더를 열 수 없습니다: {e}")


def _trigger_server_restart() -> None:
    """업데이트 적용 후 서버 프로세스를 안전하게 자동 재시작한다."""
    logger.info("업데이트 적용을 위해 서버를 자동 재시작합니다...")
    for h in logger.handlers:
        try:
            h.flush()
        except Exception:
            pass

    if os.environ.get("SEGOK_LAUNCHER_MANAGED") == "1":
        try:
            RESTART_FLAG_PATH.write_text("1", encoding="utf-8")
        except Exception:
            pass
        os._exit(42)

    # 구버전 런처(v1.0.0~v1.0.4)에서 첫 업데이트 시 호환 폴백
    if sys.platform == "win32":
        run_bat = PROJECT_ROOT / "run_app.bat"
        if not run_bat.exists():
            run_bat = PROJECT_ROOT / "start_windows.bat"
        if run_bat.exists():
            try:
                subprocess.Popen(
                    ["cmd.exe", "/c", f'timeout /t 2 /nobreak >nul && start "" "{run_bat}"'],
                    cwd=str(PROJECT_ROOT),
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
            except Exception:
                pass
    os._exit(0)


@app.get("/api/update/info")
def get_local_version() -> dict[str, Any]:
    """현재 설치된 로컬 프로그램 버전 및 부트 ID 정보를 반환한다."""
    return {"ok": True, "boot_id": SERVER_BOOT_ID, **read_local_version_info(PROJECT_ROOT)}


@app.get("/api/update/check")
def api_check_update() -> dict[str, Any]:
    """GitHub 저장소에서 최신 버전 여부를 확인한다."""
    try:
        return check_for_updates(PROJECT_ROOT)
    except Exception as e:
        raise HTTPException(status_code=502, detail=str(e))


@app.post("/api/update/apply")
def api_apply_update() -> dict[str, Any]:
    """GitHub 저장소의 최신 코드로 안전하게 업데이트한 뒤 서버를 자동 재시작한다."""
    try:
        res = apply_update(PROJECT_ROOT)
        logger.info("업데이트 완료: v%s -> v%s (%d files)", res["previous_version"], res["new_version"], res["updated_count"])
        threading.Timer(0.5, _trigger_server_restart).start()
        return {**res, "restarting": True}
    except Exception as e:
        logger.exception("업데이트 적용 실패: %s", e)
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/api/logs/download")
def api_download_logs() -> Response:
    """오류 진단용 로그 파일(logs/app.log)을 메모리로 안전하게 읽어 다운로드한다."""
    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    for h in logger.handlers:
        try:
            h.flush()
        except Exception:
            pass
    if LOG_FILE.exists():
        data = LOG_FILE.read_bytes()
    else:
        data = "로그 기록이 아직 없습니다.\n".encode("utf-8")
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    fname = f"SegokExpenseApp_log_{stamp}.txt"
    return Response(
        content=data,
        media_type="text/plain; charset=utf-8",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )


@app.post("/api/upload-budget")
async def upload_confirmed_budget(file: UploadFile = File(...)) -> dict[str, Any]:
    """확정된 월별예산신청서(.xlsx)를 첨부받아 검증하고 금월 신청금액을 입금 내역으로 추출한다."""
    orig_name = unicodedata.normalize("NFC", file.filename or "월별예산신청서.xlsx")
    if not orig_name.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail=".xlsx 형식의 엑셀 파일만 첨부할 수 있습니다.")

    saved_name = f"budget_{uuid.uuid4().hex[:10]}.xlsx"
    saved_path = UPLOAD_DIR / saved_name
    try:
        content = await file.read()
        saved_path.write_bytes(content)
        extracted = extract_confirmed_budget_deposits(saved_path)
        return {
            "ok": True,
            "uploaded_path": str(saved_path),
            "original_filename": orig_name,
            "month_label": extracted["month_label"],
            "deposits": extracted["deposits"],
        }
    except ValueError as ve:
        saved_path.unlink(missing_ok=True)
        raise HTTPException(status_code=400, detail=str(ve))
    except Exception as e:
        saved_path.unlink(missing_ok=True)
        raise HTTPException(status_code=500, detail=f"엑셀 파일 분석 중 오류가 발생했습니다: {e}")


@app.post("/api/ocr")
async def ocr_uploaded_files(files: list[UploadFile] = File(...)) -> dict[str, Any]:
    cfg = load_config()
    card_map = build_card_owner_map(cfg)
    results: list[dict[str, Any]] = []

    for f in files:
        orig_name = f.filename or "receipt.png"
        ext = Path(orig_name).suffix.lower() or ".png"
        if ext not in IMAGE_EXTS:
            results.append({
                "filename": orig_name,
                "error": f"지원하지 않는 파일 형식입니다 ({ext})",
            })
            continue

        saved_name = f"{uuid.uuid4().hex[:10]}{ext}"
        saved_path = UPLOAD_DIR / saved_name
        try:
            content = await f.read()
            file_hash = hashlib.sha256(content).hexdigest()
            saved_path.write_bytes(content)
            parsed = parse_receipt(str(saved_path), card_map)
            results.append({
                "id": uuid.uuid4().hex[:8],
                "filename": orig_name,
                "image_url": f"/uploads/{saved_name}",
                "merchant": parsed["merchant"],
                "amount": parsed["amount"],
                "payment_date": parsed["payment_date"],
                "card_last4": parsed["card_last4"],
                "approval_no": parsed["approval_no"],
                "file_hash": file_hash,
                "owner_name": parsed["matched_owner"],
                "raw_lines": parsed["raw_lines"],
                "error": None,
            })
        except Exception as e:
            results.append({
                "id": uuid.uuid4().hex[:8],
                "filename": orig_name,
                "image_url": f"/uploads/{saved_name}" if saved_path.exists() else "",
                "merchant": "",
                "amount": 0,
                "payment_date": "",
                "card_last4": "",
                "owner_name": "",
                "raw_lines": [],
                "error": f"OCR 인식 오류: {e}",
            })

    return {"items": results}


@app.post("/api/ocr-folder")
def ocr_receipt_folder() -> dict[str, Any]:
    """프로젝트 내 '영수증' 폴더의 모든 이미지를 바로 불러와 OCR 인식한다."""
    if not RECEIPT_FOLDER.exists():
        raise HTTPException(status_code=404, detail="'영수증' 폴더를 찾을 수 없습니다.")

    cfg = load_config()
    card_map = build_card_owner_map(cfg)
    results: list[dict[str, Any]] = []

    image_files = sorted(
        [p for p in RECEIPT_FOLDER.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_EXTS],
        key=lambda p: p.name,
    )
    if not image_files:
        raise HTTPException(status_code=404, detail="'영수증' 폴더에 이미지 파일이 없습니다.")

    for src in image_files:
        saved_name = f"{uuid.uuid4().hex[:10]}{src.suffix.lower()}"
        dst = UPLOAD_DIR / saved_name
        try:
            shutil.copy2(src, dst)
            file_hash = hashlib.sha256(dst.read_bytes()).hexdigest()
            parsed = parse_receipt(str(dst), card_map)
            results.append({
                "id": uuid.uuid4().hex[:8],
                "filename": unicodedata.normalize("NFC", src.name),
                "image_url": f"/uploads/{saved_name}",
                "merchant": parsed["merchant"],
                "amount": parsed["amount"],
                "payment_date": parsed["payment_date"],
                "card_last4": parsed["card_last4"],
                "approval_no": parsed["approval_no"],
                "file_hash": file_hash,
                "owner_name": parsed["matched_owner"],
                "raw_lines": parsed["raw_lines"],
                "error": None,
            })
        except Exception as e:
            results.append({
                "id": uuid.uuid4().hex[:8],
                "filename": unicodedata.normalize("NFC", src.name),
                "image_url": f"/uploads/{saved_name}" if dst.exists() else "",
                "merchant": "",
                "amount": 0,
                "payment_date": "",
                "card_last4": "",
                "owner_name": "",
                "raw_lines": [],
                "error": f"OCR 인식 오류: {e}",
            })

    return {"items": results}


def backup_existing_file(target_path: Path) -> Path | None:
    """
    target_path에 기존 파일이 존재하면 같은 폴더 아래 backup/ 디렉토리에
    '{stem}_V01{suffix}', '{stem}_V02{suffix}' 순으로 버전을 붙여 백업 복사한다.
    """
    if not target_path.exists() or not target_path.is_file():
        return None

    backup_dir = target_path.parent / "backup"
    backup_dir.mkdir(parents=True, exist_ok=True)

    stem_nfc = unicodedata.normalize("NFC", target_path.stem)
    suffix = target_path.suffix
    pattern = re.compile(rf"^{re.escape(stem_nfc)}_V(\d+){re.escape(suffix)}$", re.IGNORECASE)

    max_ver = 0
    for existing in backup_dir.iterdir():
        if not existing.is_file():
            continue
        name_nfc = unicodedata.normalize("NFC", existing.name)
        m = pattern.match(name_nfc)
        if m:
            try:
                max_ver = max(max_ver, int(m.group(1)))
            except ValueError:
                pass

    next_ver = max_ver + 1
    backup_path = backup_dir / f"{stem_nfc}_V{next_ver:02d}{suffix}"
    shutil.copy2(target_path, backup_path)
    return backup_path


def normalize_bimonthly(yyyymm_raw: str) -> tuple[str, str]:
    """
    입력된 YYYYMM을 격월 홀수 월(01, 03, 05, 07, 09, 11) 기준으로 변환한다.
    Returns: (folder_name='YYYY_MM', file_yyyymm='YYYYMM')
    """
    cleaned = (yyyymm_raw or "").strip().replace("-", "").replace(".", "")[:6]
    if len(cleaned) != 6 or not cleaned.isdigit():
        cleaned = datetime.date.today().strftime("%Y%m")
    year = cleaned[:4]
    month = int(cleaned[4:6])
    if not (1 <= month <= 12):
        month = datetime.date.today().month
    bimonth = month if month % 2 == 1 else month - 1
    return f"{year}_{bimonth:02d}", f"{year}{bimonth:02d}"


@app.post("/api/generate")
def generate_documents(payload: GeneratePayload) -> dict[str, Any]:
    exp_tpl = find_template_by_keyword("지출결의서")
    if not exp_tpl:
        raise HTTPException(status_code=404, detail="지출결의서 템플릿(.xlsx)을 프로젝트 폴더에서 찾을 수 없습니다.")

    if payload.budget_mode == "reset":
        if not payload.budget_base_path or not Path(payload.budget_base_path).exists():
            raise HTTPException(
                status_code=400,
                detail="확정된 월별예산신청서(.xlsx) 파일을 먼저 첨부해 주세요.",
            )
        bud_tpl = Path(payload.budget_base_path)
    else:
        if not payload.budget_base_path or not Path(payload.budget_base_path).exists():
            raise HTTPException(
                status_code=400,
                detail="이어서 추가할 기존 예산집행내역(.xlsx) 파일을 선택해 주세요.",
            )
        bud_tpl = Path(payload.budget_base_path)

    if not payload.ledgers:
        raise HTTPException(status_code=400, detail="생성할 지출결의서 대장이 없습니다.")

    # 유효성 검사
    for lg in payload.ledgers:
        if not lg.owner_name.strip():
            raise HTTPException(status_code=400, detail=f"대장 No {lg.ledger_no}의 예금주를 입력해 주세요.")
        if not lg.items:
            raise HTTPException(status_code=400, detail=f"대장 No {lg.ledger_no}에 영수증 항목이 없습니다.")
        if len(lg.items) > 6:
            raise HTTPException(
                status_code=400,
                detail=f"대장 No {lg.ledger_no}의 영수증이 {len(lg.items)}건입니다. 한 대장당 최대 6건까지 입력 가능합니다.",
            )

    folder_name, yyyymm = normalize_bimonthly(payload.file_yyyymm)
    batch_id = folder_name
    batch_dir = OUTPUT_DIR / folder_name
    batch_dir.mkdir(parents=True, exist_ok=True)

    generated_files: list[dict[str, Any]] = []
    backed_up_files: list[str] = []

    exp_fmt = (payload.expenditure_format or "xlsx").strip().lower()
    if exp_fmt not in {"xlsx", "pdf", "both"}:
        exp_fmt = "xlsx"

    try:
        # 1) 지출결의서 대장별 파일 생성 (xlsx / pdf / both)
        with tempfile.TemporaryDirectory() as tmp_xlsx_dir:
            for lg in payload.ledgers:
                xlsx_fname = f"세곡사랑의교회_지출결의서(발송)_{yyyymm}_{lg.ledger_no:02d}.xlsx"
                xlsx_out_path = (
                    batch_dir / xlsx_fname
                    if exp_fmt in ("xlsx", "both")
                    else Path(tmp_xlsx_dir) / xlsx_fname
                )
                if exp_fmt in ("xlsx", "both"):
                    bkp = backup_existing_file(xlsx_out_path)
                    if bkp:
                        backed_up_files.append(unicodedata.normalize("NFC", bkp.name))

                items_dicts = [it.model_dump() for it in lg.items]
                generate_expenditure_resolution(
                    template_path=exp_tpl,
                    output_path=xlsx_out_path,
                    ledger_no=lg.ledger_no,
                    apply_date=lg.apply_date,
                    tx_date=lg.tx_date,
                    applicant=payload.applicant,
                    department=payload.department,
                    owner_name=lg.owner_name,
                    bank_account=lg.bank_account,
                    items=items_dicts,
                )
                total_amt = sum(it.amount for it in lg.items)
                korean_amt = number_to_korean_accounting(total_amt)

                if exp_fmt in ("xlsx", "both"):
                    generated_files.append({
                        "type": "지출결의서(엑셀)",
                        "ledger_no": lg.ledger_no,
                        "owner_name": lg.owner_name,
                        "count": len(lg.items),
                        "total_amount": total_amt,
                        "korean_amount": korean_amt,
                        "filename": xlsx_fname,
                        "download_url": f"/api/download/{batch_id}/{xlsx_fname}",
                    })

                if exp_fmt in ("pdf", "both"):
                    pdf_fname = f"세곡사랑의교회_지출결의서(발송)_{yyyymm}_{lg.ledger_no:02d}.pdf"
                    pdf_out_path = batch_dir / pdf_fname
                    bkp = backup_existing_file(pdf_out_path)
                    if bkp:
                        backed_up_files.append(unicodedata.normalize("NFC", bkp.name))

                    page_count = build_expenditure_pdf_with_receipts(
                        xlsx_path=xlsx_out_path,
                        pdf_out_path=pdf_out_path,
                        items=items_dicts,
                        upload_dir=UPLOAD_DIR,
                    )
                    generated_files.append({
                        "type": "지출결의서(합본PDF)",
                        "ledger_no": lg.ledger_no,
                        "owner_name": lg.owner_name,
                        "count": len(lg.items),
                        "page_count": page_count,
                        "total_amount": total_amt,
                        "korean_amount": korean_amt,
                        "filename": pdf_fname,
                        "download_url": f"/api/download/{batch_id}/{pdf_fname}",
                    })

        # 2) 월별예산신청서 및 집행내역 생성
        default_bud_name = unicodedata.normalize("NFC", bud_tpl.name)
        bud_out_name = (payload.budget_output_name or "").strip() or default_bud_name
        if not bud_out_name.lower().endswith(".xlsx"):
            bud_out_name += ".xlsx"
        bud_out_path = batch_dir / bud_out_name
        bkp = backup_existing_file(bud_out_path)
        if bkp:
            backed_up_files.append(unicodedata.normalize("NFC", bkp.name))

        _, written_rows = generate_budget_execution_sheet(
            template_path=bud_tpl,
            output_path=bud_out_path,
            mode=payload.budget_mode,
            execution_month_label=payload.execution_month_label,
            deposits=[d.model_dump() for d in payload.deposits],
            ledgers=[lg.model_dump() for lg in payload.ledgers],
        )
        generated_files.append({
            "type": "월별예산집행내역",
            "ledger_no": None,
            "owner_name": "-",
            "count": written_rows,
            "total_amount": sum(it.amount for lg in payload.ledgers for it in lg.items),
            "korean_amount": "",
            "filename": bud_out_name,
            "download_url": f"/api/download/{batch_id}/{bud_out_name}",
        })

        # 3) 전체 일괄 다운로드용 ZIP 생성 (해당 격월 폴더 내 생성 파일 묶음)
        zip_name = f"유치부_경비지출_{folder_name}.zip"
        zip_path = batch_dir / zip_name
        bkp = backup_existing_file(zip_path)
        if bkp:
            backed_up_files.append(unicodedata.normalize("NFC", bkp.name))

        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for gf in generated_files:
                zf.write(batch_dir / gf["filename"], arcname=gf["filename"])

        return {
            "ok": True,
            "batch_id": batch_id,
            "output_dir": str(batch_dir),
            "backup_dir": str(batch_dir / "backup"),
            "backed_up_files": backed_up_files,
            "files": generated_files,
            "zip_filename": zip_name,
            "zip_download_url": f"/api/download/{batch_id}/{zip_name}",
        }
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"문서 생성 중 오류가 발생했습니다: {e}")


@app.get("/api/download/{batch_id}/{filename}")
def download_file(batch_id: str, filename: str) -> FileResponse:
    # 경로 탈출 방지
    safe_batch = Path(batch_id).name
    safe_name = Path(filename).name
    target = OUTPUT_DIR / safe_batch / safe_name
    if not target.exists():
        raise HTTPException(status_code=404, detail="파일을 찾을 수 없습니다.")
    return FileResponse(path=str(target), filename=safe_name)
