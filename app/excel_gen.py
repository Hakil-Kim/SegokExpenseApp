from __future__ import annotations

import copy
import datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.worksheet.worksheet import Worksheet


def number_to_korean_accounting(amount: int) -> str:
    """금액을 회계용 한글 표기(예: 165330 -> 일십육만오천삼백삼십)로 변환한다."""
    if amount < 0:
        raise ValueError("금액은 0 이상이어야 합니다.")
    if amount == 0:
        return "영"

    digits = ["", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"]
    small_units = ["", "십", "백", "천"]
    large_units = ["", "만", "억", "조"]

    parts: list[str] = []
    group_idx = 0
    n = amount
    while n > 0:
        chunk = n % 10000
        if chunk > 0:
            chunk_str = ""
            for pos in range(4):
                d = (chunk // (10**pos)) % 10
                if d > 0:
                    # 회계 표기에서는 '일십', '일백', '일천'처럼 '일'을 명시
                    chunk_str = digits[d] + small_units[pos] + chunk_str
            parts.append(chunk_str + large_units[group_idx])
        n //= 10000
        group_idx += 1

    return "".join(reversed(parts))


def _parse_date_to_dot(date_str: str) -> str:
    """YYYY-MM-DD 또는 YYYY.MM.DD 문자열을 YYYY.MM.DD 형식으로 통일한다."""
    s = (date_str or "").strip()
    if not s:
        return ""
    return s.replace("-", ".").replace("/", ".")


def _parse_date_obj(date_str: str) -> datetime.date | None:
    s = (date_str or "").strip().replace(".", "-").replace("/", "-")
    if not s:
        return None
    try:
        return datetime.date.fromisoformat(s[:10])
    except ValueError:
        return None


def generate_expenditure_resolution(
    template_path: Path,
    output_path: Path,
    ledger_no: int,
    apply_date: str,
    applicant: str,
    department: str,
    owner_name: str,
    bank_account: str,
    items: list[dict[str, Any]],
    tx_date: str = "",
) -> Path:
    """지출결의서(.xlsx) 1건을 템플릿 서식 그대로 생성한다. (최대 6개 항목, 예금주 1명)"""
    if not template_path.exists():
        raise FileNotFoundError(f"지출결의서 템플릿을 찾을 수 없습니다: {template_path}")
    if not items:
        raise ValueError(f"대장 No {ledger_no}에 포함된 영수증 항목이 없습니다.")
    if len(items) > 6:
        raise ValueError(f"대장 No {ledger_no}의 영수증 개수가 최대 6개를 초과했습니다 ({len(items)}개).")
    if not owner_name.strip():
        raise ValueError(f"대장 No {ledger_no}의 예금주가 비어 있습니다.")

    wb = openpyxl.load_workbook(template_path)
    ws = wb["Sheet1"]

    # 대장 NO
    ws["I2"] = f"대장NO(    {ledger_no}   )"

    # 신청일 / 신청자 / 부서
    dt = _parse_date_obj(apply_date)
    if dt is not None:
        ws["B5"] = dt
        ws["B5"].number_format = "yyyy-mm-dd"
    else:
        ws["B5"] = apply_date

    ws["B6"] = applicant
    ws["B7"] = department

    # 계좌번호 / 예금주 / 지급일자(거래일)
    ws["B10"] = bank_account or None
    ws["I10"] = owner_name.strip()
    tx_dt = _parse_date_obj(tx_date)
    if tx_dt is not None:
        ws["I11"] = tx_dt
        ws["I11"].number_format = "yyyy-mm-dd"
    else:
        ws["I11"] = tx_date.strip() or None

    # 기존 6개 행(14~19) 초기화 후 입력
    total_amount = 0
    for row_idx in range(14, 20):
        ws[f"A{row_idx}"] = None
        ws[f"B{row_idx}"] = None
        ws[f"D{row_idx}"] = None
        ws[f"I{row_idx}"] = None

    for idx, item in enumerate(items, start=1):
        row_idx = 13 + idx
        amt = int(item.get("amount", 0))
        total_amount += amt
        ws[f"A{row_idx}"] = str(idx)
        ws[f"B{row_idx}"] = item.get("account_name", "").strip()
        ws[f"D{row_idx}"] = item.get("description", "").strip()
        ws[f"I{row_idx}"] = amt
        # 회계 서식(_ * #,##0_)은 PDF 변환 시 공백 채움 문자가 □로 깨질 수 있어 표준 숫자 서식+우측 정렬 사용
        ws[f"I{row_idx}"].number_format = "#,##0"
        ws[f"I{row_idx}"].alignment = Alignment(horizontal="right", vertical="center")

    # 총 청구금액 한글 표기 및 합계 수식
    kor_amt = number_to_korean_accounting(total_amount)
    ws["B9"] = f"일금               {kor_amt}원      정"
    ws["H9"] = "=SUM(I14:J19)"
    ws["H9"].number_format = "#,##0"
    ws["H9"].alignment = Alignment(horizontal="right", vertical="center")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def _copy_row_style(ws: Worksheet, src_row: int, dst_row: int, max_col: int = 16) -> None:
    for col in range(1, max_col + 1):
        src = ws.cell(src_row, col)
        dst = ws.cell(dst_row, col)
        if src.has_style:
            dst.font = copy.copy(src.font)
            dst.border = copy.copy(src.border)
            dst.fill = copy.copy(src.fill)
            dst.number_format = src.number_format
            dst.protection = copy.copy(src.protection)
            dst.alignment = copy.copy(src.alignment)
    if ws.row_dimensions[src_row].height:
        ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height


def _find_last_used_row(ws: Worksheet, start_row: int = 9) -> int:
    last = start_row - 1
    check_cols = ("B", "C", "D", "E", "F", "G", "H", "J", "K")
    for r in range(start_row, max(ws.max_row, 58) + 1):
        if any(ws[f"{col}{r}"].value not in (None, "") for col in check_cols):
            last = r
    return last


def generate_budget_execution_sheet(
    template_path: Path,
    output_path: Path,
    mode: str,
    execution_month_label: str,
    deposits: list[dict[str, Any]],
    ledgers: list[dict[str, Any]],
) -> tuple[Path, int]:
    """
    월별예산신청서 및 집행내역의 '전월_예산집행목록' 탭을 작성한다.
    mode:
      - 'reset': 9~58행 초기화 후 입금 내역 + 지출 내역 새로 입력
      - 'append': 기존 내역 마지막 행 바로 아래에 지출 내역 이어서 추가
    Returns: (output_path, written_expense_rows_count)
    """
    if not template_path.exists():
        raise FileNotFoundError(f"월별예산신청서 템플릿을 찾을 수 없습니다: {template_path}")
    if mode not in ("reset", "append"):
        raise ValueError(f"지원하지 않는 작성 모드입니다: {mode}")

    wb = openpyxl.load_workbook(template_path)
    sheet_name = "전월_예산집행목록"
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"엑셀 파일에 '{sheet_name}' 탭이 없습니다.")
    ws = wb[sheet_name]

    if execution_month_label.strip():
        ws["K3"] = execution_month_label.strip()

    clear_cols = ("B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "N")

    if mode == "reset":
        max_clear = max(ws.max_row, 58)
        for r in range(9, max_clear + 1):
            for col in clear_cols:
                ws[f"{col}{r}"] = None

        cur_row = 9
        # 1) 입금 내역 작성
        for dep in deposits:
            amt = int(dep.get("amount", 0) or 0)
            if amt <= 0 and not dep.get("account_name"):
                continue
            if cur_row > 58:
                _copy_row_style(ws, 58, cur_row)
            ws[f"E{cur_row}"] = _parse_date_to_dot(dep.get("date", ""))
            ws[f"F{cur_row}"] = (dep.get("sender") or "세곡사랑의교회").strip()
            ws[f"G{cur_row}"] = amt
            ws[f"I{cur_row}"] = "=G9" if cur_row == 9 else f"=I{cur_row - 1}+G{cur_row}"
            for col_c in ("G", "I"):
                if not ws[f"{col_c}{cur_row}"].number_format or ws[f"{col_c}{cur_row}"].number_format == "General":
                    ws[f"{col_c}{cur_row}"].number_format = "#,##0"
            ws[f"J{cur_row}"] = (dep.get("account_name") or "").strip()
            if dep.get("note"):
                ws[f"K{cur_row}"] = str(dep["note"]).strip()
            cur_row += 1
    else:
        # append 모드: 기존 마지막 행 다음부터 시작
        last_used = _find_last_used_row(ws, start_row=9)
        cur_row = max(last_used + 1, 9)

    # 2) 지출 내역 작성 (대장별)
    written_count = 0
    for ledger in ledgers:
        ledger_no = int(ledger["ledger_no"])
        owner_name = ledger["owner_name"].strip()
        apply_date_dot = _parse_date_to_dot(ledger.get("apply_date", ""))
        tx_date_dot = _parse_date_to_dot(ledger.get("tx_date", ""))
        items = ledger.get("items", [])
        if not items:
            continue

        ledger_start_row = cur_row
        for idx, item in enumerate(items, start=1):
            if cur_row > 58:
                _copy_row_style(ws, 58, cur_row)
            ws[f"B{cur_row}"] = ledger_no if idx == 1 else None
            ws[f"C{cur_row}"] = idx
            ws[f"D{cur_row}"] = apply_date_dot
            ws[f"E{cur_row}"] = tx_date_dot
            ws[f"F{cur_row}"] = owner_name
            ws[f"G{cur_row}"] = None
            ws[f"H{cur_row}"] = int(item.get("amount", 0))
            ws[f"I{cur_row}"] = f"=-H{cur_row}" if cur_row == 9 else f"=I{cur_row - 1}-H{cur_row}"
            for col_c in ("H", "I"):
                if not ws[f"{col_c}{cur_row}"].number_format or ws[f"{col_c}{cur_row}"].number_format == "General":
                    ws[f"{col_c}{cur_row}"].number_format = "#,##0"
            ws[f"J{cur_row}"] = item.get("account_name", "").strip()
            ws[f"K{cur_row}"] = item.get("description", "").strip()
            ws[f"N{cur_row}"] = None
            cur_row += 1
            written_count += 1

        # 대장별 소계 (N열, 해당 대장 마지막 행)
        ledger_end_row = cur_row - 1
        ws[f"N{ledger_end_row}"] = f"=SUM(H{ledger_start_row}:H{ledger_end_row})"
        if not ws[f"N{ledger_end_row}"].number_format or ws[f"N{ledger_end_row}"].number_format == "General":
            ws[f"N{ledger_end_row}"].number_format = "#,##0"

    # 남은 빈 행(최대 58행까지)의 I열 잔액 수식 유지
    for r in range(cur_row, 59):
        if r == 9:
            ws[f"I{r}"] = "=G9-H9"
        else:
            ws[f"I{r}"] = f"=I{r - 1}-H{r}"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path, written_count


def extract_confirmed_budget_deposits(excel_path: Path) -> dict[str, Any]:
    """
    첨부된 확정 월별예산신청서(.xlsx)에서 '전월_예산집행목록' 탭 존재 여부를 검증하고,
    '금월예산신청서' 탭의 신청월(I2)과 계정별 확정 신청금액(C8:C14, H8:H14)을 추출한다.
    """
    if not excel_path.exists():
        raise FileNotFoundError(f"파일을 찾을 수 없습니다: {excel_path}")

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    if "전월_예산집행목록" not in wb.sheetnames:
        raise ValueError("첨부한 엑셀 파일에 '전월_예산집행목록' 탭이 없습니다. 올바른 월별예산신청서 파일인지 확인해 주세요.")

    month_label = ""
    deposits: list[dict[str, Any]] = []

    if "금월예산신청서" in wb.sheetnames:
        ws = wb["금월예산신청서"]
        raw_month = ws["I2"].value
        if raw_month is not None:
            month_label = str(raw_month).strip()

        for r in range(8, 15):
            acc = ws.cell(r, 3).value  # C열: 계정과목명
            amt = ws.cell(r, 8).value  # H열: 금월 신청금액
            if acc is None:
                continue
            acc_str = str(acc).strip()
            if not acc_str or acc_str.replace(" ", "") == "합계":
                continue
            try:
                amt_int = int(round(float(amt))) if amt is not None else 0
            except (TypeError, ValueError):
                amt_int = 0
            if amt_int > 0:
                deposits.append({
                    "sender": "세곡사랑의교회",
                    "account_name": acc_str,
                    "amount": amt_int,
                    "note": "",
                })

    return {
        "month_label": month_label,
        "deposits": deposits,
    }
