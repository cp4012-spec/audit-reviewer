"""표준 정규화 시트 파싱·검증 (설계서 4.4 / 4.5).

.xlsx(openpyxl, data_only) 및 .csv 지원. 한국식 음수 표기((1,000)·△·말미 '-')를 정규화한다.
"""
import csv
import os

from .models import PERIODS, SOURCE_DOC_TYPES, UNIT_MULTIPLIERS

REQUIRED_COLS = ["engagement_id", "source_doc_type", "source_file",
                 "std_account_code", "period", "amount"]

_STD_SHEET_NAMES = {"STD", "표준", "STANDARD", "표준시트"}


def parse_standard_sheet(file_path: str):
    ext = os.path.splitext(file_path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        return _parse_xlsx(file_path)
    if ext == ".csv":
        return _parse_csv(file_path)
    raise ValueError(f"지원하지 않는 형식: {ext} (.xlsx 또는 .csv)")


def _parse_csv(path: str):
    with open(path, encoding="utf-8-sig", newline="") as fh:
        return [dict(row) for row in csv.DictReader(fh)]


def _parse_xlsx(path: str):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws = None
        for name in wb.sheetnames:
            if name.strip().upper() in {n.upper() for n in _STD_SHEET_NAMES}:
                ws = wb[name]
                break
        if ws is None:
            ws = wb.active
        header = None
        out = []
        for r in ws.iter_rows(values_only=True):
            if header is None:
                header = [str(c).strip() if c is not None else "" for c in r]
                continue
            if all(c is None or str(c).strip() == "" for c in r):
                continue
            out.append({header[i]: r[i] for i in range(len(header)) if header[i]})
        return out
    finally:
        wb.close()


def validate_and_clean(rows):
    """행을 검증·정규화한다. 반환: (clean_rows, warnings, errors)."""
    errors, warnings, clean = [], [], []
    if not rows:
        return clean, warnings, ["빈 시트 또는 데이터 행 없음"]

    cols = set(rows[0].keys())
    missing = [c for c in REQUIRED_COLS if c not in cols]
    if missing:
        return clean, warnings, [f"필수 컬럼 누락: {missing}"]

    seen = set()
    for i, row in enumerate(rows, start=2):  # 헤더가 1행
        rid = f"row{i}"
        amt = _parse_amount(row.get("amount"))
        if amt is None:
            errors.append(f"{rid}: amount 숫자 아님 ({row.get('amount')!r})")
            continue
        sdt = str(row.get("source_doc_type", "") or "").strip()
        period = str(row.get("period", "") or "").strip()
        acct = str(row.get("std_account_code", "") or "").strip()
        source_file = str(row.get("source_file", "") or "").strip()
        unit = str(row.get("unit", "원") or "원").strip()

        if not acct:
            errors.append(f"{rid}: std_account_code 비어 있음")
            continue
        if period not in PERIODS:
            warnings.append(f"{rid}: period '{period}' 미인식(당기/전기 기대)")
        if sdt not in SOURCE_DOC_TYPES:
            warnings.append(f"{rid}: source_doc_type '{sdt}' 표준값 아님")
        if unit not in UNIT_MULTIPLIERS:
            warnings.append(f"{rid}: 단위 '{unit}' 미인식 → '원'으로 간주")
            unit = "원"

        dup = (source_file, sdt, acct, period)
        if dup in seen:
            warnings.append(f"{rid}: 중복 (파일×원천×계정×기간) {dup}")
        seen.add(dup)

        clean.append({
            "engagement_id": str(row.get("engagement_id", "") or "").strip(),
            "source_doc_type": sdt,
            "source_file": source_file,
            "std_account_code": acct,
            "account_name": str(row.get("account_name", "") or "").strip(),
            "period": period,
            "amount_raw": amt,
            "unit": unit,
            "source_sheet": str(row.get("source_sheet", "") or "").strip(),
            "source_cell": str(row.get("source_cell", "") or "").strip(),
            "note": str(row.get("note", "") or "").strip(),
            "qual_material_flag": _truthy(row.get("qual_material_flag")),
            "account_level": str(row.get("account_level", "") or "").strip(),
            "row": i,
        })
    return clean, warnings, errors


def _parse_amount(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace(" ", "")
    if not s:
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    for mark in ("△", "▲", "-"):        # 선행 음수 표기
        if s.startswith(mark):
            neg, s = True, s[len(mark):]
            break
    for mark in ("△", "▲", "-"):        # 말미 음수 표기 (4.5)
        if s.endswith(mark):
            neg, s = True, s[:-len(mark)]
            break
    try:
        val = float(s)
    except ValueError:
        return None
    return -val if neg else val


def _truthy(v):
    if v is None:
        return False
    return str(v).strip().lower() in ("1", "true", "y", "yes", "o", "예", "참")
