"""4000 계정별 실증절차 체크리스트 — 감사절차 목록 추출 + 조서 증거 수집.

한공회 기본조서 '4000 계정별 실증절차(K-IFRS용)' 양식에서 계정별 감사절차 목록을 뽑고,
실제 조서에서 각 절차의 수행 증거(하위시트 제목 + 총괄표/명세서/계리재계산 신호)를 모은다.
증감분석과 동일하게 '추출·정리는 코드가, 수행/미수행/해당없음 판단은 AI가' 한다.
"""
import json
import os
import re

from . import workpaper as W

_NUM = re.compile(r"^\s*([1-9]\d*)\s*[.．](?!\d)")   # top-level "N." 감사절차(1 이상, '1.2' 세부단계 제외)
_PART = re.compile(r"^\s*Part\s+([123])(?!\d)")   # 'Part 1/2/3' 섹션('Part 10' 오인 방지)

# 우리 조서코드 → 4000 양식 시트명 (BB 차입금·사채는 양식에서 BBDD로 병합)
FORM_SHEET = {"A": "A", "BB": "BBDD", "CC": "CC", "D": "D", "I": "I", "EE": "EE", "G": "G", "S": "S"}

# 4000 목차(실증절차 시트)의 계정명
ACCOUNT_NAME = {
    "A": "현금및현금성자산, 장단기금융상품", "BB": "장단기차입금, 사채",
    "CC": "기타유동부채", "D": "기타유동자산", "I": "기타비유동자산",
    "EE": "퇴직급여부채, 급여", "G": "유형자산", "S": "기타이익, 기타비용",
}


def account_code_from_filename(path):
    """조서 파일명 → 계정 조서코드(A·BB·CC·D·I·EE·G·S).

    'A_현금및현금성자산_한빛테크_FY2025.xlsx' → 'A'. 토큰(_·-·공백 구분) 중 알려진
    조서코드가 있으면 그것을(예: 'WP_G_유형자산' → 'G'), 없으면 첫 토큰을 반환한다.
    알 수 없는 계정이면 첫 토큰이 반환되어 extract_procedures가 빈 목록→취입에서 스킵된다.
    """
    stem = os.path.splitext(os.path.basename(path))[0]
    tokens = [t for t in re.split(r"[_\-\s]+", stem) if t]
    for t in tokens:
        if t in FORM_SHEET:
            return t
    return tokens[0] if tokens else ""


_BUNDLE = os.path.join(os.path.dirname(__file__), "data", "procedures_4000.json")


def bundled_procedures(accounts=None):
    """프로그램에 내장된 한공회 4000 감사절차 목록(양식 파일 불필요)."""
    with open(_BUNDLE, encoding="utf-8") as fh:
        data = json.load(fh)
    return {c: data.get(c, []) for c in accounts} if accounts else data


def get_procedures(accounts=None, form_path=None):
    """감사절차 목록. form_path를 주면 그 양식에서 추출(커스텀), 없으면 프로그램 내장 사용."""
    if form_path:
        return extract_procedures(form_path, accounts)
    return bundled_procedures(accounts)


def _is_title(s):
    """설명 제목으로 볼 수 있는 셀인가 — 라벨·조서코드·회사명·섹션머리글·날짜·일반항목명 제외."""
    if len(s) < 3:
        return False
    if s.startswith("㈜") or s.startswith("("):
        return False
    if s in ("조서번호", "회사명"):
        return False
    if s.rstrip().endswith(":"):                        # 라벨 '작성자:' 등
        return False
    if re.match(r"^[^\s:]{1,20}\s*:\s*\S", s):           # 'label: value' 메타
        return False
    if any(m in s for m in ("작성자", "검토자", "일자", "전자서명", "결산일", "담당자")):
        return False
    if re.match(r"^Part\s+\d", s):                       # 섹션 머리글('Part 1' 등)
        return False
    if re.match(r"^[A-Za-z]{1,4}\d{0,4}$", s):           # 조서코드(A100, BB, A2 등)
        return False
    if re.match(r"^[\d\s:.\-/년월일]+$", s):             # 날짜/시간/숫자(슬래시 포함)
        return False
    if re.match(r"^\s*(\d+\s*[.．]\s*)?검토\s*절차$", s):  # '검토절차'/'1. 검토절차' 일반 항목명
        return False
    return True


def _s(v):
    return str(v).strip() if v is not None else ""


def _close(wb):
    try:
        wb.close()
    except Exception:
        pass


def extract_procedures(form_path, accounts=None):
    """4000 양식 → {계정코드: [ {part, no, title, assertions, ref, details:[...]} ]}.

    각 계정 시트의 Part 1(절차 예시)·Part 2(추가 고려)에서 번호매긴 top-level 감사절차만 뽑고,
    그 아래 (1)(2)/①② 등 세부단계는 details에 담는다. Part 3(감사인 추가절차 여백)은 제외.
    """
    wb = W._load(form_path)
    codes = accounts or list(FORM_SHEET)
    out = {}
    for code in codes:
        sheet = FORM_SHEET.get(code, code)
        if sheet not in wb.sheetnames:
            out[code] = []
            continue
        ws = wb[sheet]
        procs, part, cur = [], 0, None
        for row in ws.iter_rows(min_row=1, max_col=11, values_only=True):
            c1 = _s(row[0])
            c10 = _s(row[9]) if len(row) > 9 else ""
            c11 = _s(row[10]) if len(row) > 10 else ""
            mp = _PART.match(c1)
            if mp:
                part, cur = int(mp.group(1)), None
                continue
            if part not in (1, 2):
                continue
            if c1.startswith("감사절차"):   # 헤더행(감사절차 | 경영진주장 | 조서번호)
                continue
            m = _NUM.match(c1)
            if m:
                cur = {"part": part, "no": int(m.group(1)), "title": c1,
                       "assertions": c10, "ref": c11, "details": []}
                procs.append(cur)
            elif cur is not None and c1:
                cur["details"].append(c1)
        out[code] = procs
    _close(wb)
    return out


def _sheet_title(ws):
    """조서 하위시트 제목. 이 양식은 (2행,1열)이 설명 제목(예: '실재성 검토','월보와의 대사')이므로
    이를 1순위로 쓰고, 아니면 헤더 밴드(1~8행)에서 첫 설명 텍스트로 폴백한다."""
    rows = list(ws.iter_rows(min_row=1, max_row=8, max_col=8, values_only=True))
    if len(rows) >= 2 and rows[1]:                    # 1순위: 2행 1열의 설명 제목
        t = _s(rows[1][0])
        if _is_title(t):
            return t
    for row in rows:                                  # 폴백: 1열(제목 열)의 첫 설명 텍스트
        s = _s(row[0]) if row else ""
        if _is_title(s) and (" " in s or len(s) >= 5):   # 3~4자 무공백(인명 등)은 폴백에서 배제
            return s
    return ""


def gather_evidence(wp_path):
    """조서 파일 → 수행 증거 신호(AI 판정 입력).

    반환: sub_sheets [(시트명, 제목)], has_lead, has_breakdown, has_memo, recalc(제목 or None).
    하위시트 제목이 곧 절차 증거(예: 'A200 실재성 검토', 'G300 감가상각 적정성 검토')다.
    """
    wb = W._load(wp_path)
    subs = [(sn, _sheet_title(wb[sn])) for sn in wb.sheetnames]
    _close(wb)
    ev = {"sub_sheets": subs, "has_lead": False, "has_breakdown": False,
          "has_memo": False, "recalc": None, "errors": []}
    for key, fn in (("has_lead", lambda: len(W.extract_lead(wp_path)) > 0),
                    ("has_breakdown", lambda: len(W.gather_breakdown(wp_path)) > 0),
                    ("has_memo", lambda: len(W.gather_memo(wp_path)) > 0),
                    ("recalc", lambda: W.gather_recalc(wp_path))):
        try:
            ev[key] = fn()
        except Exception as e:
            ev["errors"].append(f"{key}: {type(e).__name__}: {e}")   # 실패를 '증거 없음'과 구분
    return ev


def build_checklist(form_path, account_wp, accounts=None):
    """계정별 {code, name, procedures, evidence}를 결합해 AI 판정용 입력을 만든다.

    account_wp = {계정코드: 조서파일경로}.
    """
    procs_by = extract_procedures(form_path, accounts)
    codes = accounts or list(procs_by)
    result = []
    for code in codes:
        result.append({
            "code": code,
            "name": ACCOUNT_NAME.get(code, code),
            "procedures": procs_by.get(code, []),
            "evidence": gather_evidence(account_wp[code]) if account_wp.get(code) else None,
        })
    return result
