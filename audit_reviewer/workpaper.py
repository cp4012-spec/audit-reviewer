"""조서/정산표 → 표준시트 변환 (양식 어댑터).

실제 조서는 헤더가 1행이 아니고 계정유형·회사마다 총괄표 구조가 다르다. 이 모듈은 머리글
앵커링으로 총괄표(단순·롤포워드)를 추출하고, 정산표 계정과 계정과목명으로 대사할 수 있는
표준시트(4.4)를 만든다. 계산·추출은 결정적 코드가, 증감사유 판단은 이후 AI가 한다.

- 가나다라 공통 템플릿: 과목 | 2024(전기) | [취득·처분·대체·상각] | 최초 | 수정사항 | 최종(당기)
- 새 양식(회사/계정)은 헤더 토큰만 추가하면 확장된다.
"""
import csv
import os

from openpyxl.utils import get_column_letter

STD_HEADER = ["engagement_id", "source_doc_type", "source_file", "std_account_code",
              "account_name", "period", "amount", "unit", "note",
              "qual_material_flag", "source_sheet", "source_cell"]

PREV_TOKENS = ("2024", "전기")          # 전기(기초) 열 식별
END_TOKENS = ("최종",)                   # 당기(기말) 열 식별
MOVEMENT_TOKENS = ("취득", "처분", "대체", "상각", "폐기", "차입", "상환", "평가")
_ACCUM = "감가상각누계액"


def _norm(v):
    return "" if v is None else str(v).replace(" ", "").replace("\n", "").replace("\t", "").strip()


def _num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    if not s or s.startswith("#"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _load(path):
    from openpyxl import load_workbook
    try:
        return load_workbook(path, data_only=True)
    except Exception:
        return load_workbook(path, data_only=True, read_only=True)


def _grid(ws, mr, mc):
    # iter_rows는 일반·read_only 모드 모두에서 동작(read_only는 ws.cell 랜덤접근 불가). context7 확인.
    g = {}
    for r, row in enumerate(ws.iter_rows(min_row=1, max_row=mr, max_col=mc, values_only=True), 1):
        for c, v in enumerate(row, 1):
            if v is not None:
                g[(r, c)] = v
    return g


def _col_with(g, row, mc, tokens):
    for c in range(1, mc + 1):
        h = _norm(g.get((row, c)))
        if h and any(t in h for t in tokens):
            return c
    return None


def _pair_accum(name, last_asset):
    """자산명 없이 반복되는 '감가상각누계액'을 직전 자산으로 귀속."""
    if _norm(name) == _ACCUM and last_asset:
        return f"{_ACCUM}({last_asset})"
    return name


def _account_col(g, hr, c_end, look=10):
    """계정 열 = '텍스트 + 같은 행 오른쪽(c_end 이내)에 숫자'가 있는 데이터 행의 최좌측 텍스트 열.
    섹션 마커('(2) I/S' 등 숫자 없는 텍스트)를 계정으로 오인하지 않는다. Ref 오프셋(S)도 대응."""
    for c in range(1, c_end):
        for r in range(hr + 1, hr + 1 + look):
            v = g.get((r, c))
            if isinstance(v, str) and v.strip() and any(
                    _num(g.get((r, cc))) is not None for cc in range(c + 1, c_end + 1)):
                return c
    return None


def _first_numeric_col(g, hr, acc_c, c_end, look=8):
    """계정 다음, c_end 이전의 '가장 왼쪽 숫자(전기) 열'. 머리글 손상(#REF!) 시 전기 폴백."""
    for c in range(acc_c + 1, c_end):
        for r in range(hr + 1, hr + 1 + look):
            if _num(g.get((r, c))) is not None:
                return c
    return None


def extract_lead(path, sheet=None, mr=70, mc=20):
    """총괄표(B/S·I/S 두 섹션)에서 계정별 전기/당기 + 롤포워드 검산 + note를 추출."""
    wb = _load(path)
    if sheet and sheet not in wb.sheetnames:
        wb.close()
        raise ValueError(f"시트 '{sheet}' 없음: {os.path.basename(path)} (가용: {wb.sheetnames})")
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    g = _grid(ws, mr, mc)
    MR, MC = mr, mc

    # '최종'(당기)과 '최초/수정사항'이 함께 있는 행만 섹션(B/S·I/S) 헤더로 인정(과대매칭 방지)
    header_rows = [r for r in range(1, MR + 1)
                   if _col_with(g, r, MC, END_TOKENS) and _col_with(g, r, MC, ("최초", "수정사항"))]
    out = []
    for hr in header_rows:
        c_end = _col_with(g, hr, MC, END_TOKENS)
        if not c_end:
            continue
        acc_c = _account_col(g, hr, c_end)       # 과목 = 데이터 행 최좌측 텍스트 열
        if acc_c is None:
            continue
        # 전기(PY): '2024/전기' 머리글 우선, 손상(#REF!)이면 계정 다음 첫 숫자열로 폴백
        c_prev = _col_with(g, hr - 1, MC, PREV_TOKENS) or _col_with(g, hr, MC, PREV_TOKENS)
        if not c_prev or c_prev <= acc_c or c_prev >= c_end:
            c_prev = _first_numeric_col(g, hr, acc_c, c_end)
        if not c_prev:
            continue
        move_cols = {c: _norm(g.get((hr, c))) for c in range(c_prev + 1, c_end)
                     if any(t in _norm(g.get((hr, c))) for t in MOVEMENT_TOKENS)}
        last_asset = None
        blanks = 0
        for r in range(hr + 1, MR + 1):
            a = _norm(g.get((r, acc_c)))
            if not a:
                # 값이 있으면 이어가고, 빈 행이 연속 3개면 섹션 종료(중간 소구분 빈 행은 허용)
                if any(_num(g.get((r, c))) is not None for c in (c_prev, c_end)):
                    continue
                blanks += 1
                if blanks >= 3 and r > hr + 2:
                    break
                continue
            blanks = 0
            if "합계" in a or "순액" in a or a.startswith("Net"):  # 총계/순액 → 섹션 종료
                break
            if "소계" in a or a == "계":                          # 중간 소계 → 스킵하고 계속
                continue
            prev, curr = _num(g.get((r, c_prev))), _num(g.get((r, c_end)))
            if prev is None and curr is None:
                continue
            label = _pair_accum(a, last_asset)
            if _ACCUM not in a:
                last_asset = a
            note = ""
            if move_cols:                        # 롤포워드 계정: 검산 + 요약을 note에
                z = lambda x: x or 0.0
                mv = {v: _num(g.get((r, c))) for c, v in move_cols.items()}
                calc = z(prev) + sum(z(x) for x in mv.values())
                ok = curr is not None and abs(calc - curr) < 1
                parts = " ".join(f"{k} {x:+,.0f}" for k, x in mv.items() if x)
                note = (f"[롤포워드] 기초 {z(prev):,.0f} → {parts or '이동 없음'} → 기말 {z(curr):,.0f}"
                        f" (검산 {'일치' if ok else '불일치'})")
            out.append({"account": label, "prev": prev, "curr": curr, "note": note,
                        "sheet": ws.title,
                        "prev_cell": f"{get_column_letter(c_prev)}{r}",
                        "curr_cell": f"{get_column_letter(c_end)}{r}"})
    wb.close()
    # 동일 계정 중복(섹션 중복) 제거 — 첫 값 유지
    seen, uniq = set(), []
    for row in out:
        if row["account"] in seen:
            continue
        seen.add(row["account"])
        uniq.append(row)
    return uniq


def extract_tb_amounts(path, names, sheet="TB", mr=200, mc=16):
    """정산표 TB에서 주어진 계정과목명의 전기말/당기말 금액을 뽑는다(금액 있는 것만)."""
    wb = _load(path)
    if sheet not in wb.sheetnames:
        wb.close()
        raise ValueError(f"시트 '{sheet}' 없음: {os.path.basename(path)} (가용: {wb.sheetnames})")
    ws = wb[sheet]
    g = _grid(ws, mr, mc)
    MR, MC = mr, mc
    hr = next((r for r in range(1, MR + 1)
               if _col_with(g, r, MC, ("계정과목",)) and _col_with(g, r, MC, ("당기말",))), None)
    if hr is None:
        wb.close()
        return {}
    c_name = _col_with(g, hr, MC, ("계정과목",))
    c_prev = _col_with(g, hr, MC, ("전기말",))
    c_fix = _col_with(g, hr, MC, ("당기말(수정)",)) or _col_with(g, hr, MC, ("당기말",))
    c_ini = _col_with(g, hr, MC, ("당기말(최초)",))
    want = set(names)
    found, last_asset = {}, None
    for r in range(hr + 1, MR + 1):
        raw = _norm(g.get((r, c_name)))
        if not raw:
            continue
        label = _pair_accum(raw, last_asset)
        if _ACCUM not in raw:
            last_asset = raw
        # 당기 = 수정 우선, 없으면 최초 (금액 있는 칸만). 증거셀은 실제 사용한 열로 기록(추적성).
        curr, curr_c = None, None
        if c_fix:
            curr = _num(g.get((r, c_fix)))
            if curr is not None:
                curr_c = c_fix
        if curr is None and c_ini:
            curr = _num(g.get((r, c_ini)))
            if curr is not None:
                curr_c = c_ini
        prev = _num(g.get((r, c_prev))) if c_prev else None
        if label in want and (curr is not None or prev is not None):
            found[label] = {
                "prev": prev, "curr": curr, "sheet": sheet,
                "prev_cell": f"{get_column_letter(c_prev)}{r}" if c_prev else "",
                "curr_cell": f"{get_column_letter(curr_c or c_name)}{r}"}
    wb.close()
    return found


_CIRCLED = set(chr(c) for c in range(0x2460, 0x2474))   # ① .. ⑳


def _strip_bullet(s):
    s = str(s).strip()
    while s and s[0] in _CIRCLED:
        s = s[1:].strip()
    return s


def gather_memo(path, sheet=None, mr=130, mc=12):
    """총괄표의 'Memo(계정별/주요계정 내역)' 서술을 계정별로 수집(단순 계정의 증감사유)."""
    wb = _load(path)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    g = _grid(ws, mr, mc)
    MR, MC = mr, mc
    start = None
    for r in range(1, MR + 1):
        joined = "".join(_norm(g.get((r, c))) for c in range(1, MC + 1))
        if "계정별내역" in joined or "주요계정내역" in joined:
            start = r
            break
    memo = {}
    if start is None:
        wb.close()
        return memo
    for r in range(start + 1, MR + 1):
        for c in range(1, MC + 1):
            v = g.get((r, c))
            if isinstance(v, str) and v.strip() and v.strip()[0] in _CIRCLED:
                acct = _strip_bullet(v)
                desc = " ".join(str(g.get((r, cc))).strip()
                                for cc in range(c + 1, MC + 1) if g.get((r, cc)))
                desc = desc.lstrip(": ").strip()
                if acct and desc:
                    memo[_norm(acct)] = desc
                break
    wb.close()
    return memo


def gather_breakdown(path, sheet=None, mr=130, mc=12):
    """'계정별 Breakdown'(은행별 구성 표)에서 블록별 (합계 → 구성요약)을 수집한다.
    블록 계정명이 총괄표 leaf명과 달라, '당기금액 == 블록 합계'로 매칭하도록 합계를 키로 둔다."""
    wb = _load(path)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    g = _grid(ws, mr, mc)
    MR, MC = mr, mc
    start = None
    for r in range(1, MR + 1):
        j = "".join(_norm(g.get((r, c))) for c in range(1, MC + 1))
        if "Breakdown" in j:
            start = r
            break
    out = {}
    if start is None:
        wb.close()
        return out
    for r in range(start, MR + 1):
        for c in range(1, MC + 1):
            v = g.get((r, c))
            if not (isinstance(v, str) and v.strip() and v.strip()[0] in _CIRCLED):
                continue
            # 이 블록의 오른쪽 경계 = 헤더 밴드에서 c 오른쪽에 처음 나오는 다음 블록(동그라미) 열(없으면 MC).
            # 옆 블록으로 새지 않으면서(경계 내) 금액열이 멀리(c+4 등) 있어도 놓치지 않게 한다.
            c_end = MC + 1
            for rr in range(r, min(r + 5, MR + 1)):
                for cc in range(c + 1, MC + 1):
                    vv = g.get((rr, cc))
                    if isinstance(vv, str) and vv.strip() and vv.strip()[0] in _CIRCLED:
                        c_end = min(c_end, cc)
                        break
            # 블록의 '금액'·'구분' 열을 서브헤더에서 찾는다(첫 매칭 우선, 블록 경계 내).
            amt_c, label_c, hdr = None, None, None
            for hr2 in range(r + 1, min(r + 5, MR + 1)):
                for cc in range(c, c_end):
                    h = _norm(g.get((hr2, cc)))
                    if "금액" in h and amt_c is None:
                        amt_c = cc
                    if "구분" in h and label_c is None:
                        label_c = cc
                if amt_c:
                    hdr = hr2
                    break
            if amt_c is None:
                continue
            if label_c is None:
                label_c = c
            items, total = [], None
            for rr in range(hdr + 1, min(hdr + 40, MR + 1)):
                # 다음(아래) 블록 마커를 만나면 이 블록은 합계 없이 종료 → 미기록(다음 블록 합계 오염 방지)
                marker = g.get((rr, c))
                if isinstance(marker, str) and marker.strip() and marker.strip()[0] in _CIRCLED:
                    break
                label = _norm(g.get((rr, label_c)))
                amt = _num(g.get((rr, amt_c)))
                if "합계" in label:
                    total = amt
                    break
                if not label or label == "구분" or amt in (None, 0):
                    continue
                items.append((label, amt))
            if total is not None:
                items.sort(key=lambda x: -abs(x[1]))
                comp = ", ".join(f"{k} {a/1e8:,.1f}억" for k, a in items[:3])
                out.setdefault(round(total), comp)   # 동일 합계 충돌 시 첫 블록 유지
    wb.close()
    return out


_ACTUARIAL_KW = ("퇴직급여", "확정급여", "연금", "전환금")   # '충당'은 대손충당금까지 매칭되어 제외 / gather_recalc과 동일 집합


def gather_recalc(path):
    """계리(퇴직급여/확정급여/연금) 재계산 상세시트가 있으면 그 제목을 반환(계리 계정 증감사유 맥락).
    '미수수익의 재계산' 같은 비계리 재계산은 제외한다."""
    wb = _load(path)
    title = None
    for s in wb.sheetnames:
        t = str(wb[s].cell(2, 1).value or "")
        if "재계산" in t and any(k in t for k in _ACTUARIAL_KW):
            title = t.strip()
            break
    wb.close()
    return title


def _row(eng, sdt, sfile, name, period, amt, note="", sheet="", cell=""):
    return {"engagement_id": eng, "source_doc_type": sdt, "source_file": sfile,
            "std_account_code": _norm(name), "account_name": name, "period": period,
            "amount": "" if amt is None else amt, "unit": "원", "note": note,
            "qual_material_flag": "", "source_sheet": sheet, "source_cell": cell}


def convert(out_csv, engagement_id, wp_paths, tb_path, tb_sheet="TB"):
    """조서들 + 정산표 → 표준시트 CSV. 반환: (경로, 통계)."""
    rows, names, seen = [], [], set()
    stats = {"조서계정": 0, "정산표매칭": 0, "롤포워드불일치": 0, "중복스킵": 0}

    def _add(sdt, sfile, name, period, amt, note, sheet, cell):
        key = (sdt, sfile, _norm(name), period)   # 같은 조서 중복 투입 등 → (원천·파일·계정·기간) 중복 차단
        if key in seen:
            stats["중복스킵"] += 1
            return
        seen.add(key)
        rows.append(_row(engagement_id, sdt, sfile, name, period, amt, note, sheet, cell))

    for wp in wp_paths:
        base = os.path.basename(wp)
        memo = gather_memo(wp)
        bd = gather_breakdown(wp)
        recalc = gather_recalc(wp)
        for a in extract_lead(wp):
            names.append(a["account"])
            stats["조서계정"] += 1
            if a["note"] and "불일치" in a["note"]:
                stats["롤포워드불일치"] += 1
            # 증감사유 note = 롤포워드 + Memo 서술 + 구성내역(Breakdown) + 계리 재계산(계리 계정)
            m = memo.get(_norm(a["account"]))
            comp = bd.get(round(a["curr"])) if a["curr"] is not None else None
            rc = recalc if (recalc and any(kw in a["account"] for kw in _ACTUARIAL_KW)) else None
            note = " | ".join(x for x in (
                a["note"], (f"[Memo] {m}" if m else ""), (f"[구성] {comp}" if comp else ""),
                (f"[재계산] {rc} 수행 — 계리 재계산으로 변동 검증" if rc else "")) if x)
            if a["prev"] is not None:
                _add("조서", base, a["account"], "전기", a["prev"], "", a["sheet"], a["prev_cell"])
            _add("조서", base, a["account"], "당기", a["curr"], note, a["sheet"], a["curr_cell"])

    tb = extract_tb_amounts(tb_path, names, tb_sheet)
    tbf = os.path.basename(tb_path)
    for name, v in tb.items():
        stats["정산표매칭"] += 1
        if v["prev"] is not None:
            _add("정산표", tbf, name, "전기", v["prev"], "", v["sheet"], v["prev_cell"])
        if v["curr"] is not None:
            _add("정산표", tbf, name, "당기", v["curr"], "", v["sheet"], v["curr_cell"])

    os.makedirs(os.path.dirname(os.path.abspath(out_csv)), exist_ok=True)
    with open(out_csv, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=STD_HEADER)
        w.writeheader()
        w.writerows(rows)
    stats["총행"] = len(rows)
    return out_csv, stats
