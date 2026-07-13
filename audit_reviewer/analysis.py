"""결정적 분석 로직 (순수 함수, DB·MCP 비의존).

- 금액 단위 정규화 (4.5)
- 전기 대비 변동 분석 (5.2)
- 파일 간 금액 불일치 (5.1)
- 중대도 산정 (5.6, 숫자 계열)
"""
import math

from .models import (
    UNIT_MULTIPLIERS, DEFAULT_RATE_THRESHOLD, DEFAULT_AMOUNT_RATIO,
    PRIMARY_SOURCE_PREFERENCE,
)


def _finite(x):
    """None·NaN·±Inf 금액을 0.0으로 안전화(대사 비교의 max/min 크래시·오탐 방지)."""
    return x if isinstance(x, (int, float)) and math.isfinite(x) else 0.0


def normalize_amount(amount, unit) -> float:
    mult = UNIT_MULTIPLIERS.get((unit or "원").strip(), 1)
    return float(amount) * mult


def pick_primary_source(figures, preference=PRIMARY_SOURCE_PREFERENCE):
    present = {f["source_doc_type"] for f in figures}
    for p in preference:
        if p in present:
            return p
    return next(iter(present)) if present else None


def account_variances(figures, primary_source=None):
    """primary_source(기본 정산표)의 전기·당기로 계정별 변동을 계산한다."""
    if primary_source is None:
        primary_source = pick_primary_source(figures)
    by_acct = {}
    for f in figures:
        if f["source_doc_type"] != primary_source:
            continue
        acct = f["std_account_code"]
        d = by_acct.setdefault(acct, {
            "std_account_code": acct, "account_name": f.get("account_name"),
            "prev": None, "curr": None, "note": None,
            "qual_material_flag": 0, "evidence_ref_id": None,
        })
        if f["period"] == "당기":
            d["curr"] = f["amount"]
            d["evidence_ref_id"] = f.get("evidence_ref_id")
            if f.get("note"):
                d["note"] = f.get("note")
            if f.get("qual_material_flag"):
                d["qual_material_flag"] = 1
        elif f["period"] == "전기":
            d["prev"] = f["amount"]
            if f.get("note") and not d["note"]:
                d["note"] = f.get("note")

    results = []
    for acct, d in by_acct.items():
        prev, curr = d["prev"], d["curr"]
        rec = dict(d, primary_source=primary_source)
        if prev is None or curr is None:
            rec.update(delta=None, rate=None, direction=None, kind="불완전(전기/당기 누락)")
            results.append(rec)
            continue
        delta = curr - prev
        if prev == 0:
            kind = "신규 발생" if curr != 0 else "변동 없음"
            rate = None
        else:
            sign_switch = (prev < 0) != (curr < 0)
            if prev < 0 or sign_switch:
                # 4.3: 음수 잔액·부호 전환은 변동률이 왜곡되므로 금액 기준만 적용(rate 미산정)
                kind = "부호 전환" if sign_switch else "음수 잔액 변동"
                rate = None
            else:
                kind = "변동"
                rate = abs(delta) / abs(prev)
        direction = "증가" if delta > 0 else ("감소" if delta < 0 else "동일")
        rec.update(delta=delta, rate=rate, direction=direction, kind=kind)
        results.append(rec)
    return results


def significant_variances(figures, amount_threshold, rate_threshold=DEFAULT_RATE_THRESHOLD,
                          primary_source=None):
    """금액(≥amount_threshold) 또는 변동률(≥rate_threshold) 기준, 또는 질적 중요성 플래그로 선별."""
    out = []
    for rec in account_variances(figures, primary_source):
        qual = bool(rec.get("qual_material_flag"))
        if rec["delta"] is None:
            if qual:  # 전기/당기 불완전이어도 질적 중요성이면 검토 대상
                rec["significant"] = True
                rec["reason"] = "질적중요성"
                out.append(rec)
            continue
        amt_hit = abs(rec["delta"]) >= amount_threshold
        rate_hit = rec["rate"] is not None and rec["rate"] >= rate_threshold
        newkind = rec["kind"] in ("신규 발생", "부호 전환")
        if amt_hit or rate_hit or qual:
            reasons = []
            if amt_hit:
                reasons.append("금액기준")
            if rate_hit:
                reasons.append("변동률기준")
            if qual:
                reasons.append("질적중요성")
            if newkind:
                reasons.append(rec["kind"])
            rec["significant"] = True
            rec["reason"] = "·".join(reasons)
            out.append(rec)
    return out


def cross_file_inconsistencies(figures, tolerance):
    """동일 (계정·기간)에 대해 원천 파일 간 금액 차이가 허용오차를 초과하면 불일치."""
    groups = {}
    for f in figures:
        groups.setdefault((f["std_account_code"], f["period"]), []).append(f)

    out = []
    for (acct, period), fs in groups.items():
        by_file = {}
        for f in fs:
            by_file.setdefault((f["source_doc_type"], f.get("source_file")), f)  # 파일 단위 첫 값
        # 허수 중복 라인 제거: 같은 계정을 여러 조서가 담고 그중 실값(≠0) 조서가 있으면,
        # 값이 0인 조서 라인(그 조서가 해당 계정을 실제로 담지 않는 빈 라인)은 대사에서 제외.
        js = [(k, fr) for k, fr in by_file.items() if k[0] == "조서"]
        if len(js) > 1 and any(abs(_finite(fr["amount"])) >= 1 for _, fr in js):
            for k, fr in js:
                if abs(_finite(fr["amount"])) < 1:
                    by_file.pop(k, None)
        if len(by_file) < 2:
            continue
        amounts = {f"{dt}·{sf}": _finite(fr["amount"]) for (dt, sf), fr in by_file.items()}
        max_diff = max(amounts.values()) - min(amounts.values())
        if max_diff > tolerance:
            rep = next((fr for (dt, sf), fr in by_file.items() if dt == "조서"), None) \
                or next(iter(by_file.values()))
            out.append({
                "std_account_code": acct, "period": period,
                "amounts": amounts, "max_diff": max_diff,
                "evidence_ref_id": rep.get("evidence_ref_id"),
                "account_name": rep.get("account_name"),
            })
    return out


def severity_for_amount(diff, pm):
    """숫자_불일치/합계_오류 중대도 (5.6): 차이≥PM High, PM×25%≤차이<PM Medium, else Low."""
    diff = abs(diff)
    if pm and diff >= pm:
        return "High"
    if pm and diff >= pm * DEFAULT_AMOUNT_RATIO:
        return "Medium"
    return "Low"
