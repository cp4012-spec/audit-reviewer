"""규칙기반 엔진 (설계서 5.1 / 5.2). AI 미호출·결정적. 불일치는 규칙 Finding으로 직접 저장."""
import os

from . import ingest as _ingest
from . import analysis as _analysis
from .models import DEFAULT_AMOUNT_RATIO, DEFAULT_RATE_THRESHOLD


class RuleEngine:
    def __init__(self, store):
        self.store = store

    def ingest(self, engagement_id, file_path):
        """새 ReviewRun 생성 + 표준시트 적재 + 무결성 검증(4.4/4.5)."""
        rows = _ingest.parse_standard_sheet(file_path)
        clean, warnings, errors = _ingest.validate_and_clean(rows)
        if errors:
            return {"ok": False, "run_id": None, "rows": 0,
                    "errors": errors, "warnings": warnings}

        run_id, seq = self.store.create_review_run(engagement_id, file_path)
        base = os.path.basename(file_path)
        for rec in clean:
            eid = self.store.add_evidence_ref(
                engagement_id, rec["source_doc_type"], rec["source_file"] or base,
                rec["source_sheet"] or "STD", rec["source_cell"] or f"row{rec['row']}",
                rec["amount_raw"])
            amt = _analysis.normalize_amount(rec["amount_raw"], rec["unit"])
            self.store.add_account_figure(engagement_id, run_id, rec, amt, eid)
        self.store.commit()

        # 4.4: 유의적 변동 계정의 빈 note(증감사유) 경고 — PM이 설정돼 있으면 best-effort
        eng = self.store.get_engagement(engagement_id)
        if eng and eng.get("pm"):
            figs = self.store.get_figures(engagement_id, run_id)
            at = eng.get("amount_threshold")
            if at is None:
                at = eng["pm"] * DEFAULT_AMOUNT_RATIO
            rt = eng.get("rate_threshold")
            rt = DEFAULT_RATE_THRESHOLD if rt is None else rt
            for v in _analysis.significant_variances(figs, at, rt):
                if not v.get("note"):
                    warnings.append(
                        f"유의적 변동 계정 {v['std_account_code']}의 note(증감사유)가 비어 있어 "
                        f"'증감사유_부족' 오탐 가능(4.4).")

        return {"ok": True, "run_id": run_id, "seq": seq, "rows": len(clean),
                "errors": [], "warnings": warnings}

    def _params(self, engagement_id):
        e = self.store.get_engagement(engagement_id) or {}
        pm = e.get("pm") or 0.0
        amount_threshold = e.get("amount_threshold")
        if amount_threshold is None:
            amount_threshold = pm * DEFAULT_AMOUNT_RATIO
        rate = e.get("rate_threshold")
        rate = DEFAULT_RATE_THRESHOLD if rate is None else rate
        tol = e.get("tolerance") or 0.0
        return pm, amount_threshold, rate, tol

    def inconsistencies(self, engagement_id):
        """파일 간 금액 불일치(5.1). 규칙 Finding(source_engine='rule') 저장 후 목록 반환."""
        run_id = self.store.current_run(engagement_id)
        if run_id is None:
            return []
        figs = self.store.get_figures(engagement_id, run_id)
        pm, _amount_threshold, _rate, tol = self._params(engagement_id)
        saved = []
        for iss in _analysis.cross_file_inconsistencies(figs, tol):
            sev = _analysis.severity_for_amount(iss["max_diff"], pm)
            amounts_str = ", ".join(f"{s} {v:,.0f}" for s, v in iss["amounts"].items())
            fid = self.store.save_finding(
                source_engine="rule", engagement_id=engagement_id, account=iss["std_account_code"],
                finding_type="숫자_불일치", severity=sev,
                review_comment=f"{iss['std_account_code']} ({iss['period']}) 파일 간 금액이 일치하지 않습니다.",
                basis=f"파일별 금액 [{amounts_str}], 최대 차이 {iss['max_diff']:,.0f} (허용오차 {tol:,.0f} 초과).",
                recommendation="수정분개 반영 여부 또는 명세서 집계 오류를 확인하십시오.",
                evidence_ref_id=iss["evidence_ref_id"], run_id=run_id)
            saved.append(dict(iss, finding_id=fid, severity=sev))
        return saved

    def significant_variances(self, engagement_id):
        """유의적 변동 계정 목록(5.2). 결정적·AI 미호출."""
        run_id = self.store.current_run(engagement_id)
        if run_id is None:
            return []
        figs = self.store.get_figures(engagement_id, run_id)
        _pm, amount_threshold, rate, _tol = self._params(engagement_id)
        return _analysis.significant_variances(figs, amount_threshold, rate)
