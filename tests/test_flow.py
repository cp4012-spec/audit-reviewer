import os
import tempfile
import unittest

from audit_reviewer.store import Store
from audit_reviewer.rule_engine import RuleEngine
from audit_reviewer.reporter import Reporter
from audit_reviewer.schemas import validate_finding

SAMPLE = os.path.join(os.path.dirname(__file__), "..", "samples", "standard_E-001.csv")


class TestEndToEnd(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.db = os.path.join(self.tmp, "t.db")
        self.reports = os.path.join(self.tmp, "reports")
        self.store = Store(self.db)
        self.engine = RuleEngine(self.store)
        self.reporter = Reporter(self.store, self.reports)
        self.store.set_engagement_params("E-001", pm=1_000_000_000, company_id="C-01",
                                         industry="제조업", fiscal_year="FY25")

    def tearDown(self):
        self.store.close()

    def test_full_flow(self):
        res = self.engine.ingest("E-001", SAMPLE)
        self.assertTrue(res["ok"], res)
        self.assertEqual(res["rows"], 9)
        self.assertIsNotNone(res["run_id"])

        # 5.1 불일치: 재고자산 당기 (조서 9.5B vs 정산표/재무제표 9.48B), 차이 2천만 < PM×25% → Low
        inc = self.engine.inconsistencies("E-001")
        self.assertEqual(len(inc), 1)
        self.assertEqual(inc[0]["std_account_code"], "INV")
        self.assertEqual(inc[0]["max_diff"], 20_000_000)
        self.assertEqual(inc[0]["severity"], "Low")

        # 5.2 유의적 변동: INV(금액), CASH(질적중요성). AR 제외
        sv = {v["std_account_code"] for v in self.engine.significant_variances("E-001")}
        self.assertEqual(sv, {"INV", "CASH"})

        # 5.3 맥락: INV 전기 5B→당기 9.48B, note 없음(오탐 유발 데이터), evidence 존재
        ctx = self.store.account_context("E-001", "INV")
        self.assertTrue(ctx["found"])
        self.assertEqual(ctx["prev"], 5_000_000_000)
        self.assertEqual(ctx["curr"], 9_480_000_000)
        self.assertTrue(ctx["evidence_ref_id"])
        self.assertIn(ctx["note"], (None, ""))

        # AI 지적 저장 (증감사유_부족)
        payload = dict(engagement_id="E-001", account="INV", finding_type="증감사유_부족",
                       severity="High", review_comment="설명 부족", basis="+44.8억",
                       recommendation="원인·실사·충당금 확인", evidence_ref_id=ctx["evidence_ref_id"])
        validate_finding(payload)
        self.store.save_finding(source_engine="ai", is_finding=True, **payload)

        # 리포트: 규칙(숫자_불일치) + AI(증감사유_부족) = 2건
        findings = self.store.get_findings("E-001", only_findings=True)
        self.assertEqual(len(findings), 2)
        types = {f["finding_type"] for f in findings}
        self.assertEqual(types, {"숫자_불일치", "증감사유_부족"})

        md = self.reporter.build("E-001", "md")
        xlsx = self.reporter.build("E-001", "xlsx")
        self.assertTrue(os.path.getsize(md) > 0)
        self.assertTrue(os.path.getsize(xlsx) > 0)

    def test_none_finding_in_reviewed_section(self):
        # '없음'(충분)은 지적 통계에선 제외되지만, 리포트의 '검토·지적 없음' 섹션에는 표시된다.
        self.engine.ingest("E-001", SAMPLE)
        self.store.save_finding(source_engine="ai", engagement_id="E-001", account="AR",
                                finding_type="없음", severity="Low",
                                review_comment="증감사유 충분: 정상 범위 증가",
                                basis="전기 29억→당기 30억", recommendation="-",
                                evidence_ref_id=None, is_finding=False)
        # 지적 통계(only_findings)에서는 제외
        self.assertEqual(self.store.get_findings("E-001", only_findings=True), [])
        # 리포트에는 '검토·지적 없음' 섹션에 표시되고, 지적 총계에는 미포함
        with open(self.reporter.build("E-001", "md"), encoding="utf-8") as fh:
            md = fh.read()
        self.assertIn("검토·지적 없음", md)
        self.assertIn("증감사유 충분: 정상 범위 증가", md)
        self.assertIn("총 지적: **0건**", md)
        self.assertIn("검토·지적 없음(충분): 1건", md)

    def test_reupload_new_run_separates(self):
        r1 = self.engine.ingest("E-001", SAMPLE)
        r2 = self.engine.ingest("E-001", SAMPLE)
        self.assertNotEqual(r1["run_id"], r2["run_id"])
        self.assertEqual(self.store.current_run("E-001"), r2["run_id"])
        # 현재 run에는 이전 run 지적이 섞이지 않음
        self.engine.inconsistencies("E-001")
        self.assertEqual(len(self.store.get_findings("E-001", run_id=r1["run_id"])), 0)

    def test_record_ai_finding_path(self):
        # MCP record_finding 이 위임하는 로직: source_engine='ai' + is_finding + run 자동귀속
        self.engine.ingest("E-001", SAMPLE)
        ctx = self.store.account_context("E-001", "INV")
        fid = self.store.record_ai_finding("E-001", "INV", "증감사유_부족", "High",
                                           "c", "b", "r", ctx["evidence_ref_id"])
        rec = [r for r in self.store.get_findings("E-001") if r["finding_id"] == fid][0]
        self.assertEqual(rec["source_engine"], "ai")
        self.assertEqual(rec["is_finding"], 1)
        self.assertTrue(rec["run_id"])
        # '없음'은 is_finding=0 → 지적 통계에서 제외(리포트는 '검토·지적 없음' 섹션에 별도 표시)
        self.store.record_ai_finding("E-001", "AR", "없음", "Low", "해당사항 없음", "-", "-", None)
        self.assertEqual(len(self.store.get_findings("E-001", only_findings=True)), 1)

    def test_save_finding_requires_current_run(self):
        with self.assertRaises(ValueError):
            self.store.save_finding("ai", "E-999", "X", "없음", "Low", "c", "-", "-",
                                    None, is_finding=False)


if __name__ == "__main__":
    unittest.main()
