import unittest

from audit_reviewer import analysis


def fig(acct, period, amount, source="정산표", note=None, qual=0, ev=None, name=None, file="f.xlsx"):
    return {"std_account_code": acct, "period": period, "amount": float(amount),
            "source_doc_type": source, "source_file": file, "note": note,
            "qual_material_flag": qual, "evidence_ref_id": ev, "account_name": name or acct}


class TestNormalize(unittest.TestCase):
    def test_units(self):
        self.assertEqual(analysis.normalize_amount(10, "원"), 10)
        self.assertEqual(analysis.normalize_amount(10, "천원"), 10000)
        self.assertEqual(analysis.normalize_amount(10, "백만원"), 10000000)
        self.assertEqual(analysis.normalize_amount(10, "미상"), 10)  # 미인식 → 원


class TestVariance(unittest.TestCase):
    def test_basic_delta_rate(self):
        figs = [fig("INV", "전기", 5_000_000_000), fig("INV", "당기", 9_480_000_000, ev="e1")]
        v = analysis.account_variances(figs)[0]
        self.assertEqual(v["delta"], 4_480_000_000)
        self.assertAlmostEqual(v["rate"], 4_480_000_000 / 5_000_000_000)
        self.assertEqual(v["direction"], "증가")
        self.assertEqual(v["evidence_ref_id"], "e1")

    def test_new_account_prev_zero(self):
        figs = [fig("NEW", "전기", 0), fig("NEW", "당기", 100)]
        v = analysis.account_variances(figs)[0]
        self.assertEqual(v["kind"], "신규 발생")
        self.assertIsNone(v["rate"])

    def test_significant_amount(self):
        figs = [fig("INV", "전기", 5_000_000_000), fig("INV", "당기", 9_480_000_000)]
        sv = analysis.significant_variances(figs, amount_threshold=250_000_000, rate_threshold=0.05)
        self.assertEqual([s["std_account_code"] for s in sv], ["INV"])
        self.assertIn("금액기준", sv[0]["reason"])

    def test_not_significant(self):
        figs = [fig("AR", "전기", 2_900_000_000), fig("AR", "당기", 3_000_000_000)]
        sv = analysis.significant_variances(figs, amount_threshold=250_000_000, rate_threshold=0.05)
        self.assertEqual(sv, [])

    def test_qual_flag_forces_significant(self):
        figs = [fig("CASH", "전기", 480_000_000), fig("CASH", "당기", 500_000_000, qual=1)]
        sv = analysis.significant_variances(figs, amount_threshold=250_000_000, rate_threshold=0.05)
        self.assertEqual([s["std_account_code"] for s in sv], ["CASH"])
        self.assertIn("질적중요성", sv[0]["reason"])


class TestInconsistency(unittest.TestCase):
    def test_detects_and_tolerance(self):
        figs = [fig("INV", "당기", 9_500_000_000, source="조서", ev="wp"),
                fig("INV", "당기", 9_480_000_000, source="정산표", ev="tb")]
        out = analysis.cross_file_inconsistencies(figs, tolerance=0)
        self.assertEqual(len(out), 1)
        self.assertEqual(out[0]["max_diff"], 20_000_000)
        self.assertEqual(out[0]["evidence_ref_id"], "wp")  # 조서 우선
        # 허용오차가 크면 미검출
        self.assertEqual(analysis.cross_file_inconsistencies(figs, tolerance=20_000_000), [])

    def test_single_source_no_issue(self):
        figs = [fig("INV", "당기", 100, source="정산표")]
        self.assertEqual(analysis.cross_file_inconsistencies(figs, 0), [])

    def test_same_doctype_different_file(self):
        # 같은 문서유형(조서)·다른 파일 간 금액 차이도 검출해야 한다(5.1)
        figs = [fig("INV", "당기", 100, source="조서", file="A.xlsx", ev="a"),
                fig("INV", "당기", 130, source="조서", file="B.xlsx", ev="b")]
        out = analysis.cross_file_inconsistencies(figs, tolerance=0)
        self.assertEqual(len(out), 1)
        self.assertEqual(out[0]["max_diff"], 30)


class TestSeverity(unittest.TestCase):
    def test_bands(self):
        pm = 1_000_000_000
        self.assertEqual(analysis.severity_for_amount(1_200_000_000, pm), "High")
        self.assertEqual(analysis.severity_for_amount(300_000_000, pm), "Medium")
        self.assertEqual(analysis.severity_for_amount(20_000_000, pm), "Low")

    def test_boundaries(self):
        pm = 1_000_000_000
        self.assertEqual(analysis.severity_for_amount(pm, pm), "High")           # 차이 == PM
        self.assertEqual(analysis.severity_for_amount(pm * 0.25, pm), "Medium")   # 차이 == PM×25%
        self.assertEqual(analysis.severity_for_amount(pm * 0.25 - 1, pm), "Low")  # PM×25% 미만
        self.assertEqual(analysis.severity_for_amount(-pm, pm), "High")          # 음수 차이 → abs


class TestVarianceNegativeCases(unittest.TestCase):
    def test_prev_zero_amount_only(self):
        v = analysis.account_variances([fig("N", "전기", 0), fig("N", "당기", 3)])[0]
        self.assertEqual(v["kind"], "신규 발생")
        self.assertIsNone(v["rate"])

    def test_sign_switch_no_rate(self):
        v = analysis.account_variances([fig("S", "전기", -100), fig("S", "당기", 500)])[0]
        self.assertEqual(v["kind"], "부호 전환")
        self.assertIsNone(v["rate"])

    def test_negative_balance_no_rate(self):
        v = analysis.account_variances([fig("D", "전기", -100), fig("D", "당기", -500)])[0]
        self.assertEqual(v["kind"], "음수 잔액 변동")
        self.assertIsNone(v["rate"])

    def test_sign_switch_amount_basis_only(self):
        # 부호 전환은 금액 기준만 — 임계 미달·질적플래그 없으면 비유의(변동률 미적용)
        figs = [fig("S", "전기", -100), fig("S", "당기", 50)]
        sv = analysis.significant_variances(figs, amount_threshold=1000, rate_threshold=0.05)
        self.assertEqual(sv, [])


if __name__ == "__main__":
    unittest.main()
