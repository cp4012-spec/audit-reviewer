import unittest

from audit_reviewer.schemas import validate_finding


def _base(**over):
    p = dict(engagement_id="E-001", account="INV", finding_type="증감사유_부족",
             severity="High", review_comment="c", basis="b", recommendation="r",
             evidence_ref_id="ev1")
    p.update(over)
    return p


class TestSchemas(unittest.TestCase):
    def test_valid(self):
        self.assertTrue(validate_finding(_base()))

    def test_missing_required(self):
        p = _base()
        del p["basis"]
        with self.assertRaises(Exception):
            validate_finding(p)

    def test_bad_finding_type(self):
        with self.assertRaises(Exception):
            validate_finding(_base(finding_type="이상한유형"))

    def test_bad_severity(self):
        with self.assertRaises(Exception):
            validate_finding(_base(severity="Critical"))

    def test_extra_field_rejected(self):
        with self.assertRaises(Exception):
            validate_finding(_base(unexpected="x"))

    def test_evidence_required_for_normal_type(self):
        with self.assertRaises(ValueError):
            validate_finding(_base(finding_type="숫자_불일치", evidence_ref_id=None))

    def test_evidence_optional_for_none_type(self):
        self.assertTrue(validate_finding(_base(
            finding_type="없음", severity="Low", review_comment="해당사항 없음",
            basis="-", recommendation="-", evidence_ref_id=None)))

    def test_evidence_optional_for_procedure_missing(self):
        self.assertTrue(validate_finding(_base(finding_type="절차_누락", evidence_ref_id=None)))

    def test_non_string_field_rejected(self):
        # 폴백/스키마 모두 문자열 타입 위반을 거부해야 한다
        with self.assertRaises(Exception):
            validate_finding(_base(engagement_id=123))


if __name__ == "__main__":
    unittest.main()
