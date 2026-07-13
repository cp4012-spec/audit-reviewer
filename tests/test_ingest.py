import unittest

from audit_reviewer.ingest import _parse_amount, _truthy, validate_and_clean


class TestAmountParsing(unittest.TestCase):
    def test_plain(self):
        self.assertEqual(_parse_amount("1,234,567"), 1234567.0)

    def test_paren_negative(self):
        self.assertEqual(_parse_amount("(1,000)"), -1000.0)

    def test_triangle_negative(self):
        self.assertEqual(_parse_amount("△500"), -500.0)

    def test_solid_triangle_negative(self):
        self.assertEqual(_parse_amount("▲250"), -250.0)

    def test_trailing_triangle_negative(self):
        self.assertEqual(_parse_amount("500△"), -500.0)

    def test_comma_trailing_minus(self):
        self.assertEqual(_parse_amount("1,000-"), -1000.0)

    def test_trailing_solid_triangle(self):
        self.assertEqual(_parse_amount("250▲"), -250.0)

    def test_trailing_minus(self):
        self.assertEqual(_parse_amount("100-"), -100.0)

    def test_numeric_passthrough(self):
        self.assertEqual(_parse_amount(9500000000), 9500000000.0)

    def test_blank(self):
        self.assertIsNone(_parse_amount(""))
        self.assertIsNone(_parse_amount(None))

    def test_nonnumeric(self):
        self.assertIsNone(_parse_amount("N/A"))


class TestTruthy(unittest.TestCase):
    def test_true_values(self):
        for v in ("1", "true", "Y", "예", "O"):
            self.assertTrue(_truthy(v))

    def test_false_values(self):
        for v in ("", "0", "n", None, "no"):
            self.assertFalse(_truthy(v))


class TestValidate(unittest.TestCase):
    def _rows(self):
        return [
            {"engagement_id": "E-001", "source_doc_type": "정산표", "source_file": "TB.xlsx",
             "std_account_code": "INV", "period": "당기", "amount": "9,480,000,000", "unit": "원"},
            {"engagement_id": "E-001", "source_doc_type": "조서", "source_file": "WP.xlsx",
             "std_account_code": "INV", "period": "전기", "amount": "5000000000", "unit": "원"},
        ]

    def test_ok(self):
        clean, warnings, errors = validate_and_clean(self._rows())
        self.assertEqual(errors, [])
        self.assertEqual(len(clean), 2)
        self.assertEqual(clean[0]["amount_raw"], 9480000000.0)

    def test_missing_required_col(self):
        rows = [{"engagement_id": "E-001", "source_doc_type": "정산표"}]  # amount 등 없음
        clean, warnings, errors = validate_and_clean(rows)
        self.assertTrue(errors)
        self.assertEqual(clean, [])

    def test_bad_period_warns(self):
        rows = self._rows()
        rows[0]["period"] = "중간기"
        clean, warnings, errors = validate_and_clean(rows)
        self.assertEqual(errors, [])
        self.assertTrue(any("period" in w for w in warnings))

    def test_empty_sheet(self):
        clean, warnings, errors = validate_and_clean([])
        self.assertTrue(errors)


if __name__ == "__main__":
    unittest.main()
