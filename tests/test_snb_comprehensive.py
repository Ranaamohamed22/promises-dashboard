"""Regression tests for SNB comprehensive reporting (synthetic data only)."""
import unittest
from io import BytesIO
from openpyxl import Workbook, load_workbook
from snb_comprehensive import build_comprehensive_report

def make_workbook(headers, rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()

class TestSnbComprehensive(unittest.TestCase):
    def setUp(self):
        self.headers = ["Account Number", "DPD_BUCKET", "BUCKET_07", "BUCKET_08", "BUCKET_09"]
        self.rows = [
            ["A", "05 - 60", "05 - 60", "04 - 30", "03 - 20"],
            ["B", "03 - 20", "03 - 20", "02 - 10", "04 - 40"],
            ["C", "02 - 10", "02 - 10", "03 - 20", "04 - 40"],
            ["D", "05 - 60", "05 - 60", "04 - 30", "29 - 999 Writeoff"],
        ]
        self.source = make_workbook(self.headers, self.rows)

    def test_categories_and_writeoff_are_preserved(self):
        output, count, bucket_names, totals = build_comprehensive_report(self.source)
        sheet = load_workbook(BytesIO(output)).active
        self.assertEqual(count, 4)
        self.assertEqual(bucket_names, ("DPD_BUCKET", "BUCKET_09"))
        self.assertEqual(totals, {"معالج": 2, "غير معالج": 2, "direct": 1, "middle": 1})
        self.assertEqual([sheet.cell(1, col).value for col in range(6, 12)],
                         ["BN", "B-1", "B-2", "B-3", "BN - B1", "حالة المعالجة"])
        self.assertEqual([sheet.cell(row, 11).value for row in range(2, 6)],
                         ["معالج", "معالج", "غير معالج", "غير معالج"])
        self.assertEqual(sheet["E5"].value, "Writeoff")
        self.assertEqual(sheet["J5"].value, "Writeoff")
        self.assertTrue(sheet["J2"].value.startswith("="))
        self.assertEqual(sheet.max_column, 11)

    def test_reupload_does_not_duplicate_columns(self):
        once, _, _, first_counts = build_comprehensive_report(self.source)
        twice, _, _, second_counts = build_comprehensive_report(once)
        sheet = load_workbook(BytesIO(twice)).active
        self.assertEqual(sheet.max_column, 11)
        self.assertEqual(first_counts, second_counts)
        self.assertEqual(sheet["J5"].value, "Writeoff")

    def test_new_month_bucket_01_is_latest_and_legacy_fields_are_ignored(self):
        headers = ["Account Number", "DPD_BUCKET", "BUCKET 28", "Bucket_1",
                   "Bucket_6", "BUCKET 29", "BUCKET 01"]
        rows = [
            ["A", "05 - 90", "05 - 90", 0, 0, "04 - 60", "03 - 30"],
            ["B", "04 - 60", "04 - 60", 0, 0, "03 - 30", "04 - 60"],
            ["C", "04 - 60", "04 - 60", 0, 0, "04 - 60", "05 - 90"],
        ]
        output, count, bucket_names, totals = build_comprehensive_report(
            make_workbook(headers, rows)
        )
        self.assertEqual(count, 3)
        self.assertEqual(bucket_names, ("DPD_BUCKET", "BUCKET 01"))
        self.assertEqual(totals, {"معالج": 2, "غير معالج": 1, "direct": 1, "middle": 1})
        sheet = load_workbook(BytesIO(output)).active
        self.assertEqual(sheet["H2"].value, "=LEFT(G2,2)")
        self.assertEqual(sheet["L2"].value, "=VALUE(H2)-VALUE(LEFT(B2,2))")
        self.assertEqual(sheet["M4"].value, "غير معالج")

    def test_bucket_01_can_be_the_only_daily_snapshot(self):
        source = make_workbook(["Account", "DPD_BUCKET", "BUCKET_01"],
                               [["A", "04 - 60", "03 - 30"]])
        _, count, bucket_names, totals = build_comprehensive_report(source)
        self.assertEqual(count, 1)
        self.assertEqual(bucket_names, ("DPD_BUCKET", "BUCKET_01"))
        self.assertEqual(totals["direct"], 1)

    def test_missing_historical_buckets_is_rejected(self):
        source = make_workbook(["Account", "DPD_BUCKET", "Bucket_1"],
                               [["A", "03 - 20", "02 - 10"]])
        with self.assertRaisesRegex(ValueError, "BUCKET"):
            build_comprehensive_report(source)

    def test_invalid_first_bucket_cannot_be_treated(self):
        source = make_workbook(self.headers,
                               [["X", None, "04 - 30", "03 - 20", "02 - 10"]])
        _, count, _, totals = build_comprehensive_report(source)
        self.assertEqual(count, 1)
        self.assertEqual(totals["معالج"], 0)
        self.assertEqual(totals["غير معالج"], 1)

if __name__ == "__main__":
    unittest.main()
