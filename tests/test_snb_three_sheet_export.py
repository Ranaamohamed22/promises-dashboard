"""Synthetic regression tests for the single three-sheet SNB Performance export."""
from copy import copy
from datetime import datetime
from io import BytesIO
from zoneinfo import ZoneInfo
import inspect
import unittest

import pandas as pd
from openpyxl import load_workbook, Workbook

from snb_performance import (
    build_snb_performance,
    build_three_sheet_snb_performance_workbook,
    _render_original_snb_processed_report,
    render_snb_performance_page,
)
from snb_portfolio_tab import (
    build_portfolio_summary,
    portfolio_summary_to_excel,
    render_portfolio_summary,
)


def workbook_bytes(frame):
    stream = BytesIO()
    frame.to_excel(stream, index=False, engine="openpyxl")
    return stream.getvalue()


class ThreeSheetSNBPerformanceTests(unittest.TestCase):
    def setUp(self):
        today = datetime.now(ZoneInfo("Africa/Cairo")).date().isoformat()
        self.portfolio = pd.DataFrame({
            "Account Number": ["0001", "0002", "0003"],
            "حالة المعالجة - التمويل": ["معالج", "غير معالج", "غير معالج"],
            "مبلغ المعالجة": [100, 200, 400],
            "Salesperson": ["Collector A", "Collector A", "Collector B"],
            "نوع المتنج-التمويل": ["CC", "PF", "RF"],
            "ملاحظات-التمويل": ["DPD30", "DPD60", "NPL"],
            "Net Amount": [1234.56, 2500.75, 4800.00],
        })
        self.payments = pd.DataFrame({
            "Customer Account Number": ["0002", "0002", "0003"],
            "Payment": [150, 50, 25],
            "Date of Creation": [today, today, today],
        })

    def test_three_sheets_equal_original_workbooks_cell_by_cell(self):
        portfolio_bytes = workbook_bytes(self.portfolio)
        result = build_snb_performance(portfolio_bytes, workbook_bytes(self.payments))
        table, _diagnostics = build_portfolio_summary(portfolio_bytes)
        output = build_three_sheet_snb_performance_workbook(
            result["processed_bytes"], result["daily_bytes"], table
        )
        combined = load_workbook(BytesIO(output))
        self.assertEqual(combined.sheetnames, ["المعالج", "سدادات اليوم", "المحفظة"])
        original_files = [
            result["processed_bytes"],
            result["daily_bytes"],
            portfolio_summary_to_excel(table),
        ]
        for title, source_bytes in zip(combined.sheetnames, original_files):
            with self.subTest(sheet=title):
                old = load_workbook(BytesIO(source_bytes)).active
                new = combined[title]
                self.assertEqual((old.max_row, old.max_column),
                                 (new.max_row, new.max_column))
                for row in old.iter_rows():
                    for cell in row:
                        copied = new.cell(cell.row, cell.column)
                        self.assertEqual(cell.value, copied.value)
                        self.assertEqual(cell.number_format, copied.number_format)
                        self.assertEqual(copy(cell.font), copy(copied.font))
                        self.assertEqual(copy(cell.fill), copy(copied.fill))
                        self.assertEqual(copy(cell.border), copy(copied.border))
                        self.assertEqual(copy(cell.alignment), copy(copied.alignment))
                self.assertEqual(old.freeze_panes, new.freeze_panes)
                self.assertEqual(old.auto_filter.ref, new.auto_filter.ref)
                for key, col in old.column_dimensions.items():
                    self.assertEqual(col.width, new.column_dimensions[key].width)

    def test_wrong_daily_sheet_fails_safe(self):
        portfolio_bytes = workbook_bytes(self.portfolio)
        result = build_snb_performance(portfolio_bytes, workbook_bytes(self.payments))
        table, _ = build_portfolio_summary(portfolio_bytes)
        wrong = Workbook()
        wrong.active.title = "Wrong Sheet"
        buffer = BytesIO()
        wrong.save(buffer)
        with self.assertRaisesRegex(ValueError, "سدادات اليوم"):
            build_three_sheet_snb_performance_workbook(
                result["processed_bytes"], buffer.getvalue(), table
            )

    def test_single_download_control_and_no_prepare_buttons(self):
        view = inspect.getsource(render_snb_performance_page)
        processed = inspect.getsource(_render_original_snb_processed_report)
        portfolio = inspect.getsource(render_portfolio_summary)
        self.assertEqual(view.count("st.download_button("), 1)
        self.assertNotIn("st.download_button(", processed)
        self.assertNotIn("st.download_button(", portfolio)
        self.assertNotIn("st.button(", view)
        self.assertNotIn("st.button(", portfolio)
        self.assertIn('key="snb_perf_download_combined"', view)
        self.assertIn('use_container_width=False', view)
        self.assertNotIn('st.tabs(', view)
        self.assertIn('📥 ملف تحميل الأداء', view)


if __name__ == "__main__":
    unittest.main()
