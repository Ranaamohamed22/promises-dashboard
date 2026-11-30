"""Regression: SNB monthly dedupe uses a date key; daily/weekly remain unchanged.

Extracts the actual production functions from app.py without starting Streamlit.
Only synthetic customer names and timestamps are used.
"""
import ast
import io
from datetime import time
from pathlib import Path
import re
import unittest

import pandas as pd


FUNCTIONS = (
    "_snb_header_key",
    "_snb_find_column",
    "_activity_period",
    "_prepare_snb_activity_bytes",
)


def activity_functions(original_monthly_logic=False):
    source = (Path(__file__).resolve().parents[1] / "app.py").read_text(encoding="utf-8")
    if original_monthly_logic:
        before = 'if report_kind in ("أسبوعي", "شهري"):'
        assert source.count(before) == 1
        source = source.replace(before, 'if report_kind == "أسبوعي":', 1)
    tree = ast.parse(source)
    selected = [n for n in tree.body if isinstance(n, ast.FunctionDef)
                and n.name in FUNCTIONS]
    assert {n.name for n in selected} == set(FUNCTIONS)
    # The in-app cache decorator isn't needed in this isolated logic test.
    for function in selected:
        function.decorator_list = []
    namespace = {"pd": pd, "io": io, "re": re, "time": time}
    exec(compile(ast.Module(body=selected, type_ignores=[]),
                 "<SNB Activity source>", "exec"), namespace)
    return namespace["_prepare_snb_activity_bytes"]


class TestSNBMonthlyDedupeByDate(unittest.TestCase):
    def setUp(self):
        # Same Debitor + Notes + Collector repeats on two distinct dates,
        # plus a duplicate on one date. A >7-day span triggers auto-monthly.
        frame = pd.DataFrame({
            "Debitor": ["TEST-001"] * 4,
            "Notes": ["وعد بالاتصال"] * 4,
            "Collector": ["Collector A"] * 4,
            "Created on": [
                "2026-11-01 08:00:00", "2026-11-01 09:00:00",
                "2026-11-02 10:00:00", "2026-11-10 11:00:00",
            ],
        })
        self.data = frame.to_csv(index=False).encode("utf-8-sig")
        self.current = activity_functions()
        self.previous = activity_functions(original_monthly_logic=True)

    def check_mode(self, mode, expected_rows, expected_duplicates):
        current, info = self.current(self.data, "synthetic.csv", mode)
        self.assertEqual(len(current), expected_rows)
        self.assertEqual(info["duplicates"], expected_duplicates)
        expected_times = (
            ["2026-11-01 08:00:00", "2026-11-02 10:00:00",
             "2026-11-10 11:00:00"]
            if mode in ("شهري", "تلقائي", "أسبوعي")
            else ["2026-11-01 08:00:00"]
        )
        self.assertEqual(current["Created on"].tolist(), expected_times)
        return current, info

    def test_monthly_keeps_one_row_per_calendar_day(self):
        current, info = self.check_mode("شهري", 3, 1)
        old, old_info = self.previous(self.data, "synthetic.csv", "شهري")
        self.assertEqual(len(old), 1)
        self.assertEqual(old_info["duplicates"], 3)
        self.assertEqual(current["__ejada_parsed_created"].dt.date.nunique(), 3)
        self.assertEqual(info["detected_kind"], "شهري")

    def test_auto_detected_monthly_uses_daily_key(self):
        self.check_mode("تلقائي", 3, 1)

    def test_weekly_matches_pre_change_exactly(self):
        current, info = self.current(self.data, "synthetic.csv", "أسبوعي")
        old, old_info = self.previous(self.data, "synthetic.csv", "أسبوعي")
        pd.testing.assert_frame_equal(current, old)
        self.assertEqual(info, old_info)
        self.assertEqual(len(current), 3)

    def test_daily_matches_pre_change_exactly(self):
        current, info = self.current(self.data, "synthetic.csv", "يومي")
        old, old_info = self.previous(self.data, "synthetic.csv", "يومي")
        pd.testing.assert_frame_equal(current, old)
        self.assertEqual(info, old_info)
        self.assertEqual(len(current), 1)


if __name__ == "__main__":
    unittest.main()
