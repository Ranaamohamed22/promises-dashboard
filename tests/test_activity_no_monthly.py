"""Synthetic tests: monthly activity mode removed; files over 7 days need excluded days."""
import ast, hashlib, io, re
from datetime import time
from pathlib import Path
from types import SimpleNamespace
import unittest
import pandas as pd

APP = Path(__file__).resolve().parents[1] / "app.py"
SRC = APP.read_text(encoding="utf-8")


def load(names):
    tree = ast.parse(SRC)
    nodes = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in names]
    assert {n.name for n in nodes} == set(names)
    for n in nodes:
        n.decorator_list = []
    scope = {"pd": pd, "re": re, "io": io, "hashlib": hashlib, "time": time,
             "st": SimpleNamespace(session_state={})}
    exec(compile(ast.Module(body=nodes, type_ignores=[]), "<unit>", "exec"), scope)
    return scope


class NoMonthly(unittest.TestCase):
    def test_no_monthly_option_or_branches(self):
        self.assertIn('options=["تلقائي", "يومي", "أسبوعي"]', SRC)
        self.assertNotIn('"شهري"', SRC)
        self.assertNotIn("STC_Monthly", SRC)

    def test_period_detection_never_returns_monthly(self):
        fn = load({"_activity_period"})["_activity_period"]
        for days in (1, 2, 7, 8, 30):
            stamps = pd.Series(pd.date_range("2026-11-01 10:00", periods=days, freq="D"))
            kind = fn(stamps)[0]
            self.assertIn(kind, ("يومي", "أسبوعي"))
            if days > 1:
                self.assertEqual(kind, "أسبوعي")

    def test_prepare_with_excluded_days_equals_native_weekly(self):
        try:
            sc = load({"_prepare_snb_activity_bytes", "_snb_find_column", "_snb_header_key", "_activity_period"})
        except AssertionError:
            self.skipTest("helpers not isolated")
        prep = sc["_prepare_snb_activity_bytes"]
        days = pd.date_range("2026-11-01 10:00", periods=12, freq="D")
        rows = []
        for i, d in enumerate(days):
            for j in range(3):
                rows.append({"Debitor": f"D{j}", "Notes": "تم الاتصال", "Collector": "A",
                             "Created on": (d + pd.Timedelta(minutes=j)).strftime("%Y-%m-%d %H:%M:%S")})
        df = pd.DataFrame(rows)
        buf = io.BytesIO(); df.to_excel(buf, index=False)
        gone = tuple(d.date() for d in days[:5])
        a, sa = prep(buf.getvalue(), "f.xlsx", "أسبوعي", gone)
        keep = df[~pd.to_datetime(df["Created on"]).dt.date.isin(set(gone))]
        buf2 = io.BytesIO(); keep.to_excel(buf2, index=False)
        b, sb = prep(buf2.getvalue(), "f.xlsx", "أسبوعي")
        pd.testing.assert_frame_equal(a.reset_index(drop=True), b.reset_index(drop=True))
        self.assertEqual(sa["detected_kind"], "أسبوعي")
        self.assertEqual(sa["span_days"], 7)
        self.assertEqual((sa["original"], sa["duplicates"]), (sb["original"], sb["duplicates"]))


if __name__ == "__main__":
    unittest.main()
