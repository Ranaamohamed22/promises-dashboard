"""SNB Activity: hiding list 1 never changes special-row approval semantics.

Synthetic unit tests only; no bank/customer data. The real production
function is extracted from app.py without executing its Streamlit page.
"""
import ast
import hashlib
from pathlib import Path
import re
from types import SimpleNamespace
import unittest

import pandas as pd


FUNCTIONS = {
    "_snb_review_slash_rows", "_snb_review_trigger_reasons",
    "_snb_special_review_mask", "_snb_normalize_note",
    "_snb_commit_special_row_reviews",
    "_snb_commit_new_note_reviews",
    "_filter_snb_activity_period",
    "_activity_period",
}


def production_functions():
    path = Path(__file__).resolve().parents[1] / "app.py"
    tree = ast.parse(path.read_text(encoding="utf-8"))
    selected = [n for n in tree.body
                if isinstance(n, ast.FunctionDef) and n.name in FUNCTIONS]
    assert {n.name for n in selected} == FUNCTIONS
    for node in selected:
        node.decorator_list = []
    namespace = {
        "pd": pd,
        "re": re,
        "hashlib": hashlib,
        "st": SimpleNamespace(
            expander=lambda *a, **k: (_ for _ in ()).throw(
                AssertionError("legacy list-1 UI must never render")
            ),
            info=lambda *a, **k: (_ for _ in ()).throw(
                AssertionError("legacy list-1 hint must never render")
            ),
        ),
    }
    exec(compile(ast.Module(body=selected, type_ignores=[]),
                 "<legacy-review-check>", "exec"), namespace)
    return namespace


class DummyUpload:
    def getvalue(self):
        return b"synthetic-only-activity"


class TestLegacySpecialReviewHidden(unittest.TestCase):
    def setUp(self):
        self.f = production_functions()
        self.decisions = {}
        self.f["_snb_slash_row_decisions"] = lambda upload: self.decisions
        self.frame = pd.DataFrame({
            "Notes": [
                "تواصل / متابعة", "تواصل / متابعة",
                "إفادة عادية جديدة",
            ],
            "__ejada_parsed_created": pd.to_datetime([
                "2026-11-01 08:00:00",
                "2026-11-02 09:00:00",
                "2026-11-03 13:00:00",
            ]),
        }, index=[36, 71, 109])
        self.upload = DummyUpload()

    def gate(self, frame=None, approved_keys=()):
        return self.f["_snb_review_slash_rows"](
            self.frame if frame is None else frame, "Notes", self.upload,
            {}, {}, set(approved_keys), render_ui=False
        )

    def test_unapproved_special_rows_are_pending_without_rendering(self):
        decisions, complete = self.gate()
        self.assertIs(decisions, self.decisions)
        self.assertFalse(complete)
        self.assertEqual(decisions, {})

    def test_special_row_approval_from_modal_is_sufficient_for_gate(self):
        self.assertFalse(self.gate()[1])
        marked = self.f["_snb_special_review_mask"](
            self.frame["Notes"], set()
        )
        complete = self.f["_snb_commit_special_row_reviews"](
            {"71": "غير ناجحة", "36": "ناجحة"},
            [71, 36], self.decisions,
            self.frame, "Notes", marked, {},
        )
        self.assertTrue(complete)
        self.assertEqual(self.decisions, {"71": 0, "36": 1})
        self.assertTrue(self.gate()[1])

    def test_partial_approval_keeps_gate_closed(self):
        self.decisions["36"] = 1
        self.assertFalse(self.gate()[1])
        self.decisions["71"] = 0
        self.assertTrue(self.gate()[1])

    def test_approved_model_exemption_still_works(self):
        key = self.f["_snb_normalize_note"]("تواصل / متابعة")
        self.assertTrue(self.gate(approved_keys=[key])[1])

    def test_returns_identical_values_to_original_gate_conditions(self):
        marked = self.f["_snb_special_review_mask"](
            self.frame["Notes"], set()
        )
        for ratings in ({}, {"36": 1}, {"36": 1, "71": 0}):
            self.decisions.clear()
            self.decisions.update(ratings)
            flagged = self.frame.loc[
                marked & ~self.frame.index.map(str).isin(self.decisions)
            ]
            returned_decisions, reviewed = self.gate()
            self.assertIs(returned_decisions, self.decisions)
            self.assertEqual(reviewed, flagged.empty)

    def test_both_review_stores_remain_independent(self):
        manual = {}
        self.f["_snb_commit_new_note_reviews"](
            {"إفادة عادية جديدة": "ناجحة"},
            ["إفادة عادية جديدة"], manual,
        )
        self.assertEqual(manual, {"إفادة عادية جديدة": 1})
        self.assertEqual(self.decisions, {})
        self.assertFalse(self.gate()[1])
        self.decisions.update({"36": 1, "71": 0})
        self.assertTrue(self.gate()[1])
        self.assertEqual(manual, {"إفادة عادية جديدة": 1})

    def test_all_six_activity_modes_call_hidden_gate(self):
        source = (Path(__file__).resolve().parents[1] /
                  "app.py").read_text(encoding="utf-8")
        # Both weekly-first and daily/monthly/auto-first paths use the same
        # non-rendering completion gate; no period-specific bypass.
        self.assertEqual(source.count(
            "slash_row_decisions, slash_reviewed = _snb_review_slash_rows("
        ), 2)
        self.assertEqual(source.count("render_ui=False,"), 2)
        for mode in ("أسبوعي", "شهري", "يومي", "تلقائي"):
            self.assertIn(mode, source)
        self.assertIn("if activity_kind == \"أسبوعي\":", source)
        self.assertIn('if activity_kind == "يومي":', source)

    def test_period_window_boundaries_unchanged(self):
        timestamps = pd.to_datetime([
            "2026-11-30 11:59:59",
            "2026-11-30 12:00:00",
            "2026-11-30 12:00:01",
            "2026-11-30 16:00:00",
            "2026-11-30 16:00:01",
        ])
        frame = pd.DataFrame({"__ejada_parsed_created": timestamps})
        method = self.f["_filter_snb_activity_period"]
        first, _ = method(frame, "يومي", "first")
        second, _ = method(frame, "يومي", "second")
        whole, _ = method(frame, "يومي", "full")
        self.assertEqual(first.index.tolist(), [0, 1])
        self.assertEqual(second.index.tolist(), [2, 3])
        self.assertEqual(whole.index.tolist(), [0, 1, 2, 3, 4])


if __name__ == "__main__":
    unittest.main()
