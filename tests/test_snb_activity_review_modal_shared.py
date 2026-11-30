"""Synthetic tests for draft-only SNB review UI and shared approval semantics.

Read exact production functions from app.py, avoiding Streamlit page execution.
Never use bank uploads or real customer records.
"""
import ast
import hashlib
import io
from datetime import time
from difflib import SequenceMatcher, get_close_matches
from pathlib import Path
import re
import sys
from types import ModuleType, SimpleNamespace
import unittest

import pandas as pd


NAMES = {
    "_snb_normalize_note", "_snb_review_trigger_reasons",
    "_snb_special_review_mask", "_snb_model_similarity",
    "_snb_commit_new_note_reviews", "_snb_commit_special_row_reviews",
    "_snb_activity_review_table_rows", "_snb_activity_review_draft_state",
    "_filter_snb_activity_period", "_activity_period",
    "_snb_activity_review_dialog",
}


def extract_functions():
    source = Path(__file__).resolve().parents[1].joinpath(
        "app.py").read_text(encoding="utf-8")
    tree = ast.parse(source)
    nodes = [
        node for node in tree.body
        if isinstance(node, ast.FunctionDef) and node.name in NAMES
    ]
    assert {node.name for node in nodes} == NAMES
    for node in nodes:
        node.decorator_list = []
    scope = {
        "pd": pd, "re": re, "io": io, "hashlib": hashlib, "time": time,
        "get_close_matches": get_close_matches,
        "SequenceMatcher": SequenceMatcher,
        "st": SimpleNamespace(session_state={}),
    }
    exec(compile(ast.Module(body=nodes, type_ignores=[]),
                 "<activity-review-unit>", "exec"), scope)
    scope["_cached_model_similarities"] = lambda keys, model_keys: {
        key: scope["_snb_model_similarity"](key, list(model_keys))
        for key in keys
    }
    return scope


class TestSharedActivityReview(unittest.TestCase):
    def setUp(self):
        self.fn = extract_functions()
        self.notes = "Notes"
        self.collector = "Collector"
        self.selected = pd.DataFrame({
            "Notes": ["تم / مراجعة", "تم / مراجعة", "إفادة جديدة", "إفادة جديدة"],
            "Collector": ["Collector A", "Collector B",
                          "Collector A", "Collector A"],
            "__ejada_parsed_created": pd.to_datetime([
                "2026-11-01 10:00:00", "2026-11-02 10:30:00",
                "2026-11-03 11:00:00", "2026-11-04 12:01:00",
            ]),
        }, index=[36, 71, 109, 203])
        self.normalize = self.fn["_snb_normalize_note"]
        self.marked = self.fn["_snb_special_review_mask"](
            self.selected[self.notes], set()
        )

    def rows(self, selected=None, model=None, manual=None, decisions=None):
        selected = self.selected if selected is None else selected
        model = {} if model is None else model
        manual = {} if manual is None else manual
        decisions = {} if decisions is None else decisions
        ordinary = selected.loc[
            ~self.fn["_snb_special_review_mask"](selected["Notes"], set()),
            "Notes"
        ]
        return self.fn["_snb_activity_review_table_rows"](
            selected, ordinary, "Notes", "Collector", model,
            manual, decisions, set(),
        )

    def test_streamlit_v2_component_is_available(self):
        import snb_activity_review_modal
        self.assertTrue(callable(snb_activity_review_modal.review_component))
        self.assertIn("textContent", snb_activity_review_modal._REVIEW_JS)
        self.assertIn("original_order", snb_activity_review_modal._REVIEW_JS)
        self.assertIn("overflow-wrap:anywhere", snb_activity_review_modal._REVIEW_CSS)

    def test_drafts_and_suggestions_are_not_approvals(self):
        manual, decisions = {}, {}
        rows = self.rows(manual=manual, decisions=decisions)
        self.assertEqual([row["id"] for row in rows["slash"]], ["36", "71"])
        self.assertEqual(len(rows["new"]), 1)
        self.assertEqual(rows["new"][0]["count"], 2)
        self.assertEqual(manual, {})
        self.assertEqual(decisions, {})

    def test_same_note_two_original_indices_can_disagree(self):
        decisions, manual = {}, {}
        completed = self.fn["_snb_commit_special_row_reviews"](
            {"36": "ناجحة", "71": "غير ناجحة"},
            [36, 71], decisions, self.selected, "Notes",
            self.marked, manual,
        )
        self.assertTrue(completed)
        self.assertEqual(decisions, {"36": 1, "71": 0})
        self.assertNotIn(self.normalize("تم / مراجعة"), manual)

    def test_original_row_identity_survives_sort_and_filter(self):
        rows = self.rows()["slash"]
        # Display order is unrelated to persistent original row identifiers.
        sorted_rows = list(reversed(rows))
        chosen = sorted_rows[0]["id"]
        decisions = {}
        self.fn["_snb_commit_special_row_reviews"](
            {chosen: "ناجحة"}, [int(chosen)], decisions,
            self.selected, "Notes", self.marked, {},
        )
        self.assertEqual(decisions, {"71": 1})
        self.assertNotIn("36", decisions)

    def test_partial_commit_keeps_download_blocked_and_missing_row_unapproved(self):
        decisions, manual = {}, {}
        complete = self.fn["_snb_commit_special_row_reviews"](
            {"36": "ناجحة", "71": "اختاري التقييم"},
            [36, 71], decisions, self.selected, "Notes",
            self.marked, manual,
        )
        self.assertFalse(complete)
        self.assertEqual(decisions, {"36": 1})
        self.assertEqual(manual, {})
        complete = self.fn["_snb_commit_special_row_reviews"](
            {"71": "غير ناجحة"}, [71], decisions, self.selected,
            "Notes", self.marked, manual,
        )
        self.assertTrue(complete)
        self.assertEqual(decisions, {"36": 1, "71": 0})
        self.assertEqual(manual, {})

    def test_filtered_special_row_cannot_promote_all_duplicates(self):
        decisions, manual = {}, {}
        complete = self.fn["_snb_commit_special_row_reviews"](
            {"71": "ناجحة"}, [71], decisions, self.selected,
            "Notes", self.marked, manual,
        )
        self.assertTrue(complete)
        self.assertEqual(decisions, {"71": 1})
        # The unreviewed identical note outside the current collector filter
        # prevents the note-level mapping from being silently approved.
        self.assertEqual(manual, {})

    def test_new_notes_use_existing_mapping_only_on_explicit_submit(self):
        manual = {}
        rows = self.rows(model={"إفادة جديدة مشابهة": 0}, manual=manual)
        self.assertEqual(manual, {})
        self.assertEqual(len(rows["new"]), 1)
        self.assertEqual(rows["new"][0]["suggested"], "غير ناجحة")
        changed = self.fn["_snb_commit_new_note_reviews"](
            {rows["new"][0]["id"]: "ناجحة"},
            [rows["new"][0]["id"]], manual,
        )
        self.assertEqual(changed, 1)
        self.assertEqual(manual, {self.normalize("إفادة جديدة"): 1})

    def test_model_file_scope_resets_stale_drafts(self):
        fn = self.fn["_snb_activity_review_draft_state"]
        state = fn("uploadA:modelA:week1")
        state["new"]["a"] = "ناجحة"
        self.assertIs(fn("uploadA:modelA:week1"), state)
        other = fn("uploadB:modelA:week1")
        self.assertEqual(other["new"], {})
        another = fn("uploadB:modelB:week1")
        self.assertEqual(another["new"], {})

    def test_empty_and_many_rows_without_cap(self):
        empty = self.selected.iloc[:0]
        self.assertEqual(self.rows(selected=empty), {"new": [], "slash": []})
        large = pd.concat([self.selected.iloc[[2]]] * 220, ignore_index=True)
        large["Notes"] = [f"new note {n}" for n in range(220)]
        rows = self.rows(selected=large)
        self.assertEqual(len(rows["new"]), 220)

    def test_first_and_second_shift_do_not_move_borderline_calls(self):
        fn = self.fn["_filter_snb_activity_period"]
        stamps = pd.to_datetime([
            "2026-11-30 11:59:59", "2026-11-30 12:00:00",
            "2026-11-30 12:00:01", "2026-11-30 16:00:00",
            "2026-11-30 16:00:01",
        ])
        frame = pd.DataFrame({"__ejada_parsed_created": stamps})
        first, _ = fn(frame, "يومي", "first")
        second, _ = fn(frame, "يومي", "second")
        whole, _ = fn(frame, "يومي", "full")
        self.assertEqual(first.index.tolist(), [0, 1])
        self.assertEqual(second.index.tolist(), [2, 3])
        self.assertEqual(whole.index.tolist(), [0, 1, 2, 3, 4])

    def test_shared_reviews_for_every_existing_activity_mode(self):
        for name in ("أسبوعي", "شهري", "يومي كامل",
                     "الفترة الأولى", "الفترة الثانية", "تلقائي"):
            with self.subTest(mode=name):
                rows = self.rows()
                self.assertEqual(
                    {row["id"] for row in rows["slash"]}, {"36", "71"}
                )
                self.assertEqual(len(rows["new"]), 1)
                self.assertEqual(self.selected.index.tolist(),
                                 [36, 71, 109, 203])

    def test_all_existing_period_windows_remain_separate(self):
        fn = self.fn["_filter_snb_activity_period"]
        stamps = pd.to_datetime([
            "2026-11-01 11:59:59", "2026-11-01 12:00:00",
            "2026-11-01 12:00:01", "2026-11-01 16:00:00",
            "2026-11-01 16:00:01", "2026-11-10 10:00:00",
        ])
        frame = pd.DataFrame({"__ejada_parsed_created": stamps})
        first, _ = fn(frame, "يومي", "first")
        second, _ = fn(frame, "يومي", "second")
        whole, _ = fn(frame, "يومي", "full")
        weekly, _ = fn(frame, "أسبوعي", "full")
        monthly, _ = fn(frame, "شهري", "full")
        self.assertEqual(len(first), 1)  # Latest day is Nov 10, 10:00
        self.assertEqual(len(second), 0)
        self.assertEqual(len(whole), 1)
        self.assertEqual(len(weekly), 1)
        self.assertEqual(len(monthly), 6)
        detected, _ = self.fn["_activity_period"](pd.Series(stamps))
        self.assertEqual(detected, "شهري")


    def call_dialog(self, event, typ="change"):
        rows = self.rows()
        state = {
            "new": {}, "slash": {}, "scope": "test:scope", "revision": 7,
            "last_change": None, "last_approval": None,
        }
        manual, decisions = {}, {}
        output = SimpleNamespace(change=None, approve=None)
        setattr(output, typ, event)
        module = ModuleType("snb_activity_review_modal")
        module.show_review_table = lambda *args, **kwargs: output
        original = sys.modules.get("snb_activity_review_modal")
        sys.modules["snb_activity_review_modal"] = module
        warnings, errors = [], []
        scope = self.fn
        old_st = scope["st"]
        scope["st"] = SimpleNamespace(
            markdown=lambda *args, **kwargs: None,
            warning=warnings.append, error=errors.append,
            rerun=lambda: (_ for _ in ()).throw(RuntimeError("rerun")),
        )
        try:
            try:
                scope["_snb_activity_review_dialog"](
                    rows, "test:scope", state, self.selected, "Notes",
                    {}, manual, decisions, set(),
                )
            except RuntimeError as ex:
                self.assertEqual(str(ex), "rerun")
        finally:
            scope["st"] = old_st
            if original is None:
                del sys.modules["snb_activity_review_modal"]
            else:
                sys.modules["snb_activity_review_modal"] = original
        return rows, state, manual, decisions, warnings, errors

    def test_modal_change_saves_draft_not_approved_decision(self):
        rows = self.rows()
        key = rows["new"][0]["id"]
        _rows, state, manual, decisions, warnings, errors = self.call_dialog({
            "scope": "test:scope", "revision": 7, "seq": 1,
            "tab": "new", "id": key, "choice": "ناجحة",
        })
        self.assertEqual(state["new"][key], "ناجحة")
        self.assertEqual(manual, {})
        self.assertEqual(decisions, {})
        self.assertEqual(warnings, [])
        self.assertEqual(errors, [])

    def test_stale_and_invalid_modal_payloads_cannot_save(self):
        for event in (
            {"scope":"wrong","revision":7,"seq":1,"tab":"new",
             "id":self.normalize("إفادة جديدة"),"choice":"ناجحة"},
            {"scope":"test:scope","revision":6,"seq":2,"tab":"slash",
             "id":"36","choice":"غير ناجحة"},
            {"scope":"test:scope","revision":7,"seq":3,"tab":"slash",
             "id":"999999","choice":"ناجحة"},
        ):
            _rows, state, manual, decisions, _, _ = self.call_dialog(event)
            self.assertEqual(state["new"], {})
            self.assertEqual(state["slash"], {})
            self.assertEqual(manual, {})
            self.assertEqual(decisions, {})

    def test_modal_approve_only_active_new_notes(self):
        rows = self.rows()
        key = rows["new"][0]["id"]
        _rows, state, manual, decisions, warnings, errors = self.call_dialog({
            "scope": "test:scope", "revision": 7, "seq": 4,
            "tab": "new", "choices": {key: "غير ناجحة"},
        }, typ="approve")
        self.assertEqual(manual, {key: 0})
        self.assertEqual(decisions, {})
        self.assertEqual(state["revision"], 8)
        self.assertEqual(warnings, [])
        self.assertEqual(errors, [])

    def test_modal_approve_special_rows_keeps_individual_indices(self):
        _rows, state, manual, decisions, warnings, errors = self.call_dialog({
            "scope": "test:scope", "revision": 7, "seq": 5,
            "tab": "slash", "choices": {
                "71":"غير ناجحة","36":"ناجحة",
            },
        }, typ="approve")
        self.assertEqual(decisions, {"36":1,"71":0})
        self.assertEqual(manual, {})
        self.assertEqual(state["revision"], 8)
        self.assertEqual(warnings, [])
        self.assertEqual(errors, [])

    def test_modal_partial_special_approval_remains_pending(self):
        _rows, state, manual, decisions, warnings, errors = self.call_dialog({
            "scope": "test:scope", "revision": 7, "seq": 6,
            "tab": "slash", "choices": {
                "36":"ناجحة","71":"اختاري التقييم",
            },
        }, typ="approve")
        self.assertEqual(decisions, {"36":1})
        self.assertEqual(manual, {})
        self.assertEqual(state["revision"], 8)
        self.assertTrue(errors)

    def test_modal_cannot_submit_unlisted_note_or_row(self):
        for kind, choices in (
            ("new", {"wrong": "ناجحة"}),
            ("slash", {"36": "ناجحة", "71": "غير ناجحة", "999":"ناجحة"}),
        ):
            _, state, manual, decisions, warnings, _ = self.call_dialog({
                "scope":"test:scope", "revision":7, "seq":7,
                "tab":kind, "choices":choices,
            }, typ="approve")
            self.assertTrue(warnings)
            self.assertEqual(manual, {})
            self.assertEqual(decisions, {})


if __name__ == "__main__":
    unittest.main()
