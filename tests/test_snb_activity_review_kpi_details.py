"""The SNB Activity review KPI opens its dialog in one click; its pill shows on hover only.

Synthetic presentation-only checks. Production KPI builder extracted from app.py;
no dashboard data, report calculations, approval stores or exports are changed.
"""
import ast
from pathlib import Path
import re
import unittest


def production_kpi_html():
    source = (Path(__file__).resolve().parents[1] / "app.py").read_text(
        encoding="utf-8"
    )
    tree = ast.parse(source)
    nodes = [node for node in tree.body
             if isinstance(node, ast.FunctionDef)
             and node.name == "_snb_activity_glass_kpis"]
    assert len(nodes) == 1
    scope = {"re": re}
    exec(compile(ast.Module(body=nodes, type_ignores=[]),
                 "<SNB activity KPI presentation>", "exec"), scope)
    return scope["_snb_activity_glass_kpis"]


class TestSNBReviewKpiDetails(unittest.TestCase):
    def setUp(self):
        self.render = production_kpi_html()

    def _review(self, markup):
        match = re.search(
            r'<a href="#snb-activity-review" class="snb-act-kpi[^"]*">(.*?)</a>',
            markup, re.DOTALL
        )
        self.assertIsNotNone(match)
        return match

    def test_review_card_always_carries_its_pill(self):
        markup = self.render(81, 59, 17, 5, period="اليوم كله")
        review = self._review(markup)
        self.assertIn("محتاجة مراجعة", review.group(1))
        self.assertIn("<strong>5</strong>", review.group(1))
        self.assertIn("👁 عرض التفاصيل", review.group(1))
        self.assertIn("snb-pr-btn-open", review.group(1))
        self.assertNotIn('class="snb-act-kpi armed"', markup)
        self.assertEqual(markup.count("👁 عرض التفاصيل"), 4)

    def test_review_card_opens_dialog_in_one_click(self):
        # One click on the card follows the anchor to the bridge that opens the
        # two-tab review dialog; there is no first-click "armed" step any more.
        markup = self.render(81, 59, 17, 5, period="اليوم كله", review_armed=True)
        review = self._review(markup)
        self.assertIn('href="#snb-activity-review"', review.group(0))
        self.assertNotIn('class="snb-act-kpi armed"', markup)
        source = (Path(__file__).resolve().parents[1] / "app.py").read_text(
            encoding="utf-8")
        self.assertIn('key="snb_activity_review_modal_open"', source)
        self.assertNotIn("snb_rv_armed", source)
        # The pill is hidden at rest (so it is hidden again once the dialog closes
        # and the page redraws) and appears on hover or focus.
        self.assertIn(".snb-act-kpi-grid .snb-act-kpi .snb-pr-btn-open{opacity:0;visibility:hidden}", markup)
        self.assertIn(":hover .snb-pr-btn-open", markup)

    def test_other_cards_keep_their_hover_pill(self):
        for unresolved in (0, 1, 200):
            with self.subTest(unresolved=unresolved):
                markup = self.render(300, 100, 200 - unresolved, unresolved)
                self.assertEqual(markup.count("👁 عرض التفاصيل"), 4)
                self.assertIn("محتاجة مراجعة", markup)

    def test_no_upload_does_not_create_pill_even_when_armed(self):
        markup = self.render(None, None, None, 0, review_armed=True)
        self.assertNotIn("👁 عرض التفاصيل", markup)
        self.assertNotIn('href="#snb-activity-review"', markup)


if __name__ == "__main__":
    unittest.main()
