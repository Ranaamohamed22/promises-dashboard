"""The SNB Activity review KPI has no hover-only details affordance.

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


class TestSNBReviewKpiNoDetails(unittest.TestCase):
    def setUp(self):
        self.render = production_kpi_html()

    def test_review_card_never_contains_details_button_even_on_hover(self):
        markup = self.render(81, 59, 17, 5, period="اليوم كله")
        review = re.search(
            r'<a href="#snb-activity-review" class="snb-act-kpi">(.*?)</a>',
            markup, re.DOTALL
        )
        self.assertIsNotNone(review)
        self.assertIn("محتاجة مراجعة", review.group(1))
        self.assertIn("<strong>5</strong>", review.group(1))
        self.assertNotIn("عرض التفاصيل", review.group(1))
        self.assertNotIn("snb-pr-btn-open", review.group(1))
        self.assertIn('href="#snb-activity-review"', review.group(0))
        # The three other cards retain the original hover-only affordance.
        self.assertEqual(markup.count("👁 عرض التفاصيل"), 3)
        self.assertEqual(markup.count('<span class="snb-pr-detail-btn snb-pr-btn-open">'), 3)

    def test_pending_and_empty_review_counts_preserve_other_buttons(self):
        for unresolved in (0, 1, 200):
            with self.subTest(unresolved=unresolved):
                markup = self.render(300, 100, 200 - unresolved, unresolved)
                self.assertEqual(markup.count("👁 عرض التفاصيل"), 3)
                self.assertIn("محتاجة مراجعة", markup)
                if unresolved:
                    self.assertIn(
                        'href="#snb-activity-review"', markup
                    )

    def test_no_upload_does_not_create_hover_details(self):
        markup = self.render(None, None, None, 0)
        self.assertNotIn("👁 عرض التفاصيل", markup)
        self.assertNotIn('href="#snb-activity-review"', markup)

    def test_review_card_is_exempt_from_old_hover_action_at_source(self):
        source = (Path(__file__).resolve().parents[1] / "app.py").read_text(
            encoding="utf-8"
        )
        self.assertIn(
            'if not blank_before_upload and label != "محتاجة مراجعة" else',
            source,
        )
        self.assertIn(
            'if label == "محتاجة مراجعة" and not blank_before_upload:',
            source,
        )


if __name__ == "__main__":
    unittest.main()
