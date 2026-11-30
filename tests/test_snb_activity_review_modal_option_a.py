"""Regression guards for the SNB review modal's presentation-only option A."""
import ast
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]


class TestReviewModalOptionA(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        module = ast.parse((ROOT / "snb_activity_review_modal.py").read_text(encoding="utf-8"))
        values = {target.id: node.value.value
                  for node in module.body if isinstance(node, ast.Assign)
                  for target in node.targets if isinstance(target, ast.Name)
                  and isinstance(node.value, ast.Constant)}
        cls.js = values["_REVIEW_JS"]
        cls.css = values["_REVIEW_CSS"]
        cls.app = (ROOT / "app.py").read_text(encoding="utf-8")

    def test_single_title_with_count_pill(self):
        self.assertIn('@st.dialog("محتاجة مراجعة", width="large")', self.app)
        self.assertNotIn('el("h3"', self.js)
        self.assertIn('head.append(el("span","count"', self.js)

    def test_empty_tab_does_not_create_footer_or_approval(self):
        empty = self.js.index("if(!rows.length)")
        footer_guard = self.js.index("if(rows.length){", empty)
        footer = self.js.index('const foot=el("div","footer");', footer_guard)
        closing = self.js.index("    }\n  }\n  render();", footer)
        self.assertLess(empty, footer_guard)
        self.assertLess(footer_guard, footer)
        self.assertLess(self.js.index("foot.append(approve);root.append(foot);", footer), closing)
        self.assertIn('root.append(el("div","empty"', self.js[empty:footer_guard])
        self.assertNotIn('const foot=', self.js[empty:footer_guard])

    def test_approved_palette_and_shell_selector(self):
        self.assertIn("background:transparent", self.css)
        self.assertIn("rgba(91,227,154,.06)", self.css)
        self.assertIn("linear-gradient(135deg,#2fb5a6,#5be39a)", self.css)
        dialog = self.app[self.app.index('@st.dialog("محتاجة مراجعة"'):]
        self.assertIn('div:has(>section[role="dialog"])', dialog)
        self.assertIn("linear-gradient(140deg", dialog)
        self.assertIn('unsafe_allow_html=True', dialog)

    def test_submission_contract_and_previous_ui_guard_retained(self):
        self.assertIn('setTriggerValue("approve",{scope:data.scope,revision:data.revision,', self.js)
        self.assertIn('setStateValue("change",{scope:data.scope,revision:data.revision,seq:state.seq,', self.js)
        self.assertEqual(self.app.count("render_ui=False,"), 2)


if __name__ == "__main__":
    unittest.main()
