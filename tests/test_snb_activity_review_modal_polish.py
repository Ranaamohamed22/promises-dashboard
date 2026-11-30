"""Presentation-only guards for the SNB Activity review dialog polish."""
import ast
from pathlib import Path
import unittest


class TestReviewModalPolish(unittest.TestCase):
    def test_dialog_css_and_js_presentation_contract(self):
        source = (Path(__file__).resolve().parents[1] /
                  "snb_activity_review_modal.py").read_text(encoding="utf-8")
        module = ast.parse(source)
        values = {
            target.id: node.value.value
            for node in module.body if isinstance(node, ast.Assign)
            for target in node.targets if isinstance(target, ast.Name)
            and isinstance(node.value, ast.Constant)
        }
        js, css = values["_REVIEW_JS"], values["_REVIEW_CSS"]
        self.assertNotIn("كل الصفوف متاحة في الجدول القابل للتمرير", js)
        self.assertNotIn("الاقتراحات والتعديلات غير معتمدة حتى الضغط على اعتماد", js)
        self.assertIn("sort.onchange=()=>{state.sort=sort.value;render();};", js)
        self.assertIn("tabbar.append(sort);", js)
        self.assertNotIn("toolbar.append(sort)", js)
        self.assertIn("background:#0b1f31", css)
        self.assertIn(".ejada-review th{text-align:center}", css)
        self.assertIn("border-left:1px solid rgba(127,214,224,.16)", css)
        self.assertIn("height:30px;min-height:0", css)


if __name__ == "__main__":
    unittest.main()
