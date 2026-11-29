"""Protect the SNB Portfolio tab from running with only one input file.

Synthetic UI-control checks, no bank/customer data.
"""
import ast
import inspect
import textwrap
import unittest

from snb_performance import render_snb_performance_page


class TestPortfolioUploadGate(unittest.TestCase):
    def test_portfolio_tab_requires_both_uploaded_files(self):
        source = textwrap.dedent(inspect.getsource(render_snb_performance_page))
        tree = ast.parse(source)
        # The tab toggle was removed: the shared upload gate now protects
        # the processed report and portfolio summary in the same else branch.
        guard = next(
            node for node in ast.walk(tree)
            if isinstance(node, ast.If)
            and isinstance(node.test, ast.BoolOp)
            and isinstance(node.test.op, ast.Or)
            and any(isinstance(child, ast.Compare) for child in node.test.values)
            and any(isinstance(stmt, ast.Call)
                    and isinstance(stmt.func, ast.Attribute)
                    and stmt.func.attr == "info"
                    for stmt in node.body)
            and any(isinstance(stmt, ast.Assign)
                    and any(isinstance(target, ast.Name)
                            and target.id == "processed_result"
                            for target in stmt.targets)
                    for stmt in node.orelse)
        )
        compiled = compile(ast.Expression(body=guard.test), "<portfolio_upload_guard>", "eval")
        upload = object()
        for portfolio, payments, should_block in [
            (None, None, True),
            (upload, None, True),
            (None, upload, True),
            (upload, upload, False),
        ]:
            with self.subTest(portfolio=portfolio is not None,
                              payments=payments is not None):
                actual = eval(compiled, {"__builtins__": {}}, {
                    "portfolio_file": portfolio,
                    "payments_file": payments,
                })
                self.assertEqual(actual, should_block)

        # Portfolio processing must run only with both files uploaded.
        self.assertFalse(any(
            isinstance(node, ast.Call)
            and isinstance(node.func, ast.Name)
            and node.func.id == "build_portfolio_summary"
            for statement in guard.body for node in ast.walk(statement)
        ))
        self.assertTrue(any(
            isinstance(node, ast.Call)
            and isinstance(node.func, ast.Name)
            and node.func.id == "build_portfolio_summary"
            for statement in guard.orelse for node in ast.walk(statement)
        ))


if __name__ == "__main__":
    unittest.main()
