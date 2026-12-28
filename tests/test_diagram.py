"""The kit diagram shows what the kit has now, and leaves no function or method out."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tools"))
import kit_diagram  # noqa: E402


class Diagram(unittest.TestCase):
    def setUp(self):
        self.text = kit_diagram.PAGE.read_text(encoding="utf-8")

    def test_the_page_is_the_one_the_tool_builds(self):
        self.assertEqual(kit_diagram.check(self.text), [])

    def test_a_wrong_result_is_found(self):
        right = """<code class="res">'AA'</code>"""
        self.assertEqual(self.text.count(right), 1)
        problems = kit_diagram.check(self.text.replace(right, right.replace("AA", "AB")))
        self.assertIn("xcol(27) gives 'AA', and the diagram says 'AB'", problems)

    def test_a_changed_signature_is_found(self):
        before = len(kit_diagram.PROBLEMS)
        kit_diagram.agree("xcol(col)", "xcol", lambda col, base=26: 0, [("col", "str | int", "")])
        found = kit_diagram.PROBLEMS[before:]
        del kit_diagram.PROBLEMS[before:]
        self.assertEqual(found, ["the diagram shows xcol(col), and the kit has xcol(col, base=26)",
                                 "xcol: the diagram has rows for ['col'], and the kit's arguments are ['col', 'base']"])

    def test_a_new_function_and_a_new_method_are_found(self):
        kit_diagram.space["xnew"] = lambda value: value
        kit_diagram.space["XAd"].back = lambda self: self
        try:
            problems = kit_diagram.check(self.text)
        finally:
            del kit_diagram.space["xnew"]
            del kit_diagram.space["XAd"].back
        self.assertIn("not in the diagram: xnew", problems)
        self.assertIn("not in the diagram: XAd.back", problems)


if __name__ == "__main__":
    unittest.main()
