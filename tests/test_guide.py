"""The kit user guide shows what the kit does now, and leaves no kit name out."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tools"))
import guide_check  # noqa: E402


class Guide(unittest.TestCase):
    def test_every_example_and_every_name(self):
        problems, _ = guide_check.check(guide_check.GUIDE.read_text(encoding="utf-8"))
        self.assertEqual(problems, [])

    def test_a_wrong_result_and_a_missing_name_are_found(self):
        problems, _ = guide_check.check("```python\nxcol(27)      # → 'AB'\n```\n")
        self.assertIn("line 2: xcol(27) gives 'AA', and the guide says 'AB'", problems)
        self.assertIn("not in the guide: xround", problems)
        self.assertIn("not in the guide: .costs", problems)


if __name__ == "__main__":
    unittest.main()
