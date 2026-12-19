"""tools/no_ai_check.py finds what it should, and nothing in this repo."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tools"))
import no_ai_check as check  # noqa: E402


class NoAiCheck(unittest.TestCase):
    def test_vba_that_must_not_pass(self):
        for line in ('Set x = CreateObject("MSXML2.XMLHTTP")', "Set x = CreateObject(kind)", 'Private Declare PtrSafe Function a Lib "k" ()',
                     'Shell "cmd"', "ws.QueryTables.Add", 'r.Formula2 = "=COPILOT(""x"")"', "Dim x As New WinHttpRequest",
                     'r.Formula2 = "=TRANSLATE(A1,""th"",""en"")"', 'r.Formula2 = "=LOWER(TRANSLATE(BAHTTEXT(A1#),""th"",""en""))"'):
            self.assertTrue(list(check.vba_problems("t", line)), line)

    def test_translate_only_for_the_number_words(self):
        line = 'sheet.Range("B1").Formula2 = "=TEXTBEFORE(LOWER(TRANSLATE(BAHTTEXT(A1#),""th"",""en"")),"" baht"")"'
        self.assertFalse(list(check.vba_problems("number_words.bas", line)))
        self.assertTrue(list(check.vba_problems("level_cells.bas", line)))
        self.assertTrue(list(check.vba_problems("number_words.bas", 'r.Formula2 = "=TRANSLATE(A1,""en"",""fr"")"')))
        self.assertTrue(list(check.vba_problems("number_words.bas", 'r.Formula2 = "=COPILOT(""x"")"')))

    def test_vba_that_may_pass(self):
        for line in ('Set x = CreateObject("Scripting.Dictionary")', "x = 1 ' Shell this", "Dim c As New Collection", "x = shell_count + 1"):
            self.assertFalse(list(check.vba_problems("t", line)), line)

    def test_kit(self):
        self.assertTrue(list(check.kit_problems("t", "def f():\n    from urllib import request")))
        self.assertTrue(list(check.kit_problems("t", "__import__('socket')")))
        self.assertFalse(list(check.kit_problems("t", "import re, math\nimport pandas as pd")))

    def test_this_repo(self):
        self.assertEqual(check.main(), False)


if __name__ == "__main__":
    unittest.main()
