"""The MEWC PiE tab: its XML, and the macro and names it relies on."""
import re
import unittest
from pathlib import Path
from xml.dom import minidom

REPO = Path(__file__).resolve().parent.parent
PLACES = ["S"] + [f"L{n}" for n in range(1, 8)] + [f"B{n}" for n in range(1, 6)]


class Ribbon(unittest.TestCase):
    def setUp(self):
        self.page = minidom.parse(str(REPO / "ribbon" / "customUI14.xml"))
        self.buttons = self.page.getElementsByTagName("button")

    def test_thirteen_buttons_in_three_rows(self):
        self.assertEqual([button.getAttribute("tag") for button in self.buttons], PLACES)
        self.assertEqual([button.getAttribute("label") for button in self.buttons], PLACES)
        rows = [len(box.getElementsByTagName("button")) for box in self.page.getElementsByTagName("box")]
        self.assertEqual(rows, [1, 7, 5])

    def test_ids_differ_and_no_button_is_large_or_has_a_picture(self):
        ids = [node.getAttribute("id") for node in self.page.getElementsByTagName("*") if node.hasAttribute("id")]
        self.assertEqual(len(ids), len(set(ids)))
        for button in self.buttons:
            for name in ("size", "image", "imageMso", "getImage"):
                self.assertFalse(button.hasAttribute(name), name)

    def test_every_button_calls_the_macro_the_workbook_has(self):
        self.assertEqual({button.getAttribute("onAction") for button in self.buttons}, {"jump_to"})
        code = (REPO / "vba" / "jump_buttons.bas").read_text(encoding="ascii")
        self.assertIn("Public Sub jump_to(control As IRibbonControl)", code)
        self.assertNotIn("Option Private Module", [line.split("'")[0].strip() for line in code.splitlines()])

    def test_setup_names_the_cells_the_buttons_look_up(self):
        setup = (REPO / "vba" / "level_cells.bas").read_text(encoding="ascii")
        self.assertEqual(re.findall(r'Call name_jump\("(\w)"', setup), ["S", "L", "B", "B"])
        self.assertIn('ThisWorkbook.Names("jump_" & label)', (REPO / "vba" / "jump_buttons.bas").read_text(encoding="ascii"))

    def test_the_build_puts_this_file_into_the_workbook(self):
        build = (REPO / "tools" / "build_template.ps1").read_text(encoding="utf-8")
        self.assertIn("ribbon\\customUI14.xml", build)
        self.assertIn("http://schemas.microsoft.com/office/2007/relationships/ui/extensibility", build)


if __name__ == "__main__":
    unittest.main()
