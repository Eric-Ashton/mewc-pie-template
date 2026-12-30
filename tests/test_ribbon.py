"""The MEWC PiE tab: its XML, and the macros, names and page it relies on."""
import re
import sys
import unittest
from pathlib import Path
from xml.dom import minidom

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO / "tools"))
import check_template  # noqa: E402

PLACES = ["S", "P", "AG", "H"] + [f"L{n}" for n in range(1, 8)] + [f"B{n}" for n in range(1, 6)]
TOOLS = ["debug", "setup", "diagram", "reset", "editor"]


class Ribbon(unittest.TestCase):
    def setUp(self):
        self.page = minidom.parse(str(REPO / "ribbon" / "customUI14.xml"))
        groups = self.page.getElementsByTagName("group")
        self.assertEqual([group.getAttribute("label") for group in groups], ["Jump To", "Tools"])
        self.buttons = groups[0].getElementsByTagName("button")
        self.tools = groups[1].getElementsByTagName("button")
        self.code = (REPO / "vba" / "jump_buttons.bas").read_text(encoding="ascii")

    def test_sixteen_small_buttons_in_three_rows(self):
        self.assertEqual([button.getAttribute("tag") for button in self.buttons], PLACES)
        self.assertEqual([button.getAttribute("label") for button in self.buttons], PLACES)
        rows = [len(box.getElementsByTagName("button")) for box in self.page.getElementsByTagName("box")]
        self.assertEqual(rows, [4, 7, 5])

    def test_ids_differ_and_no_small_button_is_large_or_has_a_picture(self):
        ids = [node.getAttribute("id") for node in self.page.getElementsByTagName("*") if node.hasAttribute("id")]
        self.assertEqual(len(ids), len(set(ids)))
        for button in self.buttons:
            for name in ("size", "image", "imageMso", "getImage"):
                self.assertFalse(button.hasAttribute(name), name)

    def test_five_large_buttons_with_a_picture_each(self):
        self.assertEqual([button.getAttribute("tag") for button in self.tools], TOOLS)
        self.assertEqual([button.getAttribute("label") for button in self.tools],
                         ["Debug", "Setup", "Python Kit Diagram", "Reset Python Runtime", "Python Editor"])
        for button in self.tools:
            self.assertEqual(button.getAttribute("size"), "large")
            self.assertTrue(button.getAttribute("imageMso"))
            self.assertEqual(button.parentNode.tagName, "group")     # a large button does not go in a box

    def test_every_button_calls_a_macro_the_workbook_has(self):
        self.assertEqual({button.getAttribute("onAction") for button in self.buttons}, {"jump_to"})
        self.assertEqual({button.getAttribute("onAction") for button in self.tools}, {"ribbon_button"})
        self.assertIn("Public Sub jump_to(control As IRibbonControl)", self.code)
        self.assertIn("Public Sub ribbon_button(control As IRibbonControl)", self.code)
        self.assertNotIn("Option Private Module", [line.split("'")[0].strip() for line in self.code.splitlines()])

    def test_every_large_button_has_its_case_in_the_macro(self):
        cases = re.findall(r'Case "(\w+)": ', self.code.split("Public Sub run_tool")[1].split("End Sub")[0])
        self.assertEqual(cases, TOOLS)
        for macro, module in (("DebugPython", "debug_python"), ("setup_workbook", "setup_workbook_subs")):
            self.assertIn(f"Public Sub {macro}()", (REPO / "vba" / f"{module}.bas").read_text(encoding="ascii"))

    def test_setup_names_the_cells_the_buttons_look_up(self):
        setup = (REPO / "vba" / "level_cells.bas").read_text(encoding="ascii")
        self.assertEqual(re.findall(r'Call name_jump\("(\w)"', setup), ["S", "L", "B", "B"])
        self.assertIn('places = Array("P", "AG", "H")', setup)
        self.assertIn('sheets = Array("Prep", "AG", "Hints")', setup)
        self.assertIn('ThisWorkbook.Names("jump_" & label)', self.code)

    def test_the_diagram_the_workbook_holds_has_no_link_to_the_web(self):
        page = (REPO / "docs" / "python-kit-diagram.html").read_text(encoding="utf-8")
        held = check_template.offline_page(page)
        self.assertEqual(len(page.split("\n")) - len(held.split("\n")), 3)      # two lines for the fonts, and the blank end
        self.assertNotRegex(held, r"https?:|//[\w-]+\.|@import|url\((?!#)")
        self.assertIn("font-family", held)                                      # the page names fonts of the computer too
        self.assertIn('LCase$(lines(k)) Like "*<link *" And LCase$(lines(k)) Like "*fonts.googleapis.com*"', self.code)
        self.assertEqual(check_template.diagram_problems(None), [f"{check_template.DIAGRAM} is missing, so the Python Kit Diagram button has no page"])
        stored = f'<kitDiagram xmlns="{check_template.DIAGRAM_SPACE}">' + held.replace("&", "&amp;").replace("<", "&lt;") + "</kitDiagram>"
        self.assertEqual(check_template.diagram_problems(stored), [])
        self.assertEqual(check_template.diagram_problems(stored.replace("XMap", "XMop", 1)), [f"{check_template.DIAGRAM} differs from docs/python-kit-diagram.html"])

    def test_the_build_puts_this_file_into_the_workbook(self):
        build = (REPO / "tools" / "build_template.ps1").read_text(encoding="utf-8")
        self.assertIn("ribbon\\customUI14.xml", build)
        self.assertIn("Diagram", build)
        self.assertIn("http://schemas.microsoft.com/office/2007/relationships/ui/extensibility", build)


if __name__ == "__main__":
    unittest.main()
