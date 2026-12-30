"""Check a built template before it is shared: it holds only the Prep sheet, the hidden number sheet, the
VBA, the kit, the ribbon tab and the kit diagram of this repo, and nothing private or left over from the workbook
it was built from.

    py -m pip install oletools
    py tools/check_template.py "template/MEWC PiE Template.xlsm"

It only reads the file, and does not need Excel.
"""
import getpass
import html
import platform
import re
import subprocess
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree

REPO = Path(__file__).resolve().parent.parent
AUTHOR = "Eric Ashton"
RIBBON = "customUI/customUI14.xml"
RIBBON_LINK = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
DIAGRAM = "customXml/item1.xml"
DIAGRAM_SPACE = "urn:mewc-pie-template:kit-diagram"
PARTS = re.compile(r"\[Content_Types\]\.xml|_rels/.*|customUI/customUI14\.xml|customXml/(item1\.xml|itemProps1\.xml|_rels/item1\.xml\.rels)|"
                   r"docProps/(app|core)\.xml|xl/(_rels/.*|calcChain\.xml|ctrlProps/.*|"
                   r"drawings/.*|metadata\.xml|python\.xml|richData/.*|sharedStrings\.xml|styles\.xml|theme/.*|"
                   r"vbaProject\.bin|workbook\.xml|worksheets/sheet[12]\.xml|worksheets/_rels/.*)")


def plain(text):
    return "\n".join(line.rstrip() for line in text.replace("\r\n", "\n").split("\n")).strip()


def offline_page(page):
    """The kit diagram as the workbook holds it: without the lines that fetch fonts from the web (store_kit_diagram)."""
    return "\n".join(line for line in page.replace("\r\n", "\n").split("\n")
                     if not ("<link " in line.lower() and "fonts.googleapis.com" in line.lower())).rstrip("\n")


def diagram_problems(stored):
    """The page behind the Python Kit Diagram button against docs/python-kit-diagram.html."""
    if stored is None:
        return [f"{DIAGRAM} is missing, so the Python Kit Diagram button has no page"]
    root = ElementTree.fromstring(stored)
    if root.tag != "{" + DIAGRAM_SPACE + "}kitDiagram":
        return [f"{DIAGRAM} is not the kit diagram: {root.tag}"]
    page = root.text or ""
    found = []
    if page.strip() != offline_page((REPO / "docs" / "python-kit-diagram.html").read_text(encoding="utf-8")).strip():
        found.append(f"{DIAGRAM} differs from docs/python-kit-diagram.html")
    if re.search(r"https?:|//[\w-]+\.", page):
        found.append(f"{DIAGRAM} has a link to the web")
    return found


def private_words():
    """What must not be in the file: this computer's and this person's names for things."""
    words = {"Users\\", "Users/", "OneDrive\\", "MSIP_Label", getpass.getuser(), platform.node()}
    mail = subprocess.run(["git", "config", "--get-all", "user.email"], capture_output=True, text=True, cwd=REPO).stdout
    return {word for word in words | set(mail.split()) if len(word) > 3}


def nums_problems(path):
    """The number sheet against the words made here in Python."""
    import openpyxl
    import nums_reference
    have = [tuple(row) for row in openpyxl.load_workbook(path, read_only=True)["_nums"].iter_rows(values_only=True)]
    want = nums_reference.rows()
    if len(have) != len(want) or any(len(row) != 5 for row in have):
        return [f"_nums has {len(have)} rows, not {len(want)} rows of 5"]
    wrong = [f"_nums row {k + 1}: {have[k]}, not {want[k]}" for k in range(len(want)) if have[k] != want[k]]
    return wrong[:5] + ([f"and {len(wrong) - 5} more rows of _nums"] if len(wrong) > 5 else [])


def problems(path):
    from oletools.olevba import VBA_Parser
    found, book = [], zipfile.ZipFile(path)
    parts = {name: book.read(name) for name in book.namelist()}
    found += [f"unexpected part: {name}" for name in parts if not PARTS.fullmatch(name)]
    text = {name: data.decode("utf-8") for name, data in parts.items() if not name.endswith(".bin")}

    core = text["docProps/core.xml"]
    for tag in ("dc:creator", "cp:lastModifiedBy"):
        name = re.search(f"<{tag}>(.*?)</{tag}>", core)
        if name and name[1] not in ("", AUTHOR):
            found.append(f"{tag} is {name[1]}")

    sheets = re.findall(r'<sheet [^>]*?name="([^"]*)"', text["xl/workbook.xml"])
    if sheets != ["Prep", "_nums"]:
        found.append(f"sheets: {sheets}")
    elif not re.search(r'<sheet [^>]*?name="_nums"[^>]*?state="hidden"', text["xl/workbook.xml"]):
        found.append("the sheet _nums is not hidden")
    else:
        found += nums_problems(path)
    if 'filterPrivacy="1"' in text["xl/workbook.xml"]:
        found.append("Excel will warn about privacy at every save")
    if "externalReference" in text["xl/workbook.xml"]:
        found.append("links to another workbook")
    for cell in re.findall(r'<c r="(C[123])"[^>]*(?<!/)>(.*?)</c>', text["xl/worksheets/sheet1.xml"]):
        found.append(f"Prep!{cell[0]} is filled in")

    kit = [html.unescape(code) for code in
           re.findall(r"<pythonScript[^>]*>\s*<code[^>]*>(.*?)</code>", text["xl/python.xml"], re.S)]
    files = sorted((REPO / "kit").glob("*.py"))
    if [plain(code.replace("%%", "%")) for code in kit] != [plain(f.read_text(encoding="utf-8").replace("%%", "%")) for f in files]:
        found.append(f"the kit differs from kit/*.py ({len(kit)} cells, {len(files)} files)")

    if plain(text.get(RIBBON, "")) != plain((REPO / "ribbon" / "customUI14.xml").read_text(encoding="utf-8")):
        found.append(f"{RIBBON} is missing or differs from ribbon/customUI14.xml")
    links = re.findall(r"<Relationship [^>]*>", text["_rels/.rels"])
    if not any(RIBBON_LINK in link and f'Target="{RIBBON}"' in link for link in links):
        found.append(f"_rels/.rels does not point to {RIBBON}, so Excel will not show the tab")
    if len(links) != 4:
        found.append(f"_rels/.rels has {len(links)} relationships, not the workbook, its two properties and the ribbon")

    found += diagram_problems(text.get(DIAGRAM))

    modules = {}
    for _, _, name, code in VBA_Parser(str(path), data=Path(path).read_bytes()).extract_macros():
        modules[Path(name).stem] = plain(code)
    wanted = {f.stem: plain(f.read_text(encoding="utf-8")) for f in (REPO / "vba").glob("*.bas")}
    for name in sorted(wanted.keys() | modules.keys()):
        if name not in modules:
            found.append(f"module missing: {name}")
        elif name not in wanted:
            code = [line for line in modules[name].split("\n") if line and not line.startswith("Attribute ")]
            if code:
                found.append(f"module with code that is not in the repo: {name}")
        elif modules[name].lower() != wanted[name].lower():
            found.append(f"module differs from the repo: {name}")

    everything = list(text.items()) + list(modules.items()) + [
        ("vbaProject.bin", parts["xl/vbaProject.bin"].decode(code, "ignore")) for code in ("latin-1", "utf-16-le")]
    for name, content in everything:
        found += [f"{word!r} in {name}" for word in sorted(private_words()) if word.lower() in content.lower()]
        found += [f"address {mail} in {name}" for mail in set(re.findall(r"[\w.+-]+@[\w-]+\.(?:com|org|net)\b", content))
                  if not name.endswith(".bin")]
    return found


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else REPO / "template" / "MEWC PiE Template.xlsm"
    listed = problems(target)
    print("\n".join(listed) or f"{target.name}: ok, {len(list((REPO / 'vba').glob('*.bas')))} modules, "
          f"{len(list((REPO / 'kit').glob('*.py')))} kit cells, the ribbon tab and the kit diagram as in the repo, 10,000 numbers right, nothing private found")
    sys.exit(bool(listed))
