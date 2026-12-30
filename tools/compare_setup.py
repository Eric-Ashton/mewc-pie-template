"""Compare the level and bonus cells Setup writes with the hand-checked practice templates.

    py tools/compare_setup.py list    "<practice folder>" cases.txt
    powershell -NoProfile -ExecutionPolicy Bypass -File tools/run_setup.ps1 -List cases.txt -Out <runs>
    py tools/compare_setup.py compare "<practice folder>" <runs> [--names]

A level matches when its cell, example cells, games range and loop are the same. Argument
names are counted apart, because the practice templates chose them by hand. Tables loaded
inside a level cell are not compared; score_blocks.py checks those.
"""
import html
import re
import sys
import warnings
import zipfile
from collections import Counter
from pathlib import Path

import openpyxl

NOT_A_CASE = re.compile(r"hid\w* ?fee|hideen|web practice|practice before|^Wabble\.xlsx|^~", re.I)


def templates(practice):
    """(short name, template, case file) for every case folder."""
    for path in sorted(practice.glob("*/*template ready to solve*.xlsm")):
        if path.name == "axel - template ready to solve.xlsm" or path.name.startswith("~"):
            continue                # axel has two; the sample is the other one
        cases = [p for p in path.parent.glob("*.xlsx") if not NOT_A_CASE.search(p.name)]
        if len(cases) != 1:
            print(f"{path.parent.name}: expected one case file, found {[p.name for p in cases]}")
            continue
        yield path.name.split(" - ")[0], path, cases[0]


def python_cells(path):
    """{address: code} for the Python cells on the Case sheet."""
    stored = zipfile.ZipFile(path).read("xl/python.xml").decode("utf-8")
    scripts = [html.unescape(re.sub(r"<[^>]+>", "", s)).replace("\r\n", "\n").replace("%%", "%")
               for s in re.findall(r"<pythonScript[^>]*>(.*?)</pythonScript>", stored, re.S)]
    found = {}
    for row in openpyxl.load_workbook(path)["Case"].iter_rows():
        for cell in row:
            formula = getattr(cell.value, "text", None) or cell.value
            if isinstance(formula, str) and "_xlws.PY(" in formula:
                index, _, refs = re.search(r"PY\((\d+),(\d+),?(.*)\)$", formula, re.S).groups()
                refs = re.findall(r"(?:'(?:[^']|'')*'|[^,'])+", refs)
                found[cell.coordinate] = re.sub(
                    r"%P(\d+)%", lambda m: '"' + refs[int(m[1]) - 2].replace("$", "") + '"', scripts[int(index)])
    return found


def old_layout(code):
    """A level cell of v0.5 on (#Setup, #Solve, a section for each example row, games) in the
    order the practice templates have: example cells, function, print, games. Several example
    rows are one print of a list there, over the range of those rows."""
    found = re.match(r"(?s)(#Level \d+\n)(?:#Setup\n)?(.*?)(?:#Solve\n)?(@xrun\ndef l\d\(.*?\):\n    return ?\n)\n"
                     r"(#(?:Example|Game).*?)\n#Other Games\n(.*)$", code)
    if not found:
        return code
    head, inline, function, examples, games = found.groups()
    # Since v0.9 the example print starts with a flag and ends with the expected answer, read on a line of its own
    examples = re.sub(r'(?m)^expected = xl\("[^"]*"\)\n', "", examples)
    examples = examples.replace('print(f"\\U0001F3C1 ', 'print(f"').replace(' (expected {expected})")', '")')
    inline = inline.strip("\n") + "\n" if inline.strip() else ""
    sections = [[line for line in part.split("\n")[1:] if line] for part in examples.strip("\n").split("\n\n")]
    if len(sections) == 1:
        reads = "".join(line + "\n" for line in sections[0] if not line.startswith("print("))
        shown = "".join(re.sub(r'print\(f"\w+ Answer: \{(.*)\}"\)', r"print(\1)", line) + "\n"
                        for line in sections[0] if line.startswith("print("))
        return head + inline + reads + "\n" + function + shown + "\n" + games
    cells = re.findall(r"[A-Z]+\d+", " ".join(re.findall(r'xl\("([^"]*)"\)', examples)))
    loop = re.search(r"games\d = xl\(\"[^\"]*\"\)(.*)\nans\d = \[xround\((.*)\) (for .*) in games\d\]", games)
    if not cells or not loop:
        return code
    reads = "".join(line + "\n" for line in sections[0] if not line.startswith("print("))     # the first example row has names there
    shown = f'print([{loop[2]} {loop[3]} in xl("{cells[0]}:{cells[-1]}"){loop[1]}])\n'
    return head + inline + reads + "\n" + function + shown + "\n" + games


def level_parts(code):
    """What must match (example cells, everything after the function) and the argument names."""
    code = old_layout(code)
    inputs = re.findall(r'^\w+ = xl\(("[A-Z]+\d+(?::[A-Z]+\d+)?")\)(?:\.values\[0\])?$', code.split("@xrun")[0], re.M)
    names = re.search(r"def l\d\((.*)\)", code)[1]
    rest = re.sub(r"(?s).*?def l\d\(.*?\):\n    return ?\n", "", code)
    rest = re.sub(r"print\((l\d)\(.*?\)\)", r"print(\1())", rest)
    # an older form has no games variable
    rest = re.sub(r"\n\[(.*) in (xl\(.*)\]$", r"\n\2 [\1]", rest)
    rest = re.sub(r"\ngames\d = (.*)\n(?:ans|picks)\d = \[(.*) in games\d\]\n(?:ans|picks)\d$", r"\n\1 [\2]", rest)
    return (inputs, rest), names


def compare(practice, runs, show_names):
    total = Counter()
    for short, template, _ in templates(practice):
        made = runs / short / f"{short} - vba.xlsm"
        if not made.exists():
            print(f"{short}: no output")
            total["no output"] += 1
            continue
        want, got = python_cells(template), python_cells(made)
        for address, code in want.items():
            if code.startswith("#Level"):
                total["levels"] += 1
                if address not in got:
                    print(f"{short} {address}: no level cell there")
                    continue
                (a, a_names), (b, b_names) = level_parts(code), level_parts(got[address])
                if a == b:
                    total["levels that match"] += 1
                else:
                    print(f"{short} {address}\n   want {a}\n   got  {b}")
                total["same argument names"] += a_names == b_names
                if show_names and a_names != b_names:
                    print(f"{short} {address}: {a_names} | {b_names}")
            elif code.startswith("#Bonus"):
                total["sample bonuses"] += 1
                # Since v0.6 a bonus cell also prints its name, which the practice templates lack
                mine = re.sub(r'\nprint\(".*"\)\s*$', "", got.get(address, "").strip())
                total["sample bonuses that match"] += mine == code.strip()
            else:
                total["setup cells"] += 1
                total["setup cells in place"] += address in got
    print(dict(total))


if __name__ == "__main__":
    warnings.filterwarnings("ignore")
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) < 4 or sys.argv[1] not in ("list", "compare"):
        sys.exit(__doc__)
    if sys.argv[1] == "list":
        lines = [f"{case}|{short}" for short, _, case in templates(Path(sys.argv[2]))]
        Path(sys.argv[3]).write_text("\n".join(lines), encoding="utf-8")
        print(f"{len(lines)} cases")
    else:
        compare(Path(sys.argv[2]), Path(sys.argv[3]), "--names" in sys.argv)
