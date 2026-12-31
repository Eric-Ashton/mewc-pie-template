"""A made-up case with many kinds of layout, to test that Setup finds tables by their shape
and not by what it knows of the practice cases.

    py tools/made_up_case.py make <folder> [seed] [kind]   writes "made up <seed>.xlsx"
    py tools/made_up_case.py check <solution>.xlsm [seed] [kind]

Run Setup on the file in between. The seed moves the tables about and changes their sizes
and words. check compares the hidden _blocks sheet with what was put in the file.

kind is plain (the default), or one of:
    clash   the case has sheets with the names of the template's own: Prep, AG, Hints,
            ErrorLog and _nums. check then also looks for the template's sheets under
            their new names, and for the case's sheets as the case had them.
    split   the levels and the bonuses are on sheets of their own, as in the Brazilian
            cases. check then also looks at where the Python went and at the tab order.
"""
import random
import sys
import warnings
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

warnings.simplefilter("ignore")
BOLD = Font(bold=True)
COLOURS = ["70AD47", "FF0000", "4472C4", "FFC000", "7030A0", "00B0F0"]


class Sheet:
    def __init__(self, book, name, rnd):
        self.ws, self.rnd, self.name = book.create_sheet(name), rnd, name

    def put(self, r, c, rows, bold=False, fill=None):
        """Write rows of values from row r, column c; returns the range."""
        for i, row in enumerate(rows):
            for j, value in enumerate(row):
                cell = self.ws.cell(r + i, c + j, value)
                if bold and value is not None:
                    cell.font = BOLD
                if fill:
                    cell.fill = PatternFill("solid", fgColor=fill)
        return box(r, c, r + len(rows) - 1, c + len(rows[0]) - 1)

    def head(self, r, c, names):
        """A header that stands out, by bold or by fill."""
        look = self.rnd.choice(["bold", "fill", "both"])
        return self.put(r, c, [names], bold=look != "fill", fill=None if look == "bold" else "D9E1F2")


def box(r0, c0, r1, c1):
    return f"{get_column_letter(c0)}{r0}:{get_column_letter(c1)}{r1}"


def words(rnd, n, size=6):
    found = []
    while len(found) < n:
        w = "".join(rnd.choice("bcdfglmnprst" if k % 2 == 0 else "aeiou") for k in range(size)).capitalize()
        if w not in found:
            found.append(w)
    return found


def numbers(rnd, rows, cols, top=99):
    return [[rnd.randint(1, top) for _ in range(cols)] for _ in range(rows)]


CLASHES = ["Prep", "AG", "Hints", "ErrorLog", "_nums"]       # what the case calls its sheets
RENAMED = ["_Prep", "_AG", "_Hints", "_ErrorLog", "__nums"]     # what the template's are called then
MARK = "This sheet is the case's own"


def build(seed, kind="plain"):
    """The workbook, and what Setup should find: (sheet, range, types, words its code must have)."""
    rnd = random.Random(seed)
    book, want = openpyxl.Workbook(), []
    case = book.active
    case.title = "Case"
    n = rnd.randint(5, 9)
    r, c = rnd.randint(2, 5), rnd.randint(2, 4)

    s = Sheet(book, "Crew", rnd)
    s.put(r, c, [["The crew"]], bold=True)
    s.head(r + 2, c, ["Name", "Job", "Skill", "Wage"])
    s.put(r + 3, c, [[w, j, *v] for w, j, v in zip(words(rnd, n), words(rnd, n, 4), numbers(rnd, n, 2))])
    want.append(("Crew", box(r + 2, c, r + 2 + n, c + 3), {"Record table"}, "headers=True"))

    s = Sheet(book, "Units", rnd)
    s.put(r, c, [["Day", "Depth", "Flow", "Heat"], [None, "m", "m", "C"]], bold=True, fill="D9E1F2")
    s.put(r + 2, c, [[k + 1, *v] for k, v in enumerate(numbers(rnd, n, 3))])
    want.append(("Units", box(r, c, r + 1 + n, c + 3), {"Record table"}, ".iloc[1:]"))

    s = Sheet(book, "Groups", rnd)
    s.put(r, c, [["Town", "Summer", None, "Winter", None], [None, "Boat", "Bus", "Train", "Sled"]], bold=True)
    for k in (1, 3):
        s.ws.merge_cells(start_row=r, end_row=r, start_column=c + k, end_column=c + k + 1)
    s.put(r + 2, c, [[w, *v] for w, v in zip(words(rnd, n), numbers(rnd, n, 4))])
    want.append(("Groups", box(r, c, r + 1 + n, c + 4), {"Record table", "Cross-tab"}, '"Town", "Boat", "Bus", "Train", "Sled"'))

    s, names, m = Sheet(book, "Races", rnd), words(rnd, 24), rnd.randint(10, 12)
    for k in range(4):
        draw = rnd.sample(names, 2 * m)
        s.put(r + 6 * k, c, [[f"Round {k + 1}"]], fill="D9E1F2")
        s.put(r + 6 * k + 2, c, [draw[:m]], bold=True, fill="DDEBF7")
        s.put(r + 6 * k + 3, c, [[rnd.choice("WL") for _ in range(m)], draw[m:]])
    want.append(("Races", box(r + 2, c, r + 22, c + m - 1), {"Table collection"}, 'v.T.infer_objects() for k, v in'))

    s = Sheet(book, "Heroes", rnd)
    s.put(r, c, [["Hero", *words(rnd, n + 2)], ["Power", *numbers(rnd, 1, n + 2)[0]], ["Home", *words(rnd, n + 2, 4)]])
    want.append(("Heroes", box(r, c, r + 2, c + n + 2), {"Record table"}, ".set_index(0).T"))

    shops, length = [f"{w} shop" for w in words(rnd, 5)], [rnd.randint(4, 9) for _ in range(5)]
    for k, shop in enumerate(shops):
        s = Sheet(book, shop, rnd)
        s.put(r, 2, [["Opening stock", 100 + 7 * k]])
        rows = [[a, b, w] for (a, b), w in zip(numbers(rnd, length[k], 2), words(rnd, length[k]))]
        s.put(r + 4, 2, rows if k != 2 else [row[:2] + [None] for row in rows])
        if k != 2:
            s.put(r + 4 + length[k] - 2, 5, [["How to pay"], ["Cash only, and bring a bag for the goods"], ["No refunds after the end of the week"]]
                  if k == 1 else [[None], [None], [None]])
    want.append((shops[0], box(r + 4, 2, r + 3 + length[0], 4), {"Table collection"}, 5))
    want.append((shops[0], box(r, 3, r, 3), {"Value collection"}, "pd.Series({"))

    s = Sheet(book, "Costs", rnd)
    w = rnd.randint(5, 8)
    s.put(r, 5, [words(rnd, w, 2), words(rnd, w)])
    s.put(r + 3, 5, numbers(rnd, n, w))
    s.put(r + 3, 3, [[x] for x in words(rnd, n)])
    want.append(("Costs", box(r + 3, 5, r + 2 + n, 4 + w), {"Cross-tab"}, ".index = xl("))

    s = Sheet(book, "Apart", rnd)
    s.head(r, c, ["Item", "Size", "Price"])
    s.put(r + 2, c, [[w, *v] for w, v in zip(words(rnd, n), numbers(rnd, n, 2))])
    want.append(("Apart", box(r + 2, c, r + 1 + n, c + 2), {"Record table"}, ".set_axis(xl("))

    s, k = Sheet(book, "Board", rnd), rnd.randint(9, 20)
    s.put(1, 1, [rnd.sample(range(100, 999), k) for _ in range(k)])
    want.append(("Board", box(1, 1, k, k), {"Map"}, "XMap("))

    s = Sheet(book, "Roads", rnd)
    s.put(r, c, [[None, *range(10, 10 * w + 10, 10)]], bold=True)
    s.put(r + 1, c, [[x, *v] for x, v in zip(words(rnd, n), numbers(rnd, n, w))])
    want.append(("Roads", box(r, c, r + n, c + w), {"Cross-tab"}, ".set_index("))

    s, high, wide = Sheet(book, "Land", rnd), rnd.randint(10, 18), rnd.randint(10, 18)
    for i in range(high):
        for j in range(wide):
            s.put(2 + i, 2 + j, [[None]], fill=rnd.choice(COLOURS))
    for j in range(1, wide + 3):
        s.ws.column_dimensions[get_column_letter(j)].width = 3
    kinds = words(rnd, len(COLOURS), 5)
    for i, colour in enumerate(COLOURS):
        s.put(3 + i, wide + 5, [[None]], fill=colour)
        s.put(3 + i, wide + 6, [[kinds[i]]])
    want.append(("Land", box(2, 2, 1 + high, 1 + wide), {"Map"}, "_fill = XMap(xl(\"'Land fills'!"))      # colours are always in the fill twin

    case["B2"], case["B2"].font = f"Made up {seed}", BOLD
    for k in range(4, 10):
        case.cell(k, 2, "This line tells a story of some length, as the first lines of a case do.")
    t = Sheet.__new__(Sheet)
    t.ws, t.rnd, t.name = case, rnd, "Case"
    t.put(14, 3, [[w, *v] for w, v in zip(words(rnd, 5), numbers(rnd, 5, 2))])
    # With the levels on sheets of their own, the Case sheet is read from Level 1's sheet
    want.append(("Case", "C14:E18", {"Record table", "Lookup"}, 'xl("Case!$C$14:$E$18")' if kind == "split" else 'xl("$C$14:$E$18")'))
    if kind == "clash":
        for name in CLASHES:
            s = Sheet(book, name, rnd)
            s.put(1, 1, [[MARK]])
            s.head(3, 2, ["Clue", "Weight", "Worth"])
            s.put(4, 2, [[w, *v] for w, v in zip(words(rnd, n), numbers(rnd, n, 2))])
        # Five tables of one shape on five sheets are loaded as one collection
        want.append((CLASHES[0], box(3, 2, 3 + n, 4), {"Table collection"}, len(CLASHES)))
    if kind == "split":
        # The score table that names the sheets, as on the Challenge sheet of those cases
        t.put(24, 2, [["LEVEL", "SCORE", "TOTAL", "%"], ["B1-B2", 0, 20, 0], ["L1", 0, 40, 0], ["L2", 0, 40, 0], ["L3", 0, 40, 0]], bold=True)
        s = Sheet(book, "B1-B2", rnd)           # before the levels, as the author has it
        s.put(3, 2, [["Bonus", 0, True]])
        s.put(7, 2, [["Question #", "Reference", "Points", "Answer", None, "Bonus Question"]], bold=True, fill="D9E1F2")
        s.put(8, 2, [[f"Bonus {k}", "Grid", 10, None, None, "How many of the answers of all levels are even?"] for k in (1, 2)])
        for level in (1, 2, 3):
            s = Sheet(book, f"L{level}", rnd)
            s.put(2, 5, [["YOUR SCORE"]])
            s.put(3, 2, [[f"Level {level}", 0, True]], bold=True)
            s.put(5, 2, [["Add the two numbers of the question together and give the total."]])
            top = 7 + level
            s.put(top, 2, [["Question #", "Level", "Points", "Answer", None, "First", "Second"]], bold=True, fill="D9E1F2")
            s.put(top + 2, 2, [[f"Example{level}", level, 0, 5, None, 2, 3]])
            if level == 3:                      # two example rows
                s.put(top + 3, 2, [[f"Example{level}b", level, 0, 9, None, 4, 5]])
            s.put(top + 5, 2, [[20 * (level - 1) + g, level, 2, None, None, *numbers(rnd, 1, 2)[0]] for g in range(1, 21)])
        return book, want
    case["B24"], case["B24"].font = "Questions", BOLD
    top = 27
    for level in (1, 2):
        case.cell(top, 2, f"Level {level}").font = BOLD
        case.cell(top + 1, 2, "Add the two numbers of the game together and give the total.")
        t.put(top + 3, 2, [["Game #", "Level", "Points", "Answer", None, "First", "Second"]], bold=True, fill="D9E1F2")
        t.put(top + 5, 2, [[f"Example{level}", level, 0, 5, None, 2, 3]])
        t.put(top + 7, 2, [[20 * (level - 1) + g, level, 2, None, None, *numbers(rnd, 1, 2)[0]] for g in range(1, 21)])
        top += 32
    return book, want


def python_code(path):
    """{(sheet, cell): code} for every Python cell, with the ranges written back in."""
    import html
    import re
    import zipfile
    stored = zipfile.ZipFile(path).read("xl/python.xml").decode("utf-8")
    scripts = [html.unescape(re.sub(r"<[^>]+>", "", s)).replace("\r\n", "\n").replace("%%", "%")
               for s in re.findall(r"<pythonScript[^>]*>(.*?)</pythonScript>", stored, re.S)]
    found = {}
    for ws in openpyxl.load_workbook(path).worksheets:
        for row in ws.iter_rows():
            for cell in row:
                formula = getattr(cell.value, "text", None) or cell.value
                if isinstance(formula, str) and "_xlws.PY(" in formula:
                    index, refs = re.search(r"PY\((\d+),\d+,?(.*)\)$", formula, re.S).groups()
                    refs = re.findall(r"(?:'(?:[^']|'')*'|[^,'])+", refs)
                    found[ws.title, cell.coordinate] = re.sub(r"%P(\d+)%", lambda m: '"' + refs[int(m[1]) - 2] + '"', scripts[int(index)])
    return found


def check_clash(book, cells):
    """The template's sheets under their new names, the case's as they were."""
    wrong = []
    for own, case in zip(RENAMED, CLASHES):
        if own not in book.sheetnames:
            wrong.append(f"no sheet {own}")
        if case not in book.sheetnames or book[case]["A1"].value != MARK:
            wrong.append(f"the case's sheet {case} is gone or changed")
    kit = [k for k in cells if k[0] == "_Prep"]
    if len(kit) < 5:
        wrong.append(f"the kit is not on _Prep ({len(kit)} Python cells)")
    if book.sheetnames[0] != "_Prep":
        wrong.append(f"the first tab is {book.sheetnames[0]}, not _Prep")
    yellow = "".join(code for code in cells.values() if code.startswith("#Setup Data"))
    if 'xl("__nums!' not in yellow:
        wrong.append("the yellow cell does not offer __nums")
    for case in CLASHES:
        if f'xl("{case}!$B$3' not in yellow:
            wrong.append(f"the yellow cell does not read the case's sheet {case}")
    return wrong


def check_split(book, cells):
    """Level cells on the levels' sheets, bonus cells on the bonus sheet, which comes after the levels."""
    wrong = []
    for level in (1, 2, 3):
        code = [c for (sheet, _), c in cells.items() if sheet == f"L{level}" and c.startswith(f"#Level {level}\n")]
        if len(code) != 1:
            wrong.append(f"L{level} has {len(code)} level cells")
        elif f"ans{level} = [xround(l{level}(" not in code[0]:
            wrong.append(f"L{level}: the level cell is not as expected")
        elif any(f"#Example{level}{letter} (unrounded)\n" not in code[0] for letter in ("ab" if level == 3 else [""])):
            wrong.append(f"L{level}: no section for each example row, with the number of the level")
    if any(sheet == "Case" for sheet, _ in cells):
        wrong.append("there is Python on the Case sheet")
    if not any(sheet == "L1" and code.startswith("#Setup Data") for (sheet, _), code in cells.items()):
        wrong.append("the yellow cell is not on L1")
    bonus = sorted(code for (sheet, _), code in cells.items() if sheet == "B1-B2")
    if bonus != ['#Bonus 1\nprint("Bonus 1")', '#Bonus 2\nprint("Bonus 2")']:
        wrong.append(f"the bonus sheet holds {bonus}")
    names = book.sheetnames
    if names.index("B1-B2") != names.index("L3") + 1:
        wrong.append(f"the bonus sheet is not right after L3: {names}")
    if book["AG"].max_row != 60:
        wrong.append(f"AG has {book['AG'].max_row} games, not 60")
    return wrong


def check(path, seed, kind="plain"):
    book = openpyxl.load_workbook(path)
    _, want = build(seed, kind)
    cells = python_code(path)
    code = "\n".join(cells.values())
    rows = [r for r in book["_blocks"].iter_rows(min_row=2, values_only=True) if r[1] and r[2] != "Ignore"]
    wrong = 0
    for problem in (check_clash(book, cells) if kind == "clash" else check_split(book, cells) if kind == "split" else []):
        wrong += 1
        print(f"  {problem}")
    for sheet, where, kinds, needs in want:
        hit = [r for r in rows if r[0] == sheet and r[1] == where and r[2] in kinds]
        ok = bool(hit) and (needs in code if isinstance(needs, str) else f"{needs} blocks" in hit[0][6])
        if not ok:
            wrong += 1
            print(f"  {sheet}!{where} {'/'.join(sorted(kinds))} {needs!r}: found",
                  [(r[1], r[2], r[6][:60]) for r in rows if r[0] == sheet])
    print(f"seed {seed} {kind}: {'all right' if not wrong else f'{wrong} wrong'} ({len(want)} layouts)")
    return wrong


if __name__ == "__main__":
    if len(sys.argv) < 3 or sys.argv[1] not in ("make", "check"):
        sys.exit(__doc__)
    number = int(sys.argv[3]) if len(sys.argv) > 3 else 1
    layout = sys.argv[4] if len(sys.argv) > 4 else "plain"
    if layout not in ("plain", "clash", "split"):
        sys.exit(__doc__)
    if sys.argv[1] == "make":
        target = Path(sys.argv[2]) / (f"made up {number}.xlsx" if layout == "plain" else f"made up {number} {layout}.xlsx")
        build(number, layout)[0].save(target)
        print(target)
    else:
        sys.exit(check(sys.argv[2], number, layout) > 0)
