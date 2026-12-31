"""Build docs/python-kit-diagram.html, the class diagram of the kit, and check it against the kit.

    py tools/kit_diagram.py            build the page
    py tools/kit_diagram.py --check    say what is wrong with the page in docs/, and change nothing

The page shows a box for each class with its data and a block for each method, and a box for each
function, with the data types of the arguments and of the result. The words and the types are written
by hand below. Everything that can be taken from the kit is checked against it:

- each signature shown is the one the kit has, and there is one row for each argument;
- every function, every method and every other kit name is on the page;
- each example is run, and the page shows the result the kit gives.

So after a change to the kit, --check names what to bring up to date here, and building again fills in the results.
"""
import html
import inspect
import json
import re
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
PAGE = REPO / "docs" / "python-kit-diagram.html"
sys.path.insert(0, str(REPO / "tests"))
sys.path.insert(0, str(REPO / "tools"))
from guide_check import kit_names  # noqa: E402
from kit_loader import load_kit  # noqa: E402

OWNERS = ("XAd", "XRng", "XMap", "XCosts")
PROBLEMS = []
space = load_kit()
exec("""
maze = XMap([list("#####"), list("#S..#"), list("#.#E#"), list("#####")], "B2")
reach = maze.costs("C3", block="#")
""", space)


def esc(text):
    return html.escape(str(text), quote=False)


def rich(text):
    """Plain text with `code` marks."""
    return re.sub(r"`([^`]+)`", lambda found: f"<code>{found[1]}</code>", esc(text))


def example(code):
    """One example line with the result the kit gives. A code that starts with ! is shown as it is and not run."""
    if code.startswith("!"):
        return f'<p class="ex"><code>{esc(code[1:])}</code></p>'
    try:
        result = repr(eval(code, space))
    except Exception as error:      # noqa: BLE001
        result = f"{type(error).__name__}: {error}"
        PROBLEMS.append(f"{code} fails: {result}")
    return f'<p class="ex"><code>{esc(code)}</code><span class="gives">gives</span><code class="res">{esc(result)}</code></p>'


def examples(codes):
    return "".join(example(code) for code in ([codes] if isinstance(codes, str) else codes or []))


def agree(shown, name, work, args):
    """Note it when the signature shown, or the rows for its arguments, are not what the kit has."""
    parts, names = [], []
    for param in inspect.signature(work).parameters.values():
        if param.name == "self":
            continue
        text = {param.VAR_POSITIONAL: "*", param.VAR_KEYWORD: "**"}.get(param.kind, "") + param.name
        if param.default is not param.empty:
            text += "=" + (json.dumps(param.default) if isinstance(param.default, str) else repr(param.default))
        parts.append(text)
        names.append(param.name)
    real = f"{name}({', '.join(parts)})"
    if shown[0] != "@" and shown != real:
        PROBLEMS.append(f"the diagram shows {shown}, and the kit has {real}")
    rows = [one.strip() for arg, _, _ in args for one in arg.split(",")]
    if rows != names:
        PROBLEMS.append(f"{name}: the diagram has rows for {rows}, and the kit's arguments are {names}")


def arg_rows(args):
    return "".join(f'<div class="arg"><code class="name">{esc(arg)}</code><code class="t">{esc(kinds)}</code><span class="note">{rich(note)}</span></div>'
                   for arg, kinds, note in args)


def gives(kinds):
    return f'<span class="ret"><span class="arrow">&rarr;</span> <code class="t">{esc(kinds)}</code></span>' if kinds else ""


def row(sig, ret, note, ex=None):
    """One line of a class box: a piece of data, an operator, or a way to make one."""
    return f'<div class="row"><code class="sig">{esc(sig)}</code>{gives(ret) or '<span class="ret"></span>'}<span class="note">{rich(note)}</span>{examples(ex)}</div>'


def block(owner, sig, ret, what, args, ex=None):
    """One method as a block of its own inside its class box: signature, result type, a row for each argument, an example."""
    name = re.search(r"\w+", sig.split("(")[0])[0]
    made = name == owner                                    # the line that makes one: XMap(data, origin=None)
    agree(sig, name if made else "." + name, getattr(space[owner], "__init__" if made else name), args)
    rows = arg_rows(args)
    return (f'<div class="meth" id="{owner}-{name}"><div class="head"><code class="sig">{esc(sig)}</code>{gives(ret)}</div>'
            f'<p class="what">{rich(what)}</p>' + (f'<div class="args">{rows}</div>' if rows else "") + f"{examples(ex)}</div>")


def class_card(name, base, what, parts, wide=False):
    body, index = "", []
    for title, rows in parts:
        items = ""
        for one in rows:
            if len(one) == 5:
                items += block(name, *one)
                if one[0][0] == ".":
                    short = one[0].split("(")[0]
                    index.append(f'<a href="#{name}-{short[1:]}">{esc(short)}</a>')
            else:
                items += row(*one)
        body += f'<section><h4>{esc(title)}</h4>{items}</section>'
    mini = f'<nav class="mini" aria-label="Methods of {name}">{"".join(index)}</nav>' if index else ""
    return (f'<article class="card cls{" wide" if wide else ""}" id="{name}"><header><span class="kind">class</span>'
            f'<h3>{name}</h3><span class="base">{rich(base)}</span><p>{rich(what)}</p>{mini}</header>{body}</article>')


def fn_card(sig, ret, what, args, ex=None, kind="fn"):
    """One function as a box, or with kind="const" a box of ready-made values."""
    name = re.match(r"@?\w+", sig)[0].lstrip("@")
    if kind == "fn":
        agree(sig, name, space[name], args)
    label = {"fn": "function", "const": "ready-made values"}[kind]
    return (f'<article class="card {kind}" id="{name}"><header><span class="kind">{label}</span>'
            f'<div class="head"><code class="sig">{esc(sig)}</code>{gives(ret)}</div><p>{rich(what)}</p></header>'
            f'<div class="args">{arg_rows(args)}</div>{examples(ex)}</article>')


WORDS = [
    ("ad, spot, start, goal", 'XAd | "B3" | (row, col)', "A cell. Text is the usual choice, and you never have to wrap it in `XAd`."),
    ("way", '"→" | "R" | "NE" | (rows, cols)', "One direction: an arrow, a code such as `U`, `DL`, `NE` or `west`, or a step."),
    ("moves, route", '"↑↑→" | "U2 R3" | ["NE3", "S"]', "Many steps in a row, in any of these spellings."),
    ("block, only, stop", 'function | "#~" | list | set', "Which values count: a test `value → bool`, a text of single characters, or a list or set of values."),
    ("diag", "0 | 1", "`0` moves in 4 directions, `1` in 8. `.costs` and `xdist` also take `-1`."),
    ("state", "anything a dict can use as a key", "An address, a tuple such as `(cell, keys_held)`, a text or a number."),
]

AD = 'XAd | "B3" | (row, col)'
WAY = '"→" | "R" | "NE" | (rows, cols)'
MOVES = '"↑↑→" | "U2 R3" | list[str]'
RULE = 'function | "#~" | list | set | None'

CLASSES = [
    class_card("XAd", "is a `tuple` `(row, col)`", "One cell address. It is the tuple `(7, 3)` and the text `C7` at once.", [
        ("Make one", [
            ('XAd("AA54")', "XAd", "From text. `$` signs and a sheet name are dropped.", 'XAd("Sheet1!$AA$54")'),
            ("XAd(54, 27)", "XAd", "From row and column, or from one `(row, col)` tuple.", "XAd(54, 27)"),
        ]),
        ("Data", [
            (".row", "int", "Row number.", 'XAd("C7").row'),
            (".col", "int", "Column number: A is 1.", 'XAd("C7").col'),
            ("ad[0], ad[1]", "int", "The same two numbers, as in any tuple.", 'tuple(XAd("C7"))'),
            ("str(ad)", "str", "The address as text. `xround` does this to an answer for you.", 'str(XAd(7, 3))'),
        ]),
        ("Operators", [
            ("ad + way", "XAd", "One step in a direction.", 'XAd("C7") + "→"'),
            ("ad - other", "(rows, cols)", "How far apart, as a plain tuple.", 'XAd("F9") - XAd("C7")'),
            ('ad == "C7"', "bool", "Equal to its text and to its tuple.", 'XAd("C7") == "C7"'),
        ]),
        ("Methods", [
            (".go(way, steps=1)", "XAd", "The cell that many steps away.", [
                ("way", WAY, "The direction."),
                ("steps", "int", "How many steps. A negative number goes the other way."),
            ], 'XAd("C7").go("NE", 2)'),
            (".near(size=1, diag=1)", "list[XAd]", "The cells around it, itself left out. Never above row 1 or left of column A.", [
                ("size", "int", "How many steps out."),
                ("diag", "1 | 0", "`1` gives a square around it, `0` a diamond."),
            ], 'XAd("B2").near(1, 0)'),
            (".walk(moves)", "list[XAd]", "Every cell visited, itself first. There is no map, so nothing blocks it.", [
                ("moves", MOVES, "The steps to take, in any of these spellings."),
            ], 'XAd("C7").walk("R2 D")'),
        ]),
    ]),
    class_card("XRng", "is a `tuple` `(top, left, bottom, right)`", "One range. It is four numbers and the text `B4:C5` at once.", [
        ("Make one", [
            ('XRng("B4:C5")', "XRng", "From text.", 'XRng("B4:C5")'),
            ('XRng("C5", "B4")', "XRng", "From two corners, in any order.", 'XRng("C5", "B4")'),
            ('XRng(ad)', "XRng", "From one address, as text, tuple or XAd: a range of one cell.", 'XRng(XAd("C3"))'),
            ("XRng(4, 2, 5, 3)", "XRng", "From top, left, bottom, right.", "XRng(4, 2, 5, 3)"),
        ]),
        ("Data", [
            (".shape", "(rows, cols)", "Its size.", 'XRng("B4:C5").shape'),
            ("rng[0] … rng[3]", "int", "Top, left, bottom, right.", 'tuple(XRng("B4:C5"))'),
            ("str(rng)", "str", "The range as text.", "str(XRng(4, 2, 5, 3))"),
        ]),
        ("Operators", [
            ("ad in rng", "bool", "Is the cell inside?", '"C4" in XRng("B4:C5")'),
        ]),
        ("Methods", [
            (".go(way, steps=1)", "XRng", "The same block, moved.", [
                ("way", WAY, "The direction."),
                ("steps", "int", "How many cells."),
            ], 'XRng("B4:C5").go("↓", 2)'),
            (".grow(down=0, right=0, up=0, left=0)", "XRng", "A bigger block.", [
                ("down, right, up, left", "int", "Rows or columns added on that side. A negative number takes them away."),
            ], 'XRng("B4:C5").grow(down=1, right=2)'),
            (".cells()", "list[XAd]", "Every cell in it, row by row. No arguments.", [], 'XRng("B4:C5").cells()'),
        ]),
    ]),
    class_card("XMap", "holds a numpy array and the address of its top-left cell",
               "A block of cells that knows where it sits on the sheet, so `maze[\"C3\"]` is the value Excel shows in C3.", [
        ("Make one", [
            ("XMap(data, origin=None)", "XMap", "Setup writes this line for each map it finds.", [
                ("data", "DataFrame | array | list of rows", "The values, usually straight from `xl()`."),
                ("origin", AD + " | None", "The top-left cell. Left out, it is A1."),
            ], '!maze = XMap(xl("$B$2:$F$5"), "B2")'),
            ('xgrid("1,2;3,4")', "XMap", "From one text. See `xgrid` below.", None),
        ]),
        ("Data", [
            (".a", "numpy array of objects", "The values. A blank is `None`. Row 0 and column 0 are the top-left cell.", "maze.a[1, 1]"),
            (".top, .left", "int, int", "Row and column of the top-left cell.", "maze.top, maze.left"),
            (".rng", "XRng", "The range it covers.", "maze.rng"),
            (".df", "DataFrame", "The same values with Excel's row numbers and column letters as labels.", "list(maze.df.columns)"),
            (".shape, .T, .size …", "as numpy gives", "Any other numpy name is passed on to `.a`.", "maze.shape"),
        ]),
        ("Read and write", [
            ("m[ad]", "value | None", "The value in a cell. Off the map gives `None`, with no error.", ['maze["C3"]', 'maze["A1"]']),
            ('m["C3:D4"]', "XMap", "A part of the map, which keeps its addresses.", 'maze["C3:D4"].rng'),
            ("m[ad] = value", "", "Write one cell. Off the map is an `IndexError`.", None),
            ('m["C3:D4"] = values', "", "Write a block: one value for all, an array, or an `XMap`.", None),
            ("ad in m", "bool", "Is the cell on the map?", '"G9" in maze'),
        ]),
        ("Methods: the cells", [
            (".cells()", "list[(XAd, value)]", "Every cell that is not blank, row by row. No arguments.", [], "maze.cells()[:2]"),
            (".counts()", "list[(value, count)]", "Each different value with the number of cells that hold it, most common first. Blanks are left out. No arguments.", [], "maze.counts()[:2]"),
            (".find(what)", "list[XAd]", "The cells that hold a value.", [
                ("what", "value | function", "A value to equal, or a test `value → bool`."),
            ], 'maze.find("E")'),
            (".table(blanks=False, **layers)", "DataFrame", "One row per cell, with the columns `ad` (the address as text), `row`, `col` and `value`.", [
                ("blanks", "bool", "`True` keeps the blank cells too."),
                ("layers", "name=XMap | array", "Other maps of the same block. Each becomes one more column with the name you give it."),
            ], "list(maze.table(wall=maze).columns)"),
            (".num(fill=0)", "numpy array of float", "The values as numbers, for sums and other maths.", [
                ("fill", "number", "What stands wherever the cell holds no number."),
            ], "maze.num(fill=9).tolist()[0]"),
            (".copy()", "XMap", "Its own copy, safe to write into. No arguments.", [], None),
        ]),
        ("Methods: moving on the map", [
            (".near(spot, size=1, diag=1)", "list[XAd]", "The neighbours that are on the map.", [
                ("spot", AD, "The cell in the middle."),
                ("size", "int", "How many steps out."),
                ("diag", "1 | 0", "`1` gives a square around it, `0` a diamond."),
            ], 'maze.near("B2")'),
            (".go(spot, way, steps=1, wrap=False)", "XAd | None", "The cell that far away, or `None` when that is off the map.", [
                ("spot", AD, "Where to start."),
                ("way", WAY, "The direction."),
                ("steps", "int", "How many steps."),
                ("wrap", "bool", "`True` comes back in on the other side."),
            ], 'maze.go("E4", "→", 2)'),
            (".ray(spot, way, stop=None, last=False)", "list[XAd]", "The cells in a straight line, from the next cell out to the edge.", [
                ("spot", AD, "Where to start. It is not in the list."),
                ("way", WAY, "The direction."),
                ("stop", RULE, "The line ends before the first value that meets this."),
                ("last", "bool", "`True` keeps the cell that stopped it."),
            ], 'maze.ray("C3", "→", stop="#")'),
            (".walk(spot, moves, block=None, only=None, wrap=False, stop=False)", "list[XAd]", "The cells visited following a route, `spot` first.", [
                ("spot", AD, "Where to start."),
                ("moves", MOVES, "The steps to take."),
                ("block", RULE, "Values you can't enter."),
                ("only", RULE, "The only values you can enter."),
                ("wrap", "bool", "`True` comes back in on the other side."),
                ("stop", "bool", "A move that can't be made is skipped. `True` ends the walk there."),
            ], 'maze.walk("C3", "R2 D L", block="#")'),
        ]),
        ("Methods: routes and regions", [
            (".costs(start, goal=None, block=None, only=None, cost=None, diag=0, avoid=(), ways=None)", "XCosts",
             "Least cost from `start` to every cell it can reach.", [
                ("start", AD + " | list | set", "One cell, or several to start from at once."),
                ("goal", AD + " | None", "A cell you may enter whatever it holds. The search still covers every cell."),
                ("block", RULE, "Values you can't enter."),
                ("only", RULE, "The only values you can enter."),
                ("cost", 'None | "in" | function(a, b, way)', "`None`: 1 a step. `\"in\"`: the number in the cell entered. A function gives a number, or `None` for no entry."),
                ("diag", "0 | 1 | -1", "4 directions, 8 directions, or 8 with a diagonal step costing 1.414."),
                ("avoid", "list | set of cells", "Cells to keep out of."),
                ("ways", "str | list | None", "Your own move set: a text of arrows, a list of codes or steps, `XKNIGHT` or `XHEX`."),
            ], 'maze.costs("C3", block="#")["E4"]'),
            (".fill(spot, diag=0)", "list[XAd]", "Every cell joined to `spot` through cells with the same value.", [
                ("spot", AD, "Where to start."),
                ("diag", "0 | 1", "Joined along 4 directions, or 8."),
            ], 'maze.fill("D3")'),
            (".groups(what=None, diag=0, same=True)", "list[list[XAd]]", "The connected regions, biggest first.", [
                ("what", RULE, "Which values count. Left out: every cell that is not blank."),
                ("diag", "0 | 1", "Joined along 4 directions, or 8."),
                ("same", "bool", "`True` joins only equal values. `False` joins all that count."),
            ], 'maze.groups(".")'),
        ]),
        ("Methods: the whole map", [
            (".rot(turns=1)", "XMap", "The map turned. The top-left cell keeps its address.", [
                ("turns", "int", "Quarter turns clockwise. A negative number turns the other way."),
            ], "maze.rot().shape"),
            (".flip(mirror)", "XMap", "The map mirrored.", [
                ("mirror", '"|" | "-" | "\\" | "/"', "The line it is mirrored in. `↔` and `↕` also work."),
            ], 'maze.flip("|")["E3"]'),
            (".shift(way, steps=1, fill=None, wrap=False)", "XMap", "Every value slides the same way. What leaves the edge is lost.", [
                ("way", WAY, "The direction."),
                ("steps", "int", "How many cells."),
                ("fill", "any", "What goes into the cells left empty."),
                ("wrap", "bool", "`True` brings back in what leaves the edge."),
            ], 'maze.shift("↓")["C4"]'),
            (".box(key)", "(XRng, slice, slice)", "The part of a range that lies on the map. `m[\"C3:D4\"]` uses it.", [
                ("key", 'XRng | "C3:D4"', "The range."),
            ], 'maze.box("A1:C3")[0]'),
        ]),
    ], wide=True),
    class_card("XCosts", "is a `dict` `{state: cost}`", "The result of a route search: the least cost to every place reached. You never make one yourself.", [
        ("Where one comes from", [
            ("m.costs(start, …)", "XCosts", "A search on a map. The states are `XAd`s.", '!reach = maze.costs("C3", block="#")'),
            ("xpath(start, step)", "XCosts", "A search on anything. The states are whatever `step` gives.", None),
        ]),
        ("Data", [
            ("the dict itself", "{state: number}", "So `len(reach)`, `reach.items()` and `max(reach.values())` all work.", "len(reach)"),
            (".prev", "dict {state: state}", "The step before each state on its cheapest way.", 'reach.prev[XAd("E4")]'),
        ]),
        ("Read", [
            ("reach[state]", "number", "The cost. A place not reached is a `KeyError`. Address text works.", 'reach["E4"]'),
            ("state in reach", "bool", "Was it reached?", '"B2" in reach'),
        ]),
        ("Methods", [
            (".get(key, default=None)", "number | default", "The cost, with no error for a place not reached.", [
                ("key", 'state | "B3"', "The place."),
                ("default", "any", "What comes back when it was not reached."),
            ], 'reach.get("B2", -1)'),
            (".route(goal)", "list of states", "The cheapest way there, start first. A place not reached is a `KeyError`.", [
                ("goal", 'state | "B3"', "Where to end."),
            ], 'reach.route("E4")'),
            (".nearest(goals)", "state | None", "The cheapest to reach of several, or `None` when none was reached.", [
                ("goals", "list of states", "The places to choose from."),
            ], 'reach.nearest(["E4", "C4", "B2"])'),
            (".key(key)", "XAd | key", "How a key is read: address text becomes an `XAd`, anything else stays as it is.", [
                ("key", "any", "A state, or address text."),
            ], 'reach.key("E4")'),
        ]),
    ]),
    class_card("XStop", "is an `Exception`", "The error a debug copy raises when it has printed `XPRINTS` times. `@xrun` lets it through, so the cell stops.", [
        ("Data and methods", [
            ("none of its own", "", "You never raise or catch it. It only shows as the cell's error message.", None),
        ]),
    ]),
]

CELLS = [
    ("01_round", "Rounding the way Excel does", [
        fn_card('xround(x, n=0, mode="n")', "float | str | x", "Rounds a number as Excel's ROUND does: halves go away from zero.", [
            ("x", "int | float | XAd | XRng | any", "A number is rounded. An address or range becomes its text. Anything else comes back as it is."),
            ("n", "int", "Decimals. Negative rounds to tens, hundreds."),
            ("mode", '"n" | "f" | "c"', "Nearest, floor (down) or ceiling (up)."),
        ], ["xround(2.5)", 'xround(-7.25, 1, "f")', 'xround(XAd("B3"))']),
    ]),
    ("02_direction", "Directions and arrows", [
        fn_card("xdir(way, turn=0)", "(rows, cols)", "A direction as a step: how many rows down and columns right.", [
            ("way", '"→" | "R" | "NE" | (rows, cols)', "Any arrow in `XARROWS` or `XALT`, a code in `XWORDS`, or a step."),
            ("turn", "int", "Eighths of a turn clockwise: 2 is a quarter turn right, -2 left."),
        ], ['xdir("NE")', 'xdir("→", turn=2)']),
        fn_card("xarrow(way, turn=0)", "str", "The standard arrow for a direction or for a difference between two cells.", [
            ("way", '"R" | "⇨" | (rows, cols)', "As for `xdir`. A longer step such as `(3, 0)` is fine."),
            ("turn", "int", "Eighths of a turn clockwise."),
        ], ['xarrow(XAd("C9") - XAd("C3"))']),
        fn_card("X4, X8, XARROWS, XWORDS, XALT", None, "The directions the kit knows.", [
            ("X4", "list of 4 steps", "Up, right, down, left."),
            ("X8", "list of 8 steps", "Clockwise from up."),
            ("XARROWS", "str of 8 arrows", "In the order of `X8`."),
            ("XWORDS", "dict {code: 0 to 7}", "`U`, `UP`, `N`, `NORTH`, `UR`, `NE` and so on, with their place in `X8`."),
            ("XALT", "list of 8 str", "Other arrow symbols for each direction, 304 in all."),
        ], ["X4", "XARROWS", 'XWORDS["SW"]'], kind="const"),
    ]),
    ("03_address", "Cell addresses and ranges. Also holds the classes XAd and XRng.", [
        fn_card("xcol(col)", "int | str", "Column letters to a number, or a number to letters.", [
            ("col", "str | int", "Text gives the number. A number gives the text."),
        ], ['xcol("AA")', "xcol(27)"]),
        fn_card("xdist(first, second, diag=1)", "int | float", "Distance between two cells or two points.", [
            ("first, second", 'XAd | "B3" | (x, y)', "Two cells, or two points of any two numbers."),
            ("diag", "1 | 0 | -1", "`1` chessboard (a diagonal step counts 1), `0` taxicab, `-1` straight line, which gives a float."),
        ], ['xdist("B3", "E7")', 'xdist("B3", "E7", 0)', 'xdist("B3", "E7", -1)']),
    ]),
    ("04_path", "Cheapest routes between anything. Also holds the class XCosts.", [
        fn_card("xpath(start, step)", "XCosts", "Least cost from `start` to every state it can reach. Use it when a route is not just cells on one map.", [
            ("start", "state | list | set", "One state, or several to start from at once."),
            ("step", "function(state) → [(next state, cost), …]", "Your rule for moving on. A cost of `None` means no move. Costs can't be negative."),
        ], ["xpath(1, lambda n: [(n * 2, 1), (n + 3, 1)] if n < 40 else [])[22]"]),
    ]),
    ("05_map", "Maps. Also holds the class XMap.", [
        fn_card("xhit(rule, value)", "bool", "Does a value meet a rule? `block`, `only` and `stop` are read this way.", [
            ("rule", 'function | "#~" | list | set', "A test, a text of single characters, or a list or set of values."),
            ("value", "any", "The value in a cell."),
        ], ['xhit("#~", "~")', "xhit(lambda v: v > 5, 7)"]),
    ]),
    ("06_map_routes", "Adds four methods to XMap: .costs, .fill, .walk and .groups. No functions of its own.", []),
    ("07_text", "Text and lookups", [
        fn_card("xchars(text)", "list[str]", "A text as the symbols a person sees. An emoji stays whole.", [
            ("text", "any", "Turned into text first."),
        ], ['xchars("a👍🏽b")']),
        fn_card("xnums(text)", "list[int | float]", "Every number in a text.", [
            ("text", "any", "A minus sign counts only when no letter or digit stands right before it."),
        ], ['xnums("3 apples, -2.5 kg, 7-1")']),
        fn_card("xroman(value)", "str | int", "ROMAN and ARABIC in one.", [
            ("value", "int | str", "A number gives numerals. Numerals give the number."),
        ], ["xroman(14)", 'xroman("XIV")']),
        fn_card("xdie(face)", "int | str", "A die face and its number.", [
            ("face", "str | int", "One of ⚀ to ⚅ gives 1 to 6. A whole number 1 to 6 gives the face. Anything else is a `ValueError`."),
        ], ['xdie("⚂")', "xdie(5)"]),
        fn_card("xapprox(value, keys, gives=None, mode=-1)", "item | int | None", "Approximate match, like XLOOKUP and XMATCH. The keys need no sorting.", [
            ("value", "number | str", "What to look up."),
            ("keys", "list | dict | Series", "Alone, a dict or Series gives its value back, and a list gives the position, counted from 0."),
            ("gives", "list | None", "What to give back, one for each key."),
            ("mode", "-1 | 0 | 1", "Exact or next smaller, exact only, exact or next larger. No match gives `None`."),
        ], ['xapprox(72, {0: "F", 60: "D", 70: "C", 80: "B"})', "xapprox(72, [0, 60, 70, 80])"]),
    ]),
    ("08_run", "Games that fail", [
        fn_card("@xrun", "the same function, made safe", "Goes on the line above a `def`. A game that fails or runs too long answers `\"ERR\"`, and the other games still run. It prints what failed as `⛔ l1(0,) failed: ZeroDivisionError: division by zero`, with the arguments cut to 80 characters so the error always shows.", [
            ("work", "function", "Your level function. Setup writes `@xrun` above it for you."),
        ], ["!@xrun\ndef l1(ldata): ..."]),
        fn_card("XBUDGET", None, "Seconds one cell may use before `@xrun` starts cutting games short.", [
            ("XBUDGET", "int", "25 to start with. Excel itself stops a cell after 30 seconds."),
        ], ["XBUDGET"], kind="const"),
    ]),
    ("09_extras", "Lists, routes as text, small maps, tours. Also adds .walk to XAd.", [
        fn_card("xblank(value)", "bool", "Is it `None`, empty text or NaN?", [
            ("value", "any", "One value."),
        ], ['xblank("")', "xblank(0)"]),
        fn_card("xflat(*things)", "list", "Every value in any mix of things, as one flat list with the blanks left out.", [
            ("things", "DataFrame | Series | array | XMap | list | tuple | set | dict | value", "As many as you like, in any mix. A dict counts as its values."),
        ], ['xflat([1, None, [2, ""]], 3)']),
        fn_card("xcounts(*things)", "list[(value, count)]", "Each different value in any mix of things with how often it occurs, most common first.", [
            ("things", "DataFrame | Series | array | XMap | list | tuple | set | dict | value", "The same as for `xflat`. A dict of maps counts across all of them."),
        ], ['xcounts(["a", "b", "a"])']),
        fn_card("xmoves(route)", "list[(rows, cols)]", "A route in any spelling as single steps.", [
            ("route", "str | list[str]", "`\"↑↑→\"`, `\"U2 R3\"`, `\"3 ↑ 2 →\"`, `\"N,E,E\"` or `[\"NE3\", \"S\"]`."),
        ], ['xmoves("U2 R")']),
        fn_card('xgrid(text, rows=";", cols=",")', "XMap", "A map from one text, with its top-left cell at A1. Numbers become numbers.", [
            ("text", "str", "With no row mark the cells fill a square."),
            ("rows, cols", "str, str", "What splits the rows and the cells."),
        ], ['xgrid("1,2;3,4")["B2"]']),
        fn_card("xtour(stops, dist, start=None, end=None)", "(length, order)", "Shortest way to visit every stop, by trying every order. Keep it to about 9 stops.", [
            ("stops", "list", "The places to visit."),
            ("dist", "function(a, b) → number | table", "A function, or anything where `dist[a][b]` is the distance."),
            ("start, end", "a stop | None", "Pin the first and last place. They are not in `stops`."),
        ], ['xtour(["F9", "B2", "C7"], xdist, start="A1")']),
        fn_card("XKNIGHT, XHEX", None, "Move sets for `.costs(ways=…)`.", [
            ("XKNIGHT", "list of 8 steps", "The moves of a chess knight."),
            ("XHEX", "list of 6 steps", "The six neighbours on a hex grid drawn with every other cell."),
        ], ["XKNIGHT[:2]"], kind="const"),
    ]),
    ("10_debug", "Debug copies. Also holds the class XStop.", [
        fn_card("xdebug(space, whole=False)", "a print function with .restore()", "Only for the copies that DebugPython writes with Ctrl+Shift+Q. You never type it. The print it gives also has `.t`, `.v` and `.f`, which put a symbol in front: 👤 a line as typed, 💻 the same line with its values, 🔁 a turn of a `for` loop.", [
            ("space", "dict", "Always `globals()`. The copy then works on copies of your variables."),
            ("whole", "bool", "`True` in the copy of a bonus: the cell itself is the level, and every function in it goes quiet after 100 prints, level functions too."),
        ], ["!print = xdebug(globals())\nprint.t('n = n + 1')\nprint.v(f'{n} = n + 1')\nprint.restore()"]),
        fn_card("XPRINTS", None, "How many prints a debug copy shows before it stops.", [
            ("XPRINTS", "int", "500 to start with. Set it higher in a copy to see more."),
        ], ["XPRINTS"], kind="const"),
    ]),
]

FIGURE = """
<figure class="fig">
<svg viewBox="0 0 980 300" role="img" aria-label="How the five classes connect: a range lists addresses, a map covers a range and gives addresses, and a route search gives costs.">
  <defs><marker id="tip" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="8" markerHeight="8" orient="auto-start-reverse"><path d="M0 0 L10 5 L0 10 z" class="tip"/></marker></defs>
  <g class="pill"><rect x="520" y="14" width="200" height="34" rx="17"/><text x="620" y="36" text-anchor="middle">XMap(xl(…)) · xgrid()</text></g>
  <g class="pill"><rect x="800" y="14" width="160" height="34" rx="17"/><text x="880" y="36" text-anchor="middle">xpath(start, step)</text></g>
  <line class="link" x1="620" y1="48" x2="620" y2="108" marker-end="url(#tip)"/><text class="lab" x="630" y="82">makes</text>
  <line class="link" x1="880" y1="48" x2="880" y2="108" marker-end="url(#tip)"/><text class="lab" x="890" y="82">gives</text>
  <g class="box"><rect x="20" y="110" width="160" height="64" rx="6"/><text class="nm" x="100" y="138" text-anchor="middle">XAd</text><text class="sub" x="100" y="158" text-anchor="middle">tuple (row, col)</text></g>
  <g class="box"><rect x="280" y="110" width="160" height="64" rx="6"/><text class="nm" x="360" y="138" text-anchor="middle">XRng</text><text class="sub" x="360" y="158" text-anchor="middle">tuple of 4 numbers</text></g>
  <g class="box"><rect x="540" y="110" width="160" height="64" rx="6"/><text class="nm" x="620" y="138" text-anchor="middle">XMap</text><text class="sub" x="620" y="158" text-anchor="middle">array + top-left cell</text></g>
  <g class="box"><rect x="800" y="110" width="160" height="64" rx="6"/><text class="nm" x="880" y="138" text-anchor="middle">XCosts</text><text class="sub" x="880" y="158" text-anchor="middle">dict {state: cost}</text></g>
  <line class="link" x1="280" y1="142" x2="184" y2="142" marker-end="url(#tip)"/><text class="lab" x="231" y="134" text-anchor="middle">.cells()</text><text class="lab" x="231" y="158" text-anchor="middle">lists</text>
  <line class="link" x1="540" y1="142" x2="444" y2="142" marker-end="url(#tip)"/><text class="lab" x="491" y="134" text-anchor="middle">.rng</text><text class="lab" x="491" y="158" text-anchor="middle">is one</text>
  <line class="link" x1="700" y1="142" x2="796" y2="142" marker-end="url(#tip)"/><text class="lab" x="749" y="134" text-anchor="middle">.costs()</text><text class="lab" x="749" y="158" text-anchor="middle">gives</text>
  <path class="link" d="M620 174 V226 H100 V178" fill="none" marker-end="url(#tip)"/><text class="lab" x="360" y="218" text-anchor="middle">.find() .near() .ray() .walk() .fill() give lists of</text>
  <path class="link" d="M880 174 V266 H60 V178" fill="none" marker-end="url(#tip)"/><text class="lab" x="470" y="258" text-anchor="middle">on a map its keys are, and .route() lists</text>
  <g class="box quiet"><rect x="20" y="14" width="160" height="34" rx="6"/><text class="nm" x="100" y="36" text-anchor="middle">XStop</text></g><text class="lab" x="190" y="36">an Exception, raised only by debug copies</text>
</svg>
<figcaption>How the classes connect. An arrow points at what you get. <code>XAd</code> and <code>XRng</code> are tuples and <code>XCosts</code> is a dict, so everything Python does with a tuple or a dict works on them too.</figcaption>
</figure>
"""

CSS = """
:root{
  /* layout: one column of UML-style cards; green = class, blue = function, ochre = ready-made value, pink = a data type */
  /* dark only, by choice: the page looks the same whatever theme the viewer has */
  color-scheme:dark;
  --paper:#111715; --card:#19211e; --ink:#e4ebe8; --muted:#98a7a1; --line:#2e3a36; --wash:#202a27;
  --cls:#52c79e; --fn:#86b4ff; --const:#e2b055; --type:#e792c8;
  --sans:"IBM Plex Sans",system-ui,-apple-system,"Segoe UI",sans-serif;
  --mono:"IBM Plex Mono",ui-monospace,"Cascadia Mono",Consolas,monospace;
}
*{box-sizing:border-box}
html{-webkit-text-size-adjust:100%}
body{margin:0;background:var(--paper);color:var(--ink);font:15px/1.5 var(--sans)}
main{max-width:1180px;margin:0 auto;padding:28px 20px 64px;display:flex;flex-direction:column;gap:28px}
h1{font-size:28px;line-height:1.2;margin:0 0 8px;font-weight:600;text-wrap:balance}
h2{font-size:20px;margin:0;font-weight:600}
h3{font:600 20px/1.2 var(--mono);margin:0}
h4{font:600 11px/1 var(--sans);letter-spacing:.08em;text-transform:uppercase;color:var(--muted);margin:0 0 6px}
p{margin:0}
code{font-family:var(--mono);font-size:.92em}
a{color:inherit}
a:focus-visible{outline:2px solid var(--fn);outline-offset:2px}
.lede{max-width:68ch;color:var(--muted)}
.legend{display:flex;flex-wrap:wrap;gap:8px 18px;margin-top:14px;font-size:13px}
.legend span{display:inline-flex;align-items:center;gap:7px}
.legend i{width:12px;height:12px;border-radius:3px;display:inline-block}
.jump{display:flex;flex-wrap:wrap;gap:6px 8px;font:13px var(--mono)}
.jump a{text-decoration:none;padding:3px 9px;border:1px solid var(--line);border-radius:999px;background:var(--card)}
.jump a:hover{border-color:var(--ink)}
.jump a.c{color:var(--cls)} .jump a.f{color:var(--fn)}
section.block{display:flex;flex-direction:column;gap:14px}
.blockhead{display:flex;flex-direction:column;gap:2px}
.blockhead p{color:var(--muted);max-width:75ch}

.fig{margin:0;background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px;overflow-x:auto}
.fig svg{display:block;width:100%;min-width:720px;height:auto}
.fig figcaption{color:var(--muted);font-size:13.5px;margin-top:8px;max-width:80ch}
.fig .box rect{fill:var(--card);stroke:var(--cls);stroke-width:1.6}
.fig .box.quiet rect{stroke:var(--line)}
.fig .nm{font:600 15px var(--mono);fill:var(--cls)}
.fig .sub{font:12px var(--sans);fill:var(--muted)}
.fig .pill rect{fill:var(--wash);stroke:var(--fn);stroke-width:1.2}
.fig .pill text{font:12px var(--mono);fill:var(--fn)}
.fig .link{stroke:var(--ink);stroke-width:1.2}
.fig .tip{fill:var(--ink)}
.fig .lab{font:12px var(--sans);fill:var(--ink)}

.words{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:6px 16px}
.cards{display:grid;gap:16px;grid-template-columns:repeat(auto-fill,minmax(min(100%,340px),1fr));align-items:start}
.cards.classes{grid-template-columns:repeat(auto-fit,minmax(min(100%,460px),1fr))}
.card{background:var(--card);border:1px solid var(--line);border-top:4px solid var(--k);border-radius:8px;min-width:0;scroll-margin-top:12px}
.card.cls{--k:var(--cls)} .card.fn{--k:var(--fn)} .card.const{--k:var(--const)}
.card.wide{grid-column:1/-1}
.card header{padding:12px 16px 10px;border-bottom:1px solid var(--line);display:flex;flex-direction:column;gap:4px}
.card header p{color:var(--muted);font-size:14px}
.kind{font:600 11px/1 var(--sans);letter-spacing:.08em;text-transform:uppercase;color:var(--k)}
.card.cls h3{color:var(--k)}
.base{font-size:13px;color:var(--muted)}
.head{display:flex;flex-wrap:wrap;gap:2px 12px;align-items:baseline}
.head .sig{font-weight:600;font-size:15px;color:var(--k);overflow-wrap:anywhere}
.card section{padding:10px 16px 4px;border-bottom:1px solid var(--line)}
.card section:last-child{border-bottom:0;padding-bottom:10px}
.card.wide section{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,470px),1fr));column-gap:28px}
.card.wide h4{grid-column:1/-1}
.row,.arg{display:grid;grid-template-columns:minmax(0,5fr) minmax(0,3fr);gap:2px 12px;padding:6px 0;border-top:1px dotted var(--line);align-items:baseline}
section .row:first-of-type,.args .arg:first-child,.words .arg:first-child{border-top:0}
.sig,.name{font-weight:500;overflow-wrap:anywhere}
.row .sig{color:var(--ink)}
.ret{white-space:normal;overflow-wrap:anywhere}
.arrow{color:var(--muted)}
.t{color:var(--type)}
.note{grid-column:1/-1;color:var(--muted);font-size:13.5px}
.note code{color:var(--ink)}
.args{padding:8px 16px 2px}
.arg{grid-template-columns:minmax(0,2fr) minmax(0,5fr)}
.arg .name{color:var(--ink)}
.ex{grid-column:1/-1;font-size:12.5px;display:flex;flex-wrap:wrap;gap:0 7px;align-items:baseline;color:var(--muted)}
.ex code{white-space:pre-wrap;overflow-wrap:anywhere;color:var(--muted)}
.ex .gives{font:11px var(--sans);letter-spacing:.04em;text-transform:uppercase;opacity:.8}
.ex .res{color:var(--ink)}
.card>.ex{padding:4px 16px}
.card>.ex:last-child{padding-bottom:12px}
.mini{display:flex;flex-wrap:wrap;gap:4px 6px;margin-top:4px;font:12.5px var(--mono)}
.mini a{text-decoration:none;color:var(--k);padding:1px 8px;border:1px solid var(--line);border-radius:999px}
.mini a:hover{border-color:var(--k)}
.meth{border:1px solid var(--line);border-left:3px solid var(--k);border-radius:6px;padding:8px 12px;margin:6px 0 8px;background:var(--paper);min-width:0;scroll-margin-top:12px;display:flex;flex-direction:column;gap:4px}
.meth .head .sig{font-size:14px}
.meth .what{color:var(--muted);font-size:13.5px}
.meth .args{padding:0}
.meth .arg{padding:4px 0}
.card.wide section{align-items:start}
.cell{display:flex;flex-direction:column;gap:10px}
.cellhead{display:flex;flex-wrap:wrap;gap:4px 12px;align-items:baseline;border-bottom:1px solid var(--line);padding-bottom:6px}
.cellhead code{font-weight:600;font-size:15px}
.cellhead span{color:var(--muted);font-size:14px}
.sample{display:flex;flex-wrap:wrap;gap:14px 28px;align-items:center;background:var(--wash);border-radius:8px;padding:12px 16px}
.sample pre{margin:0;font:13px/1.45 var(--mono)}
.sample p{color:var(--muted);max-width:58ch;font-size:14px}
footer{color:var(--muted);font-size:13px;border-top:1px solid var(--line);padding-top:14px}
@media (max-width:520px){.row,.arg{grid-template-columns:1fr}}
"""


def page():
    words = arg_rows(WORDS)
    cells = "".join(f'<div class="cell"><div class="cellhead"><code>{name}</code><span>{esc(what)}</span></div>'
                    + (f'<div class="cards">{"".join(cards)}</div>' if cards else "") + "</div>" for name, what, cards in CELLS)
    names = [(found[2], found[1]) for found in re.finditer(r'<article class="card (\w+)[^"]*" id="(\w+)"', "".join(CLASSES) + cells)]
    jump = "".join(f'<a class="{"c" if kind == "cls" else "f"}" href="#{name}">{name}</a>' for name, kind in names if kind != "const")
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Python kit class diagram</title>
<meta name="claude:search" content="A class diagram of the Python kit in the MEWC Python in Excel template. It shows each class (XAd, XRng, XMap, XCosts, XStop) as a box with its data and a block for each method, and each standalone function as a box with the data types of its arguments and result, with a worked example for each. A dark reference page to read and jump around in, like a UML class diagram or an API cheat sheet.">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500;600&family=IBM+Plex+Sans:wght@400;500;600&display=swap" rel="stylesheet">
<style>{CSS}</style>
</head>
<body>
<main>
<header>
  <h1>Python kit class diagram</h1>
  <p class="lede">What each class of the kit holds and can do, and what each standalone function takes and gives back. Every example was run against the kit when this page was built, and the result shown is what the kit gave.</p>
  <div class="legend">
    <span><i style="background:var(--cls)"></i>Class: make an object, then use its data and methods after a dot</span>
    <span><i style="background:var(--fn)"></i>Function: call it on its own</span>
    <span><i style="background:var(--const)"></i>Ready-made value: read it, or set it</span>
    <span><i style="background:var(--type)"></i>A data type</span>
  </div>
</header>
<nav class="jump" aria-label="Jump to a name">{jump}</nav>
{FIGURE}
<section class="block" id="words">
  <div class="blockhead"><h2>Argument names that always mean the same thing</h2>
  <p>These names come back in many methods and functions, and each takes the same kinds of data everywhere. <code>|</code> means "or".</p></div>
  <div class="words">{words}</div>
</section>
<section class="block" id="classes">
  <div class="blockhead"><h2>Classes</h2>
  <p>Each box has the class name on top, then how you make one and the data it holds. Every method has a block of its own inside the box, with a row for each argument and the type it gives back.</p></div>
  <div class="sample"><pre>   B C D E F
2  # # # # #
3  # S . . #
4  # . # E #
5  # # # # #</pre>
  <p>The examples use this small map, <code>maze</code>, which sits at B2:F5, and <code>reach = maze.costs("C3", block="#")</code>, the cheapest way from S to every open cell.</p></div>
  <div class="cards classes">{"".join(CLASSES)}</div>
</section>
<section class="block" id="functions">
  <div class="blockhead"><h2>Standalone functions and ready-made values</h2>
  <p>Grouped by the kit cell that holds them. The cells run in this order on the Prep sheet, so each one can use the ones above it.</p></div>
  {cells}
</section>
<footer>Built by <code>tools/kit_diagram.py</code> from the files in <code>kit/</code>, and a test fails when this page and the kit no longer agree. The full explanations are in the <a href="python-kit-user-guide.md">kit user guide</a>. Three more names, <code>XSEEN</code>, <code>XBEGAN</code> and <code>XDEPTH</code>, are the kit's own bookkeeping: leave them alone.</footer>
</main>
</body>
</html>
"""


def results(text):
    """{example: result} for every example a page shows with a result."""
    found = re.findall(r'<p class="ex"><code>(.*?)</code><span class="gives">gives</span><code class="res">(.*?)</code></p>', text, re.S)
    return {html.unescape(code): html.unescape(result) for code, result in found}


def check(text):
    """What is wrong with a page: what the kit has and the diagram lacks, then where text is not the page built now."""
    built = page()
    plain = re.sub(r"<[^>]+>", " ", html.unescape(built))
    problems = list(PROBLEMS)
    problems += [f"not in the diagram: {name}" for name in sorted(space) if name[0] == "x" and callable(space[name]) and f'id="{name}"' not in built]
    problems += [f"not in the diagram: {owner}.{name}" for owner in OWNERS for name, value in vars(space[owner]).items()
                 if name[0] != "_" and callable(value) and f'id="{owner}-{name}"' not in built]
    problems += [f"not in the diagram: {name}" for name in kit_names(space) if name not in plain]
    if text != built:
        old, new = results(text), results(built)
        problems += [f"{code} gives {new[code]}, and the diagram says {old[code]}" for code in new if code in old and old[code] != new[code]]
        problems.append("the page is not the one this tool builds now: run py tools/kit_diagram.py")
    return problems


def main():
    if "--check" in sys.argv:
        problems = check(PAGE.read_text(encoding="utf-8") if PAGE.exists() else "")
    else:
        PAGE.write_text(page(), encoding="utf-8", newline="\n")
        problems = check(PAGE.read_text(encoding="utf-8"))
    for problem in problems:
        print(problem)
    print(f"{PAGE.name}: " + ("ok" if not problems else f"{len(problems)} problems"))
    return bool(problems)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
