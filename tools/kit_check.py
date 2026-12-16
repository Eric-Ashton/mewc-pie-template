"""Check every kit file before it goes into a Python cell on Prep.

Each file must compile, end with a text expression (what the cell shows on Prep), and fit in
one =PY("...",1) formula once its double quotes are doubled. Excel refuses more than 8,192
characters; the kit stops at 7,500 to leave room for edits.

    py tools/kit_check.py
"""
import ast
import sys
from pathlib import Path

KIT = Path(__file__).resolve().parent.parent / "kit"
LIMIT = 7500


def formula_length(code):
    """Length as Excel counts it: UTF-16 units, so an emoji is 2."""
    return len(('=PY("' + code.replace('"', '""') + '", 1)').encode("utf-16-le")) // 2


def problems(path):
    code = path.read_text(encoding="utf-8").rstrip("\n")
    found = []
    try:
        last = ast.parse(code).body[-1]
        if not (isinstance(last, ast.Expr) and isinstance(last.value, ast.Constant) and isinstance(last.value.value, str)):
            found.append("does not end with a text line for Prep to show")
    except SyntaxError as error:
        found.append(f"does not compile: {error}")
    size = formula_length(code)
    if size > LIMIT:
        found.append(f"is {size} characters as a formula, over {LIMIT}")
    return size, found


def main():
    bad = 0
    for path in sorted(KIT.glob("*.py")):
        size, found = problems(path)
        bad += len(found)
        print(f"{path.name:24} {size:5}  {'; '.join(found) or 'ok'}")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
