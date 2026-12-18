"""Check docs/python-kit-user-guide.md against the kit.

    py tools/guide_check.py           every example gives the result the guide shows, and every kit name is in the guide
    py tools/guide_check.py --fill    write the results the kit gives now into the guide (then read what changed)

An example is a line in a ```python block that ends with "# → result". The lines above it in
the block are run first. Blocks marked ```python excel need Excel and are not run.
"""
import contextlib
import io
import re
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
GUIDE = REPO / "docs" / "python-kit-user-guide.md"
sys.path.insert(0, str(REPO / "tests"))
from kit_loader import load_kit  # noqa: E402

EXAMPLE = re.compile(r"^(.*?\S)(\s+)# → (.*)$")
CLASSES = ("XAd", "XRng", "XMap", "XCosts")


def kit_names(space):
    """The names a solver can use: x and X names, and what the classes offer."""
    names = sorted(name for name in space if name[0] in "xX")
    for owner in CLASSES:
        names += sorted(f".{name}" for name in vars(space[owner]) if name[0] != "_")
    return names


def check(text, fill=False):
    """(problems, text with the results filled in)."""
    space, problems, lines, waiting, inside = load_kit(), [], text.split("\n"), [], False

    def run(code, n, show=False):
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                return eval(code, space) if show else exec(compile(code, f"guide line {n}", "exec"), space)
        except Exception as error:      # noqa: BLE001
            problems.append(f"line {n}: {type(error).__name__}: {error}")

    for n, line in enumerate(lines, 1):
        if line.startswith("```"):
            if inside and waiting:
                run("\n".join(waiting), n)
            inside, waiting = line.strip() == "```python", []
        elif inside:
            found = EXAMPLE.match(line)
            if not found:
                waiting.append(line)
                continue
            if waiting:
                run("\n".join(waiting), n)
                waiting = []
            before = len(problems)
            result = repr(run(found[1], n, show=True))
            if len(problems) > before:
                continue
            if fill:
                lines[n - 1] = f"{found[1]}{found[2]}# → {result}"
            elif result != found[3]:
                problems.append(f"line {n}: {found[1].strip()} gives {result}, and the guide says {found[3]}")
    problems += [f"not in the guide: {name}" for name in kit_names(space) if name not in text]
    return problems, "\n".join(lines)


def main():
    fill = "--fill" in sys.argv
    problems, text = check(GUIDE.read_text(encoding="utf-8"), fill)
    if fill:
        GUIDE.write_text(text, encoding="utf-8", newline="\n")
    for problem in problems:
        print(problem)
    print(f"{GUIDE.name}: " + ("ok" if not problems else f"{len(problems)} problems"))
    return bool(problems)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
