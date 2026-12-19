"""Check that nothing in the template can reach an AI model, or anything else on the network.

    py tools/no_ai_check.py

The VBA may create only the Windows objects listed below, calls no Windows functions, starts
no other program and writes no online Excel function, except TRANSLATE in number_words.bas. The kit imports only the modules listed below. Both are lists of
what is allowed, so something new has to be added here by hand before the check passes.
"""
import ast
import re
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
OBJECTS = {"Scripting.Dictionary", "Scripting.FileSystemObject", "VBScript.RegExp", "ADODB.Stream"}
MODULES = {"bisect", "builtins", "collections", "copy", "fractions", "functools", "heapq", "io", "itertools", "math",
           "numpy", "pandas", "re", "signal", "string", "sys", "time", "traceback", "types", "typing", "unicodedata", "warnings"}
FORBIDDEN = {
    "a web request": r"XMLHTTP|WinHttp|InternetExplorer|WEBSERVICE|QueryTables|FollowHyperlink|\bWorkbook\.Queries\b|URLDownload",
    "a Windows function": r"^\s*(Public\s+|Private\s+)?Declare\b",
    "another program": r"(?<![\w.])Shell\b|WScript|SendKeys|AppActivate|\bDDE\w+|\bGetObject\b",
    "Copilot": r"\bCOPILOT\b|\.Copilot",
    "an online Excel function": r"\b(TRANSLATE|DETECTLANGUAGE|STOCKHISTORY|IMAGE|RTD)\s*\(",
}
# The one place that may go online, and only when the user runs that macro: the number words
# of create_eng_card_sheet come from Excel's TRANSLATE.
ALLOWED = {"number_words.bas": {"an online Excel function": r"TRANSLATE\(BAHTTEXT\("}}


def without_comment(line):
    """A VBA line without its strings' apostrophes mistaken for comments."""
    inside = False
    for k, c in enumerate(line):
        if c == '"':
            inside = not inside
        elif c == "'" and not inside:
            return line[:k]
    return line


def vba_problems(name, text):
    for n, line in enumerate(text.splitlines(), 1):
        code = without_comment(line)
        for what, pattern in FORBIDDEN.items():
            if re.search(pattern, code, re.I) and not re.search(ALLOWED.get(name, {}).get(what, "(?!)"), code):
                yield f"{name}:{n} {what}: {code.strip()}"
        for call in re.finditer(r"CreateObject\s*\(\s*([^)]*)\)", code, re.I):
            if call[1].strip().strip('"') not in OBJECTS:
                yield f"{name}:{n} an object that is not on the list: {call[1]}"
        if re.search(r"\bAs\s+New\s+(?!Collection\b)\w", code, re.I):
            yield f"{name}:{n} an object that is not on the list: {code.strip()}"


def kit_problems(name, text):
    for node in ast.walk(ast.parse(text)):
        found = []
        if isinstance(node, ast.Import):
            found = [a.name for a in node.names]
        elif isinstance(node, ast.ImportFrom):
            found = [node.module or "."]
        elif isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "__import__":
            found = [getattr(node.args[0], "value", "?") if node.args else "?"]
        for module in found:
            if str(module).split(".")[0] not in MODULES:
                yield f"{name}:{node.lineno} a module that is not on the list: {module}"


def main():
    vba, kit = sorted((REPO / "vba").glob("*.bas")), sorted((REPO / "kit").glob("*.py"))
    problems = [p for f in vba for p in vba_problems(f.name, f.read_text(encoding="utf-8"))]
    problems += [p for f in kit for p in kit_problems(f.name, f.read_text(encoding="utf-8"))]
    for p in problems:
        print(p)
    if not vba or not kit:
        problems.append("no files")
    print(f"{len(vba)} VBA modules and {len(kit)} kit files: " +
          ("no AI model, web request or other program, except TRANSLATE for create_eng_card_sheet" if not problems
           else f"{len(problems)} problems"))
    return bool(problems)


if __name__ == "__main__":
    sys.exit(main())
