"""Check the VBA for names that stop it from compiling: reserved words used as a name, and
variables that are set but never declared. Excel reports these in a message box, even when a
script runs it hidden, so run this before building the template.

    py tools/vba_check.py

It reads the names only. Excel can still find other mistakes.
"""
import re
import sys
from pathlib import Path

VBA = Path(__file__).resolve().parent.parent / "vba"
RESERVED = set("""and as boolean byref byte byval call case close const currency date debug declare dim do double each
else elseif empty end enum erase error event exit false for friend function get global gosub goto if imp implements in
input integer is let lib like long loop lset me mod new next not nothing null object on open option optional or
paramarray preserve print private property public put raiseevent redim rem resume return rset seek select set single
static step stop string sub then to true type typeof until variant wend while with withevents write xor""".split())
START = re.compile(r"(?:(?:Public|Private|Friend)\s+)?(Sub|Function|Type|Enum|Const)\s+(\w+)\s*(.*)")
DECLARED = re.compile(r"(\w+)(?:\(\))?\s+As\b")
SET = re.compile(r"(?:^\s*(?:Set\s+)?|:\s+|Then\s+|Else\s+|For\s+)(\w+)\s*=|For Each (\w+)")


def code_lines(path):
    text = re.sub(r" _\r?\n\s*", " ", path.read_text(encoding="utf-8"))
    return [re.sub(r'"(?:[^"]|"")*"', '""', line).split("'")[0] for line in text.splitlines() if not line.startswith("Attribute")]


def module_names(lines, public_only=False):
    names, in_enum = set(), False
    for line in lines:
        start = START.match(line)
        if start and not (public_only and line.startswith("Private")):
            names.add(start[2].lower())
        if line.startswith("End Enum"):
            in_enum = False
        elif in_enum and line.strip():
            names.add(line.split()[0].lower())
        in_enum = in_enum or bool(start and start[1] == "Enum")
        if re.match(r"Public (?!Sub|Function|Type|Enum|Const)" if public_only else r"(Public|Private|Dim) (?!Sub|Function|Type|Enum|Const)", line):
            names |= {name.lower() for name in DECLARED.findall(line)}
    return names


def problems(lines, known):
    found, local = [], None
    for line in lines:
        start = START.match(line)
        new = {name.lower() for name in DECLARED.findall(line)}
        plain = re.sub(r"\([^()]*\)", "", line)
        for listed in re.findall(r"^\s*(?:Dim|Static|ReDim Preserve|ReDim|Const)\s+(.*)", plain):
            new |= {part.split()[0].lower() for part in listed.split(",") if part.split()}
        found += [f"reserved word used as a name: {name}" for name in sorted(new & RESERVED)]
        if start and start[1] in ("Sub", "Function"):
            local = new | {start[2].lower()}
        elif local is not None:
            local |= new
            for one, other in SET.findall(line):
                name = (one or other).lower()
                if name not in local | known | RESERVED:
                    found.append(f"not declared: {name}   in   {line.strip()[:70]}")
        if re.match(r"End (Sub|Function)", line):
            local = None
    return found


def main():
    modules = {path: code_lines(path) for path in sorted(VBA.glob("*.bas"))}
    shared = set().union(*(module_names(lines, public_only=True) for lines in modules.values()))
    bad = 0
    for path, lines in modules.items():
        found = problems(lines, shared | module_names(lines))
        bad += len(found)
        print(f"{path.name:26} {'; '.join(found) or 'ok'}")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
