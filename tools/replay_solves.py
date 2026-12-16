"""Run the Python cells of solved workbooks outside Excel, with their own kit and with the kit in
this repo, and report any level or bonus whose answers differ. Run it after changing the kit.

    py tools/replay_solves.py "<folder of cases>" [--match "solve complete"] [--workers 6]

It only reads the workbooks. xl() is imitated from the values saved in the file, so a cell that
needs a live formula result may fail here and work in Excel; such a cell fails with both kits and
is counted as "fails with both", not as a difference. Case files stay out of this repo.
"""
import argparse
import ast
import concurrent.futures
import contextlib
import html
import io
import re
import subprocess
import sys
import json
import warnings
import zipfile
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
PY_CALL = re.compile(r"_xlws\.PY\((\d+),(\d+),?(.*)\)\s*$", re.S)


def split_args(text):
    """Split formula arguments on commas that are not inside a quoted sheet name."""
    return [part for part in re.findall(r"(?:'(?:[^']|'')*'|[^,'])+", text)]


def scripts(path):
    xml = zipfile.ZipFile(path).read("xl/python.xml").decode("utf-8")
    codes = re.findall(r"<pythonScript[^>]*>(.*?)</pythonScript>", xml, re.S)
    return [html.unescape(re.sub(r"<[^>]+>", "", code)) for code in codes]


def replay(path, use_repo_kit):
    import numpy as np
    import openpyxl
    import pandas as pd
    from openpyxl.utils.cell import range_boundaries

    codes = scripts(path)
    formulas = openpyxl.load_workbook(path)
    values = openpyxl.load_workbook(path, data_only=True)
    space = {"np": np, "pd": pd}
    result = {}

    def read(ref, home, headers=False):
        sheet, _, box = ref.rpartition("!")
        sheet = sheet.strip("'").replace("''", "'") or home
        left, top, right, bottom = range_boundaries(box.replace("$", ""))
        ws = values[sheet]
        rows = [[ws.cell(r, c).value for c in range(left or 1, (right or ws.max_column) + 1)]
                for r in range(top or 1, (bottom or ws.max_row) + 1)]
        if ":" not in box:
            return rows[0][0]
        frame = pd.DataFrame(rows[1:], columns=rows[0]) if headers else pd.DataFrame(rows)
        return frame.infer_objects()

    def spill(ws, row, col, answer):
        if isinstance(answer, (pd.Series, pd.DataFrame, np.ndarray)):
            answer = np.asarray(answer, dtype=object).tolist()
        lines = answer if isinstance(answer, (list, tuple)) else [answer]
        for i, line in enumerate(lines):
            for j, value in enumerate(line if isinstance(line, (list, tuple)) else [line]):
                value = value.item() if isinstance(value, np.generic) else value
                if isinstance(value, (int, float, str, bool, type(None))):
                    with contextlib.suppress(AttributeError):
                        ws.cell(row + i, col + j).value = value
        return lines

    kit_done = False
    for ws in formulas.worksheets:
        for line in ws.iter_rows():
            for cell in line:
                call = PY_CALL.search(str(getattr(cell.value, "text", "")))
                if not call:
                    continue
                code, refs = codes[int(call[1])], split_args(call[3])
                if use_repo_kit and ws.title == "Prep":
                    if not kit_done:
                        for part in sorted((REPO / "kit").glob("*.py")):
                            exec(compile(part.read_text(encoding="utf-8"), str(part), "exec"), space)
                        kit_done = True
                    continue
                code = re.sub(r"%P(\d+)%", lambda m: f'"{m[1]}"', code).replace("%%", "%")
                space["xl"] = lambda key, headers=False, refs=refs, home=ws.title: read(refs[int(key) - 2] if key.isdigit() else key, home, headers)
                name, answer = f"{ws.title}!{cell.coordinate}", None
                try:
                    tree = ast.parse(code)
                    tail = tree.body.pop() if tree.body and isinstance(tree.body[-1], ast.Expr) else None
                    exec(compile(tree, name, "exec"), space)
                    if tail is not None:
                        answer = eval(compile(ast.Expression(tail.value), name, "eval"), space)
                except Exception as error:
                    result[name] = f"!{type(error).__name__}: {error}"
                    continue
                if call[2] == "0":
                    result[name] = [str(value) for value in spill(values[ws.title], cell.row, cell.column, answer)]
    return result


def worker(path, kit):
    warnings.filterwarnings("ignore")
    quiet = io.StringIO()
    with contextlib.redirect_stdout(quiet), contextlib.redirect_stderr(quiet):
        result = replay(path, kit == "repo")
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps(result))


def run(path, kit, limit):
    try:
        done = subprocess.run([sys.executable, __file__, str(path), "--worker", kit], capture_output=True, timeout=limit)
        return json.loads(done.stdout.decode("utf-8")) if done.returncode == 0 else done.stderr.decode("utf-8", "replace")[-300:]
    except subprocess.TimeoutExpired:
        return f"took over {limit} s"


def main():
    ask = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ask.add_argument("folder")
    ask.add_argument("--match", default="solve complete")
    ask.add_argument("--workers", type=int, default=6)
    ask.add_argument("--limit", type=int, default=300, help="seconds allowed per workbook")
    ask.add_argument("--worker", help=argparse.SUPPRESS)
    given = ask.parse_args()
    if given.worker:
        return worker(given.folder, given.worker)
    sys.stdout.reconfigure(encoding="utf-8")
    paths = [path for path in sorted(Path(given.folder).rglob("*.xlsm")) if given.match in path.name and not path.name.startswith("~$")]
    totals = {"same": 0, "fails with both": 0, "different": 0, "workbook not run": 0}
    with concurrent.futures.ThreadPoolExecutor(given.workers) as pool:
        jobs = [(path, pool.submit(run, path, "own", given.limit), pool.submit(run, path, "repo", given.limit)) for path in paths]
        for path, own, repo in jobs:
            own, repo = own.result(), repo.result()
            if isinstance(own, str) or isinstance(repo, str):
                totals["workbook not run"] += 1
                print(f"{path.name}: not run. own kit: {own if isinstance(own, str) else 'ok'}; repo kit: {repo if isinstance(repo, str) else 'ok'}")
                continue
            for name in own:
                before, after = own[name], repo.get(name)
                failed = isinstance(before, str)
                if before == after or failed and (isinstance(after, str) or set(after) == {"ERR"}):
                    totals["fails with both" if failed else "same"] += 1
                    if failed:
                        print(f"{path.name} {name}: {before.strip().splitlines()[-1]}")
                else:
                    totals["different"] += 1
                    print(f"{path.name} {name}: DIFFERENT\n    own  {str(before)[:160]}\n    repo {str(after)[:160]}")
    print(f"{len(paths)} workbooks: " + ", ".join(f"{count} {name}" for name, count in totals.items()))
    return 1 if totals["different"] else 0


if __name__ == "__main__":
    sys.exit(main())
