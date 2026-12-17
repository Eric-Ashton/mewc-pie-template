"""Score the tables and maps Setup finds against a workbook of hand-classified blocks.

    py tools/score_blocks.py "<Case Data Types>.xlsx" cases.txt <runs> [--extras]

cases.txt and <runs> come from compare_setup.py and run_setup.ps1. The key has a sheet
Tables with the columns Case (the folder name), Family, Type and Excel Reference; the rows
of the families Tables and Grids count. Two ranges are the same when they hold the same
cells with a value or a fill. A row is usable when they share 90% of those cells, or the
block has one or two title rows too many, and a table was not taken for a map.
"""
import re
import sys
import warnings
from collections import Counter
from pathlib import Path

import openpyxl
from openpyxl.utils import range_boundaries

warnings.simplefilter("ignore")
FAMILY = {"Map": "M", "Map collection": "M"}
LOADED = {"Record table", "Lookup", "Cross-tab", "List", "Text", "Table collection", "Value collection", "Long text", *FAMILY}


def plain(text):
    return re.sub(r"[^a-z0-9]", "", text.lower())


def first_range(reference, sheets):
    """(sheet, range) of a reference; of 'First:Last'!A1:B2 the first sheet."""
    sheet, _, cells = reference.rpartition("!")
    sheet = sheet.strip("'").replace("''", "'")
    if sheet in sheets:
        return sheet, cells
    for cut in (m.start() for m in re.finditer(":", sheet)):
        if sheet[:cut] in sheets and sheet[cut + 1:] in sheets:
            return sheet[:cut], cells
    return None, cells


def filled(cell):
    if cell.fill.fill_type is None:
        return False
    colour = getattr(cell.fill, "fgColor", None)        # a gradient has none
    return colour is None or not (colour.rgb == "FFFFFFFF" or colour.type == "theme" and colour.theme == 0 and not colour.tint)


def content(sheet, cells):
    left, top, right, bottom = range_boundaries(cells)
    return {(c.row, c.column) for row in sheet.iter_rows(top, bottom, left, right) for c in row
            if c.value not in (None, "") or filled(c)}


def found_blocks(book):
    for row in book["_blocks"].iter_rows(min_row=2, values_only=True):
        if not any(row):
            break                               # the colour legend starts below a blank row
        sheet, cells, kind, _, name, _, details = row[:7]
        if kind != "Level table":
            parts = re.match(r"\d+ blocks: (.*?)(?:; |$)", details or "")
            ranges = [(sheet, cells)]
            if parts:
                ranges += [tuple(p.rsplit("!", 1)) for p in parts[1].split(", ") if "!" in p]
            yield kind, ranges, name


def main(key_file, case_list, runs, extras):
    rows = openpyxl.load_workbook(key_file, data_only=True)["Tables"].iter_rows(values_only=True)
    head = next(rows)
    key = [dict(zip(head, r)) for r in rows if r[0]]
    total, misses, more = Counter(), [], []
    for line in Path(case_list).read_text(encoding="utf-8-sig").splitlines():
        path, short = line.split("|")
        book = openpyxl.load_workbook(Path(runs) / short / f"{short} - vba.xlsm")
        blocks, used = list(found_blocks(book)), set()
        for row in key:
            if plain(row["Case"]) != plain(Path(path).parent.name) or row["Family"] not in ("Tables", "Grids") or row["Type"] not in LOADED:
                continue
            total["rows"] += 1
            sheet, cells = first_range(row["Excel Reference"], book.sheetnames)
            want = content(book[sheet], cells) if sheet else set()
            box = range_boundaries(cells)
            best = (0, None, None)
            for i, (kind, ranges, _) in enumerate(blocks):
                for where, part in ranges:
                    if where == sheet:
                        have = content(book[sheet], part)
                        best = max(best, (len(want & have) / max(1, len(want | have)), i, part), key=lambda b: b[0])
            score, i, part = best
            if i is None:
                misses.append((short, row["Type"], row["Excel Reference"], "not found"))
                continue
            used.add(i)
            kind, got = blocks[i][0], range_boundaries(part)
            same = score > .999
            near = score > .9 or (got[0], got[2], got[3]) == (box[0], box[2], box[3]) and 0 < box[1] - got[1] <= 2
            total["same range"] += same
            total["same type"] += kind == row["Type"]
            total["both"] += same and kind == row["Type"]
            total["usable"] += near and kind in LOADED and FAMILY.get(kind) == FAMILY.get(row["Type"])
            if not (same and kind == row["Type"]):
                misses.append((short, row["Type"], row["Excel Reference"], f"{score:.2f} {kind} {part}"))
        more += [(short, kind, *ranges[0], name) for i, (kind, ranges, name) in enumerate(blocks) if i not in used and kind in LOADED]
    for miss in misses:
        print(" | ".join(miss))
    print(f"loaded but not in the key: {len(more)}")
    if extras:
        for m in more:
            print("+", " | ".join(map(str, m)))
    print(dict(total))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) < 4:
        sys.exit(__doc__)
    main(*sys.argv[1:4], "--extras" in sys.argv)
