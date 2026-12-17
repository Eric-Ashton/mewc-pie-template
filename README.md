# MEWC Python in Excel template

Pre-made Python and VBA for solving Microsoft Excel World Championship (MEWC) cases with Python in Excel. It is the successor to my formula library, [mewc-lambdas](https://github.com/Eric-Ashton/mewc-lambdas).

**Work in progress.** The Python kit works, and the Setup macro turns a case file into a workbook with its tables and maps loaded, colours included, and a Python cell ready for every level and bonus. Ctrl+Shift+Q writes a debug copy of a Python cell, which prints every step. For a level you cannot solve, `create_gc_sheet` searches for the answers from the score the platform shows. There is no finished template to download yet.

| Path | What |
|---|---|
| `kit/*.py` | The Python kit. Each file is one Python cell on the Prep sheet, run in name order |
| `vba/python_cells.bas` | Writes and reads Python cells from VBA, and loads the kit into a workbook |
| `vba/setup_workbook_subs.bas` | The Setup button: imports the case, labels its rows, builds AG and Hints |
| `vba/level_cells.bas` | Writes the Python cells for the levels and bonuses |
| `vba/find_blocks.bas` | Finds the tables and maps on every sheet |
| `vba/block_code.bas` | Names them and writes the Python that loads them |
| `vba/colour_maps.bas` | Writes the meaning of the colours on a map in a copy of its sheet, because Python in Excel cannot read fills |
| `vba/debug_python.bas` | Ctrl+Shift+Q: writes a copy of a Python cell that prints every step and any error |
| `vba/guess_and_check.bas`, `vba/gc_buttons.bas` | Guess-and-check: the next column of guesses from the score of the last one ([how it works](docs/guess-and-check.md)) |
| `vba/table_maker.bas` | The level data table: a sheet that runs one Excel formula over every game of a level, with What-If Analysis |
| `vba/sync_template_from_repo.bas` | Brings the VBA and the kit in the template up to date with this repo |
| `tools/build_template.ps1` | Builds the template workbook from the files here. It needs a Prep sheet to start from |
| `tools/run_setup.ps1`, `tools/compare_setup.py` | Run Setup on a set of practice cases and compare the result with finished templates |
| `tools/score_blocks.py` | Scores the tables and maps Setup finds against a hand-classified list |
| `tools/kit_check.py` | Checks that every kit file compiles and fits in a cell |
| `tools/vba_check.py` | Finds reserved and undeclared names in the VBA without opening Excel |
| `tools/replay_solves.py` | Runs solved workbooks with the old and new kit and compares the answers |
| `tests/` | Tests for the kit |
| `REQUIREMENTS.md` | What the template should do, what is decided and what is open |

## The kit

| File | What it gives you |
|---|---|
| `01_round` | `xround`: rounds the way Excel does |
| `02_direction` | `xdir`, `xarrow`: arrows, compass points and words as steps |
| `03_address` | `XAd`, `XRng`, `xcol`, `xdist`: cell addresses you can do arithmetic on |
| `04_path` | `xpath`: least-cost routes between any kind of states |
| `05_map`, `06_map_routes` | `XMap`: a block of cells addressed as on the sheet, with neighbours, routes, regions, turns and mirrors |
| `07_text` | `xchars`, `xnums`, `xroman`, `xapprox` |
| `08_run` | `@xrun`: a game that fails or hangs answers "ERR" and the other games still run |
| `09_extras` | `xflat`, `xmoves`, `xgrid`, `xtour` |
| `10_debug` | `xdebug`: limits what a debug copy prints, and puts your variables back after it |

## Changing the kit

Edit the file in `kit/`, then run:

```
py tools/kit_check.py
py -m unittest discover tests
```

## Updating the template

1. Get the latest files with `git pull`.
2. Open the template workbook, press Alt+F11, open the module `sync_template_from_repo`, click inside `sync_all` and press F5. It is not in the Alt+F8 list, so you cannot start it by accident during a round.
3. Read what changed, save the template and open it again.

It needs File > Options > Trust Center > Macro Settings > Trust access to the VBA project object model. Edits you made to the VBA or the kit in the template itself are replaced, so make changes in the files here.

Case files belong to their authors and are not in this repo.

## License

[MIT](LICENSE)
