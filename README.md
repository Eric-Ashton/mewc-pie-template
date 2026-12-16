# MEWC Python in Excel template

Pre-made Python and VBA for solving Microsoft Excel World Championship (MEWC) cases with Python in Excel. It is the successor to my formula library, [mewc-lambdas](https://github.com/Eric-Ashton/mewc-lambdas).

**Work in progress.** The Python kit works. The VBA that turns a case file into a ready-to-solve workbook is being built, and there is no finished template to download yet.

| Path | What |
|---|---|
| `kit/*.py` | The Python kit. Each file is one Python cell on the Prep sheet, run in name order |
| `vba/python_cells.bas` | Writes and reads Python cells from VBA, and loads the kit into a workbook |
| `tools/kit_check.py` | Checks that every kit file compiles and fits in a cell |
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

## Changing the kit

Edit the file in `kit/`, then run:

```
py tools/kit_check.py
py -m unittest discover tests
```

Case files belong to their authors and are not in this repo.

## License

[MIT](LICENSE)
