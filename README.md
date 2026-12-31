# MEWC Python in Excel template

**Note: This template does not use AI - while AI helps prepare the template ahead of time, during the competition itself there are no AI API calls nor any other use of AI models.**

Pre-made Python and VBA for solving Microsoft Excel World Championship (MEWC) cases with Python in Excel. It is the successor to my formula library, [mewc-lambdas](https://github.com/Eric-Ashton/mewc-lambdas).

The Setup macro turns a case file into a workbook with its tables and maps loaded, colours included, and a Python cell ready for every level and bonus. It handles both case layouts by itself: everything on one Case sheet, or each level and the bonuses on a sheet of their own. The MEWC PiE tab of the ribbon has a small button for each of those cells, which takes you straight to it, and large buttons for Debug, Setup, the kit diagram, Reset Python Runtime and the Python Editor. Ctrl+Shift+Q writes a debug copy of a Python cell, which prints every step: 👤 the line as typed, 💻 the same line with its values. For a level you cannot solve, `create_gc_sheet` searches for the answers from the score the platform shows. The [kit user guide](docs/python-kit-user-guide.md) explains the pre-made Python.

## Using the template

It needs Excel for Windows with Microsoft 365 and Python in Excel.

1. Download the `.xlsm` file from [Releases](https://github.com/Eric-Ashton/mewc-pie-template/releases).
2. Windows blocks macros in downloaded files: right-click the file, choose Properties, and tick Unblock.
3. Open it. On the Prep sheet, fill in the case's folder (C1), the case's file name (C2) and a name for your solution, ending in .xlsm (C3).
4. Click Setup. It saves the template, so the three inputs are still there if you want to run it again. After a few seconds your solution file is ready: each level has a Python cell to finish, and its tables and maps are loaded.

A map is loaded under the name of its sheet. Its cell values are in that map, its colours in a second one named `<map>_fill`, and the table that explains it is `<map>_legend`. The [kit user guide](docs/python-kit-user-guide.md#what-setup-loads-with-a-map) shows how to use them together.

Setup itself runs on your computer and goes to no web address. Python in Excel runs the finished Python cells in Microsoft's cloud, as it does for any workbook, and no AI model is involved there either. `tools/no_ai_check.py` checks the code for this after every change. It lets one thing through: the Python Kit Diagram button of the ribbon opens a page in your browser. That page is a file the workbook writes from its own copy of the [kit diagram](docs/python-kit-diagram.html), which has no link to the web.

## What is in the repo

| Path | What |
|---|---|
| `kit/*.py` | The Python kit. Each file is one Python cell on the Prep sheet, run in name order |
| `vba/python_cells.bas` | Writes and reads Python cells from VBA, and loads the kit into a workbook |
| `vba/setup_workbook_subs.bas` | The Setup button: imports the case, labels its rows, builds AG and Hints |
| `vba/level_cells.bas` | Writes the Python cells for the levels and bonuses, and the row indexes above the headers of a level that is read as rows |
| `vba/find_blocks.bas` | Finds the tables and maps on every sheet |
| `vba/block_code.bas` | Names them and writes the Python that loads them |
| `vba/colour_maps.bas` | Writes the meaning of the colours on a map in a copy of its sheet, because Python in Excel cannot read fills |
| `vba/debug_python.bas` | Ctrl+Shift+Q: writes a copy of a Python cell that prints every step, every turn of a for loop and any error. In a level cell it follows the functions, in a bonus cell every line |
| `vba/jump_buttons.bas`, `ribbon/customUI14.xml` | The MEWC PiE tab of the ribbon. Jump To has 16 small buttons: `S`, `L1` to `L7` and `B1` to `B5` go to the Setup Data cell and to the Python cell of a level or bonus, and `P`, `AG` and `H` to the Prep, AG and Hints sheets. Tools has five large buttons: Debug, Setup, Python Kit Diagram, Reset Python Runtime and Python Editor |
| `vba/guess_and_check.bas`, `vba/gc_buttons.bas` | Guess-and-check: the next column of guesses from the score of the last one ([how it works](docs/guess-and-check.md)) |
| `vba/table_maker.bas` | The level data table: a sheet that runs one Excel formula over every game of a level, with What-If Analysis |
| `vba/number_sheet.bas` | Writes the hidden sheet `_nums`: number words and primes for 1 to 10,000 |
| `vba/utility_subs.bas`, `vba/utility_functions.bas` | Utility macros and worksheet functions from the EFL template ([mewc-lambdas](https://github.com/Eric-Ashton/mewc-lambdas)), such as `frequency_table`, `flood_fill`, `split_cols` and `get_color` |
| `vba/sync_template_from_repo.bas` | Brings the VBA and the kit in the template up to date with this repo |
| `tools/build_template.ps1` | Builds the template workbook from the files here, stores the kit diagram in it and puts the ribbon tab into the file. It needs a Prep sheet to start from: the published template will do |
| `tools/check_template.py` | Checks a built template for anything private or left over, and compares its VBA, kit, ribbon tab and kit diagram with the repo |
| `tools/run_setup.ps1`, `tools/compare_setup.py` | Run Setup on a set of practice cases and compare the result with finished templates |
| `tools/score_blocks.py` | Scores the tables and maps Setup finds against a hand-classified list |
| `tools/made_up_case.py` | Writes made-up cases with many table layouts, and checks that Setup finds them all. Two more kinds test a case whose sheets have the template's own names, and a case with its levels on sheets of their own |
| `tools/kit_check.py` | Checks that every kit file compiles and fits in a cell |
| `tools/vba_check.py` | Finds reserved and undeclared names in the VBA without opening Excel |
| `tools/compile_check.ps1` | Compiles the VBA of a built template in a hidden Excel, and names the module and line of a compile error. Without it, Setup in a hidden Excel waits on a dialog nobody sees |
| `tools/no_ai_check.py` | Checks that the VBA and the kit have no way to reach an AI model, the web or another program |
| `tools/guide_check.py` | Runs every example in the kit user guide and checks that no kit name is missing from it |
| `tools/kit_diagram.py` | Builds the kit's class diagram. With `--check` it says where the page and the kit no longer agree |
| `tools/replay_solves.py` | Runs solved workbooks with the old and new kit and compares the answers |
| `tests/` | Tests for the kit, the guide, the diagram and the no-AI check |
| `docs/python-kit-user-guide.md` | How to use the kit: every function and class, with examples |
| `docs/python-kit-diagram.html` | The kit as a class diagram on one page. Open it in a browser from your copy of the repo: GitHub shows only its source |
| `REQUIREMENTS.md` | What the template should do, what is decided and what is open |

## The kit

The [kit user guide](docs/python-kit-user-guide.md) explains each of these with examples.

The kit class diagram, `docs/python-kit-diagram.html`, shows the same kit on one page: a box for each class with its data and a block for each method, and a box for each function, with the data types of the arguments and of the result. Open the file in a browser.

| File | What it gives you |
|---|---|
| `01_round` | `xround`: rounds the way Excel does. It also turns on pandas copy-on-write |
| `02_direction` | `xdir`, `xarrow`: arrows, compass points and words as steps |
| `03_address` | `XAd`, `XRng`, `xcol`, `xdist`: cell addresses you can do arithmetic on |
| `04_path` | `xpath`: least-cost routes between any kind of states |
| `05_map`, `06_map_routes` | `XMap`: a block of cells addressed as on the sheet, with neighbours, routes, regions, turns and mirrors |
| `07_text` | `xchars`, `xnums`, `xroman`, `xdie`, `xapprox` |
| `08_run` | `@xrun`: a game that fails or hangs answers "ERR" and the other games still run |
| `09_extras` | `xflat`, `xmoves`, `xgrid`, `xtour` |
| `10_debug` | `xdebug`: limits what a debug copy prints, starts each line with its symbol, and puts your variables back after it |

## Changing the kit

Edit the file in `kit/`, its part of the [kit user guide](docs/python-kit-user-guide.md) and its box in `tools/kit_diagram.py`, then run:

```
py tools/kit_check.py
py tools/guide_check.py
py tools/kit_diagram.py
py -m unittest discover tests
```

## Updating the template

1. Get the latest files with `git pull`.
2. Open the template workbook, press Alt+F11, open the module `sync_template_from_repo`, click inside `sync_all` and press F5. It is not in the Alt+F8 list, so you cannot start it by accident during a round.
3. Read what changed, save the template and open it again.

It needs File > Options > Trust Center > Macro Settings > Trust access to the VBA project object model. Edits you made to the VBA or the kit in the template itself are replaced, so make changes in the files here.

## Publishing a release

1. On main, with nothing uncommitted, build the template with `tools/build_template.ps1`. Publish that file as it is: Excel stores the folder of the last save in the workbook, so a copy saved elsewhere can give away your user name.
2. Run `py tools/check_template.py`. It must say ok.
3. `gh release create v0.11 "template/MEWC PiE Template.xlsm" --title "..." --notes "..."`

Case files belong to their authors and are not in this repo.

## Acknowledgements
Thank you to the MS Excel World Championship / Excel esports community members who
shared code, helped, and inspired this library:

- **Jasper van Merle** — for proving Python in Excel could be competitive in MEWC, and for: [Blog post](https://techcommunity.microsoft.com/blog/microsoft365insiderblog/6-python-in-excel-techniques-worth-stealing-from-an-excel-champion/4552793) · [Podcast 1](https://www.youtube.com/watch?v=NLto6alAlAs&t) · [Podcast 2](https://www.youtube.com/watch?v=O7s3bOszJyY&t)
- **Diarmuid Early** — [YouTube](https://www.youtube.com/@DimEarly) · [Lambda video](https://www.youtube.com/watch?v=257yIalp5DU)
- **Hayden Wiseman** — [YouTube](https://www.youtube.com/@ExcelFinance-j2p)
- **Brittany Deaton** — [Lambda video](https://www.youtube.com/watch?v=UEtRNvZDCD8)
- **Lorenzo Foti** — [YouTube](https://www.youtube.com/@LorenzoFoti)
- **Jeremy Freelove** — [YouTube](https://www.youtube.com/@ExcelGladiator-365)
- **Julian Poeltl** — [YouTube](https://www.youtube.com/@excelwithExcel-xlsx)
- **Bo Rydobon** — [YouTube](https://www.youtube.com/@ExcelWizard/videos)
- **Juan José Cifuentes** — [YouTube](https://www.youtube.com/@excelmanchile)
- **Coby Dombowsky**
- …and anyone else I forgot!

### About Excel esports
- <https://excel-esports.com/>
- [The New York Times — Microsoft Excel World Championships](https://www.nytimes.com/2025/01/20/us/microsoft-excel-world-championships.html)
- [The Wall Street Journal — Microsoft World Excel Championships](https://www.wsj.com/tech/microsoft-world-excel-championships-las-vegas-448c5f0b)

## License

[MIT](LICENSE)
