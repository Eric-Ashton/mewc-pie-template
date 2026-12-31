# PiE template: requirements

Eric Ashton · started Dec 15, 2026. This is a working document: it changes with the code, in the same commit, and Git holds its history. Nothing in it is final.

> **Note: This template does not use AI - while AI helps prepare the template ahead of time, during the competition itself there are no AI API calls nor any other use of AI models.**
>
> The requirements behind this are AI-1 to AI-3, under [No AI](#no-ai).

## Status

| Part | State |
|---|---|
| Writing Python cells from VBA (PY-1, PY-5) | Done and tested in Excel: `vba/python_cells.bas` |
| Python kit (KIT requirements) | Done: `kit/`, with tests, a [user guide](docs/python-kit-user-guide.md) and a class diagram, `docs/python-kit-diagram.html` |
| Setup steps that follow fixed rules: import, row labels, level cells, bonus block, AG, Hints | Done: `vba/setup_workbook_subs.bas` and `vba/level_cells.bas`. Run on all 79 practice cases ([results](#acceptance)), in both layouts: everything on the Case sheet, or the levels on sheets of their own |
| [Detection rules](#detection-rules): finding, typing, naming and loading every table and map | Done: `vba/find_blocks.bas` and `vba/block_code.bas`. On the 270 classified tables and maps, 262 load usable ([what it gets wrong](docs/detection-misses.md)) |
| [Colours](#colours): reading colour keys, and a fill copy of every map whose fills say something its values do not | Done: `vba/colour_maps.bas`. 71 of the 85 maps and sets of maps in the practice cases have a fill twin, 25 of them with words from a colour key. 9 have no value in any cell and are loaded as fills only |
| [DebugPython](#debug-copies), on Ctrl+Shift+Q | Done: `vba/debug_python.bas` and `kit/10_debug.py` |
| The MEWC PiE tab of the ribbon, with a button for every Python cell Setup writes and for the template's own sheets (MAC-9), and large buttons for Debug, Setup, the kit diagram, Reset Python Runtime and the Python Editor (MAC-10) | Done but for a look in a visible Excel (T-39, T-42): `ribbon/customUI14.xml`, `vba/jump_buttons.bas` and the names Setup writes in `vba/level_cells.bas` |
| Symbols at the start of every line a debug copy prints, a values line under every typed line, and the expected answer next to an example's answer (MAC-1, LVL-4) | Done: `vba/debug_python.bas`, `vba/level_cells.bas`, `kit/10_debug.py`, `kit/08_run.py` |
| Feedback from solving all 79 practice cases (v0.10): colours only in `<map>_fill`, `<map>_legend` names, sets named after their sheets, the `Values:` line, where a level's inputs end, the game number and the fills of the inputs as arguments, checks where a case has none, `XRng` from one address and `counts` | Done: `vba/colour_maps.bas`, `vba/block_code.bas`, `vba/level_cells.bas`, `vba/find_blocks.bas`, `kit/03_address.py`, `kit/05_map.py`, `kit/09_extras.py` |
| [Guess-and-check](docs/guess-and-check.md), from a cell on the Case sheet | Done: `vba/guess_and_check.bas` and `vba/gc_buttons.bas` |
| Level data table, for solving a level with one Excel formula | Done: `vba/table_maker.bas` |
| Number words and primes for 1 to 10,000, as the hidden sheet `_nums` (MAC-7) | Done: `vba/number_sheet.bas`, checked against `tools/nums_reference.py` |
| The EFL template's utility macros and worksheet functions (MAC-8) | Done: `vba/utility_subs.bas` and `vba/utility_functions.bas`, copied from mewc-lambdas |
| Sync module, which brings the template up to date with the repo | Done: `vba/sync_template_from_repo.bas` |
| Publishing the template workbook as a GitHub release | Done: [v0.10](https://github.com/Eric-Ashton/mewc-pie-template/releases/tag/v0.10), Dec 31, 2026 ([v0.9](https://github.com/Eric-Ashton/mewc-pie-template/releases/tag/v0.9) was Dec 29, [v0.8](https://github.com/Eric-Ashton/mewc-pie-template/releases/tag/v0.8) was Dec 29 too, [v0.7](https://github.com/Eric-Ashton/mewc-pie-template/releases/tag/v0.7) was Dec 27, [v0.6](https://github.com/Eric-Ashton/mewc-pie-template/releases/tag/v0.6) was Dec 26, [v0.5](https://github.com/Eric-Ashton/mewc-pie-template/releases/tag/v0.5) and [v0.4](https://github.com/Eric-Ashton/mewc-pie-template/releases/tag/v0.4) were Dec 24, [v0.3](https://github.com/Eric-Ashton/mewc-pie-template/releases/tag/v0.3) Dec 18, [v0.2](https://github.com/Eric-Ashton/mewc-pie-template/releases/tag/v0.2) Dec 17 and [v0.1](https://github.com/Eric-Ashton/mewc-pie-template/releases/tag/v0.1) Dec 16). `tools/check_template.py` checks the file first (REL-1 to REL-3) |

## Overview

The setup is one VBA run that turns a case workbook into a "template ready to solve" file at the start of a round, with no AI tool involved. It keeps the EFL template's Prep inputs, import, row classification, AG sheet and Hints sheet. It replaces the level tabs with Python skeleton cells on the Case sheet, and it adds a pass that finds and names every table and map so the setup cell can load them.

The setup runs once, with no second pass and no question except whether to overwrite an existing file. It makes its best guess at every table, map and level, and that guess is the starting point. Whatever it gets wrong is fixed afterwards in Python: delete the lines you do not like in the yellow cell and write your own.

## Purpose and scope

The measure of success is time. After the run, the first thing you type should be the body of `def l1`, with every table and map already loaded under a readable name.

| In scope | Out of scope |
|---|---|
| Prep inputs, validation, backup and Save As, as the EFL template does them today | Solving anything, or choosing how to solve it |
| Importing the case sheets and classifying each row of the Case sheet | Level tabs `_L1` to `_L7` and their alignment and links. The PiE template has none |
| Classifying every data block on every sheet as a table, lookup, map or something to ignore | The Python kit's code. It has its own requirements (KIT), and the setup only checks that it is on Prep |
| Colour work: reading legends, and making copies of maps whose meaning is in the fills | The LAMBDA library. The PiE template carries none |
| Writing the Python cells: the setup cell, a skeleton per level and a placeholder per bonus | A second pass. The setup is not re-run, and it has no settings for correcting its guesses |
| The bonus block at the bottom of the Case sheet, the AG sheet and the Hints sheet | Building DebugPython, guess-and-check and the level data table. The template must have them (MAC requirements), but they are not part of the setup run |
| An error log and stage timings, as today |  |

Python cells are written with `Range.Formula2 = "=PY(""code"", 1)"`, with line feeds for line breaks and 0 or 1 for the return type. Microsoft documents the same form for add-ins (PY function), and it is tested at full size in Excel (PY-1).

## Inputs and outputs

The three inputs sit on Prep where your PiE Prep sheet has them: C1 is the directory, C2 the case file name and C3 the model (output) file name. Their labels are in A1 to A3, and each input cell is merged across C to O. The EFL template keeps the same three inputs in B1 to B3.

The setup must give the same result for all three kinds of case file. The table shows how they differ in the Axel the Elf folder, which holds one of each.

| Kind of file | Answers sheet | Column F on the Case sheet | What the setup does differently |
|---|---|---|---|
| Case and answers | Visible | Check formulas, `=IF(ISBLANK(E58),0,IF(E58=Answers!E58,1,-1))` | Nothing. The Answers sheet is classified as Ignore |
| Hidden feedback | Hidden | The same check formulas | Nothing. The setup never reads the answers, so hidden is the same as visible |
| Case only, or web practice | Missing, or hidden with no checks | Empty | Leaves the check cells empty. AG and the bonus check copies then show nothing, without errors |

The output is one workbook, saved under the C3 name in the C1 directory.

| Sheet | Content after setup |
|---|---|
| Prep | Your inputs, the Setup button, the reference tables and the Python kit from A36 down |
| Case | The author's sheet, plus one yellow setup cell, one Python skeleton cell per level, and the bonus block copied to the bottom |
| AG | One row per game across all levels, as in the EFL template |
| Hints | The hint tracker, as in the EFL template |
| The author's data sheets | Untouched, in their original order |
| One copy per colour map | `<sheet> fills`, for every map whose fills say something its values do not. It sits after its original (COL-3). Until v0.9 a map that was nearly all colour got `<sheet> values` instead |
| _nums | Hidden. Number words and primes for 1 to 10,000, as plain values. It comes with the template (MAC-7) |
| ErrorLog | Hidden. Errors, uncertain blocks and stage timings |
| _blocks | Hidden, and the last tab. A record of what the setup found: one row per block, then the colour legend. It is there for debugging and stays out of the way while solving |

The tabs end up in the order of this table. Prep is first because Python cells run sheet by sheet in tab order, and the kit has to run before the Case sheet.

Two things can change this picture, and Setup finds both by itself:

- **A case sheet with one of these names.** The case keeps its sheet, and the template's sheet gets an underscore in front: `_Hints`, `_Prep`, `__nums` (NAME-1 to NAME-3).
- **Levels on sheets of their own.** In the cases of Excel Esports Brasil the Case sheet has only the instructions and a score table. Each level has its own sheet, and so have the bonuses. The Python then goes on those sheets, and the bonus sheet moves to stand after the last level ([Levels on sheets of their own](#levels-on-sheets-of-their-own)).

## Run sequence

The run follows the order of `setup_workbook` in `setup_workbook_subs.bas`. Seven of its stages carry over, one is replaced, five are new and three subs are dropped. As today, every stage after the import is best-effort: a stage that fails logs its error and the run goes on, because a partly built template beats none.

| Step | Stage | EFL sub today | In the PiE setup |
|---|---|---|---|
| 1 | Check the three Prep inputs before anything is saved | `case_inputs_valid` | Reused, plus a check of the model file name |
| 2 | Save the template, back up any existing model file, Save As, open the case read-only, copy its sheets in | `import_case` | Reused, including its question before overwriting. New in v0.5: the template's own sheets make way first for case sheets of the same name (NAME requirements) |
| 3 | Pin the Normal style and restore column widths | `set_normal_style` | Reused |
| 4 | Label every row of the Case sheet: instructions, level header, example, question, bonus | `classify_rows` | Reused. Its labels drive steps 8 to 11. New in v0.5: `classify_case` runs it on the Case sheet and, when that has no levels, on each sheet that holds a level or the bonuses (SPLIT requirements) |
| 5 | Find and classify every data block on every sheet | None | New (DATA requirements) |
| 6 | Read colour keys and build copies of colour maps | None | New (COL requirements) |
| 7 | Place the Python kit on Prep | None | New (PY-2). The kit travels with the template, so this is a check, not a build |
| 8 | Write the yellow setup cell | None | New (SET requirements) |
| 9 | Write one skeleton cell per level, and the row indexes above the headers of a level that is read as rows | `create_level_worksheets`, `align_level_worksheets` | Replaced (LVL requirements). The indexes are new in v0.6 (LVL-11) |
| 10 | Copy the bonus block to the bottom, link it, add placeholders and check copies, and cut the Current Score ranges back | None | New (BON requirements) |
| 11 | Build AG | `create_all_games_worksheet` | Reused, reading from the Case sheet only |
| 12 | Build Hints | `create_hints_sheet` | Reused |
| 13 | Order the tabs, write timings, hide ErrorLog and _blocks, land on the Case instructions | `order_worksheets`, `WriteTimingLog`, `show_case_instructions` | Reused |

Dropped: `create_level_worksheets`, `align_level_worksheets` and `create_internal_links`, which exist only to serve the level tabs.

## Requirements

### No AI

| ID | Requirement | Priority |
|---|---|---|
| AI-1 | Nothing in the template calls an AI model: no API call, no Copilot function or add-in, no prompt. The VBA and the kit are fixed rules written beforehand, and the same file always gives the same result | Must |
| AI-2 | The VBA makes no web request and starts no other program, with one exception: the Python Kit Diagram button opens a page in the browser (MAC-10). That page is a file the workbook writes from its own copy of the kit diagram, and the copy has no link to the web, so the browser fetches nothing. Setup works on the computer alone. The only code that runs elsewhere is the Python in the cells, which Excel sends to Microsoft's Python service, as it does for every workbook with Python in it | Must |
| AI-3 | `tools/no_ai_check.py` checks AI-1 and AI-2 on every push. It holds a list of the Windows objects and Python modules that may be used, so anything new fails until it is added by hand. It also refuses Excel's online functions (`TRANSLATE`, `DETECTLANGUAGE`, `STOCKHISTORY`, `IMAGE`, `RTD`) in a formula the VBA writes. One module is excepted in one thing: `jump_buttons` may create `Shell.Application`, which opens the kit diagram's file (AI-2). `tests/test_ribbon.py` checks that the page the workbook holds has no link to the web | Must |

### How to read the rest

Each requirement has an ID so it can be ticked off in testing. "Must" means the template is not usable without it. The rules behind the DATA group are in [Detection rules](#detection-rules), and the exact text of every generated cell in [Generated code](#generated-code).

### Python cells

| ID | Requirement | Priority |
|---|---|---|
| PY-1 | Python cells are written through `Range.Formula2` as `=PY("code", type)`. **Tested in Excel on Dec 15, 2026:** code of 8,000 characters, double quotes, percent signs and emoji all calculate, and `Formula2` reads the same code back | Must |
| PY-2 | The kit cells sit on Prep from A36 down, one per file in `kit/` in name order, and return Python objects. The setup checks they are present and that Prep is the first tab, because Python cells run sheet by sheet in tab order | Must |
| PY-3 | No formula exceeds 8,192 characters, counted after its double quotes are doubled. Kit cells stop at 7,500 to leave room for edits (`tools/kit_check.py`), and a setup cell that would pass 7,500 goes on in the next cell to the right (the row below holds the Level 1 title). Python cells run left to right and then down, so it is still ready before Level 1. The longest setup cell of the 77 cases is under 4,000 characters | Must |
| PY-4 | Level and bonus cells return Excel values. The setup cell returns a Python object | Must |
| PY-5 | Every Python cell is written by one helper, `write_python_cell` in `vba/python_cells.bas`. It takes plain Python text with ordinary double quotes, doubles them, wraps the text in `=PY("...",type)` and assigns it to `Formula2`. No other code writes a Python cell | Must |

### Python kit

| ID | Requirement | Priority |
|---|---|---|
| KIT-1 | The kit is kept as text, one `.py` file per Prep cell in `kit/`. The files are the source and the workbook is a copy of them. `load_kit` writes them to Prep | Must |
| KIT-2 | One failing game never costs the others. `@xrun` gives a failed game the answer "ERR", prints what failed and carries on. The line it prints, `⛔ l4(arguments) failed: ErrorName: message`, starts with a no-entry sign (since v0.9) and shows at most 80 characters of the arguments and 300 of the message, so a long argument never hides the error (since v0.8; before, the whole line was cut at 300). An error inside another level's function passes up to the level being solved | Must |
| KIT-3 | One slow game never costs the others. Excel stops a cell after 30 seconds and the whole level is lost, so `@xrun` lets one game use at most a quarter of what is left of 25 seconds | Must |
| KIT-4 | `xround` rounds to 15 significant digits first, then to the places asked for with halves away from zero, so it agrees with Excel where Python's floats do not. Text, blanks, TRUE and FALSE pass through unchanged. An `XAd` or `XRng` comes back as its text, `B3` (since v0.7): every answer goes through `xround`, and Excel would spill an `XAd` as two numbers, its row and its column, so 20 answers would fill 20 rows by 2 columns | Must |
| KIT-5 | Every public name in the kit starts with x or X, so a solve can use ordinary names freely. A solve that names a variable `time` must not break `@xrun` | Must |
| KIT-6 | A change to the kit passes its tests and gives the same answers on the solved practice files (`tools/replay_solves.py`) | Must |
| KIT-7 | A debug copy never changes an answer. `xdebug` lets it work on copies of every variable and puts the originals back when it is done. It also stops the copy after 500 prints (`XPRINTS`) and shortens a value of 2,000 characters or more. A helper that prints more than 100 times in a row goes quiet until the level function prints again, so that a busy helper does not use up the prints. In the copy of a bonus, `xdebug(globals(), True)`, the cell itself is the level and every function in it counts as a helper (since v0.8). The print it gives has three more forms, which the copies use to start a line with its symbol (since v0.9): `print.t` for a line as typed (👤), `print.v` for a line with its values (💻) and `print.f` for a turn of a `for` loop (🔁). They count as prints of the function they stand in | Must |
| KIT-8 | The first kit cell turns on pandas copy-on-write, where the pandas version is below 3 (pandas 3 always works this way). A piece of a table is then its own table, so a level cannot change a table that later levels share by writing to a slice of it. The price: writing into `xl(...).values` of a table of one type stops with "assignment destination is read-only"; `XMap` and `.values.copy()` are the ways to write | Must |
| KIT-9 | `XALT` holds every arrow, triangle and pointing hand of the EFL template's Prep sheet that means one of the eight directions: 304 symbols with the ones the kit had. The 40 with no single direction (two-way, up-down, turning and the two diagonal pairs) are left out, and `↔` and `↕` stay mirror marks for `XMap.flip`. Against the EFL sheet, `↽` is left (it stood under right) and `⟀`, which is no arrow, is gone. A symbol followed by a text or emoji variation mark counts as the symbol | Must |
| KIT-10 | [docs/python-kit-user-guide.md](docs/python-kit-user-guide.md) explains every public name of the kit with examples, and changes in the same commit as the kit. `tools/guide_check.py` runs every example and fails when a result differs or a kit name is missing; the tests run it on every push | Must |
| KIT-11 | `xdie` turns a die face, `⚀` to `⚅`, into its number with `ord(face) - 9855`, and a number from 1 to 6 into its die face. Anything else is an error, so a wrong cell shows as "ERR" and not as a wrong number | Should |
| KIT-12 | `XMap.table(blanks=False, **layers)` gives the map as a DataFrame with one row per cell and the columns `ad`, `row`, `col` and `value`. `ad` is the address as text, because pandas shows an `XAd` as `(4, 6)`. A map passed by name becomes one more column of that name, lined up by address; plain values of the map's size are taken as a map in the same place. Blank cells are left out, by the same test as `.cells()`, unless `blanks=True`; they are left out before the table is made, so a column of whole numbers stays whole. `.cells()` stays as it is: `find`, `groups` and the solved practice files use its pairs | Should |
| KIT-13 | [docs/python-kit-diagram.html](docs/python-kit-diagram.html) shows the kit as a class diagram on one page: a box for each class with how to make one, its data, and a block for each method; a box for each function; and the ready-made values. Each block and box gives the data types of the arguments and of the result, and an example with the result the kit gives. `tools/kit_diagram.py` builds the page and changes in the same commit as the kit. Its check fails when a signature shown is not the kit's, an argument has no row, a function, method or other kit name is missing, or the page is not the one the tool builds now; the tests run it on every push. The page is dark for every viewer. GitHub shows only its source, so it is opened in a browser from a copy of the repo | Should |
| KIT-14 | `XRng` takes one address as a range of one cell, in each spelling an address has: `XRng("C3")`, `XRng(XAd("C3"))` and `XRng((3, 3))` all give `C3:C3` (since v0.10; the last two were an error). Two corners, four numbers and the text of a range work as before | Should |
| KIT-15 | `XMap.counts()` gives each different value of a map with the number of cells that hold it, most common first and blanks left out, as a list of pairs: `[('Grass', 581), ('Rock', 334)]`. `xcounts(*things)` does the same for any mix of maps, tables and lists, and for a dictionary of maps, so it counts across a set of sheets. `xflat` takes a dictionary as its values (since v0.10) | Should |
| KIT-16 | The kit leaves the hidden character U+FE0F in the symbols of a map. The same symbols often stand in a level's inputs and in a legend, which `xl()` gives as they are, so a map without the character would no longer match the rest of the workbook. Setup prints a note under such a map (see [Generated code](#generated-code)), and the guide shows how to compare | Should |

### Prep and files

| ID | Requirement | Priority |
|---|---|---|
| PREP-1 | The three inputs are in C1 to C3 | Must |
| PREP-2 | The inputs are checked before anything else. The folder and case file checks and their messages come from `case_inputs_valid`. The model file name check is new: the name is filled in, is a valid file name ending in .xlsm, and is not the case file or the template itself. Any failure stops the run with a message, and the workbook is left exactly as it was: nothing saved and nothing half built | Must |
| PREP-3 | If the model file already exists, the setup asks before overwriting it. Yes backs it up first. No stops the run with nothing saved or changed. Otherwise the template itself is saved first, as the EFL setup does, so C1 to C3 are still filled in when you open it to run again. If it cannot be saved, because it is read-only, the run goes on and ErrorLog says so. The author's case file is opened read-only and never saved | Must |
| PREP-4 | The finished workbook contains no LAMBDA: no Lamb sheet, no defined name holding a LAMBDA, and no formula written by the setup that calls one. A LAMBDA the case author defined stays, because the author's own sheets use it (Powerlifting and The World Calendar have one) | Must |
| PREP-5 | Prep has one button, Setup, which runs the whole sequence once. It is the form-control button already on your PiE Prep sheet, over P1 to S3. It is the only button in the template outside the guess-and-check sheets | Must |
| PREP-6 | The model file is saved with calculation set to automatic, so it opens that way the next time. Decided Dec 15, 2026, knowing that Partial mode runs only the edited cell ([What Excel does](#what-excel-does)): automatic always shows the effect of an edit on every level | Must |
| PREP-7 | The setup asks nothing except the overwrite question (PREP-3), and has no settings beyond the three inputs. If no sheet has a name it knows, it takes the one with the most rows and says so in ErrorLog. Excel's own questions are off too: Ironman links to a workbook that is not there, and Excel stops to ask for it | Must |

### Case sheet

| ID | Requirement | Priority |
|---|---|---|
| CASE-1 | `classify_rows` gives the same labels as today, including its handling of other languages, merged cells, error cells and protected sheets | Must |
| CASE-2 | For each level the setup records the header row, the example row, the first and last game row, the input columns, and the columns for points (D), answer (E) and check (F) | Must |
| CASE-3 | Input columns run from G over the columns used in the level's game rows. LVL-12 says where they end. Their header texts are kept for naming | Must |
| CASE-4 | A level whose inputs start to the right of G is read column by column, in the zip form when there are several. A level with no inputs at all gets the game number | Should |
| CASE-5 | The Current Score formula stops at the last game row of the last level. The setup finds the formula under the "Current Score" label and checks every range in it. A range that runs further down, or that names a whole column, is cut to end at that row. Without this the bonus block copied to the bottom is counted a second time. Axel the Elf has such a formula, `=SUMPRODUCT(--(F:F=1),D:D)` | Must |
| CASE-6 | The imported sheets are calculated before they are read. Several Web Practice files number their games with formulas that have no stored result, and those games read as blank otherwise | Must |
| CASE-7 | A case with an Answers sheet and no checks in column F gets them written (since v0.10), so that it scores like any other case. Per level with nothing in F on its game rows, each game row gets a check when the Answers sheet has the same game number in column B of the same row, and an answer in E. The pattern is the example row's own check when that one refers to the Answers sheet, so answers are compared the way the author meant, as in `=IF(ISBLANK(E59),0,IF(EXACT(E59,Answers!E59),1,-1))`. Otherwise it is the usual `=IF(ISBLANK(E59),0,IF(E59=Answers!E59,1,-1))`, which the bonus rows get too. ErrorLog says how many were written. Nothing is written in a case without an Answers sheet, with the levels on sheets of their own, or for a level that has any check already | Should |

### Sheet names

Added in v0.5. No practice case has a sheet named like one of the template's, so this is tested on a made-up case (T-27).

| ID | Requirement | Priority |
|---|---|---|
| NAME-1 | Before the case's sheets are copied in, Setup compares their names with the template's own: Prep, AG, Hints, ErrorLog, `_nums`, `_blocks` and its working copy `case copy`. Capitals do not count, as in Excel | Must |
| NAME-2 | Where a name is taken, the case's sheet keeps it and the template's sheet gets an underscore in front: `_Hints`. If the case has that name too, it gets one more. ErrorLog names each sheet that was renamed. The case's sheet is never renamed, deleted or overwritten, so the author's formulas that point at it still work | Must |
| NAME-3 | Everything Setup writes uses the new name: the tab order, the line that loads the number sheet (`xl("__nums!...")`), and the log. Of the sheets whose names differ only in the underscores in front, the template's is the one with the most. The macros find it by that rule when the workbook is opened again later | Must |

### Levels on sheets of their own

Added in v0.5 for Pick-A-Word and Ancient Scripts, the first two cases of Excel Esports Brasil in the practice set. Their sheets are `Challenge` (title, instructions, and a score table that names the other sheets), the data sheets, `B1-B5` with the five bonuses, `L1` to `L7` with one level each, and `Answers`.

| ID | Requirement | Priority |
|---|---|---|
| SPLIT-1 | Setup works out the layout from what is on the sheets, and asks nothing. If the Case sheet has a level table, it is the usual layout. If it has none, Setup looks at every other visible sheet but the answers for a question table: a header row with a points and an answer column, and under it a game with a number and points, or a bonus with points. Finding levels that way makes it this layout. Tab names decide nothing, because cases of the usual layout have data sheets named L1 or Level 4 | Must |
| SPLIT-2 | The level sheets are taken in the order of the level number in their column C, when each sheet has one and no two have the same. Otherwise they are taken in tab order and numbered from 1 | Must |
| SPLIT-3 | Each level's cell is written on that level's own sheet, in column E on its first game row, exactly as LVL-1 to LVL-10 say. `xl()` references to cells on the same sheet carry no sheet name | Must |
| SPLIT-4 | The yellow setup cell goes on the sheet of Level 1, placed by the usual rule (SET-1): the nearest free row above the level's table, which is B2 in both practice cases. Tables on the Case sheet are loaded there with their sheet name, as in `xl("Case!$C$14:$E$18")`. The score table that lists the sheets is not loaded | Must |
| SPLIT-5 | The bonuses are not copied. Each bonus answer cell on the bonus sheet becomes a Python cell holding `#Bonus 1`, and the sheet is moved to stand right after the sheet of the last level, so its Python runs after every level's. The other tabs keep the author's order | Must |
| SPLIT-6 | AG lists the games of every level sheet, each with its answer looked up on its own sheet. Hints reads the Case sheet as before, and is empty when the case has no hint lines there | Must |
| SPLIT-7 | The score formulas are left alone: nothing is copied, so nothing can be counted twice (CASE-5 does not apply). A level table found on a data sheet of a usual case does not turn it into this layout, because the Case sheet is looked at first | Must |
| SPLIT-8 | ErrorLog says that the levels are on sheets of their own, and names the level sheets and the bonus sheet | Should |

### Data blocks

| ID | Requirement | Priority |
|---|---|---|
| DATA-1 | Every visible sheet except Prep, AG, Hints, ErrorLog, _blocks and any Answers sheet is scanned and split into blocks separated by blank rows and columns | Must |
| DATA-2 | Each block gets one of the types in Case Data Types v03: Record table, Lookup, Cross-tab, List, Text, Table collection, Map, Map collection, Example or Ignore. Two types are new: a Value collection, one cell that stands under the same label on every sheet of a set, and a Long text, a story of 500 characters or more in one cell of a data sheet | Must |
| DATA-3 | Each block gets a scope: whole case, intro (on the Case sheet above the Questions heading), or in-line in Level n when it sits on the Case sheet between the previous level's last game and this level's | Must |
| DATA-4 | The result is written to a hidden sheet named _blocks, the last tab, one row per block: sheet, range, type, scope, variable name, the cell that loads it, attributes, where the name came from and a confidence flag. Under it sits the colour legend: map, fill, what was written in the copy, and the number of cells, with at most 40 fills per map. The levels come first. Their rows have no variable name, because no variable holds a whole level table: a level is reached through its function and its games list, and answers across levels are read from AG. The sheet is a record for reading and for testing the VBA | Must |
| DATA-5 | A sheet is read in two calls, never cell by cell: `Range.Value` for the values and `Range.Value(11)`, the same range as XML, for fills, bold, merged cells and column widths. The scan of the largest practice case takes 1.4 seconds | Must |
| DATA-6 | The rules look at the shape of the data and never at the subject of a case: no rule names a case, a sport or a kind of data. The only words they know are those the cases share, such as example, guide, points, answer, difficulty and level. They are tested on cases that were not used to make them, and on made-up layouts (T-20) | Must |

### Colour

| ID | Requirement | Priority |
|---|---|---|
| COL-1 | Each map is marked as a fill map (values in fewer than 5% of its cells) or a value map, with its number of distinct fills | Must |
| COL-2 | Colour keys are found: small blocks whose key cells carry fills that also occur in a map | Must |
| COL-3 | Colours go in one place, the fill copy (since v0.10). Each map whose fills say something its values do not gets a copy of its whole sheet, named `<sheet> fills` and placed after it. Every filled map cell holds the meaning of its fill from the colour key there, and when no key names the fill, the fill's hex code as text with a leading #, such as `#156082`. Every other map cell is empty. Addresses match the original, and the fills stay. Until v0.9 a map with values in fewer than 5% of its cells got a `<sheet> values` copy instead, with the words or hex codes written into its blank cells, so colours and cell text were mixed in one map | Must |
| COL-4 | The values of a map are always loaded from its own sheet, as cell text only. Its fills are loaded from the copy as a second map, named with the map's whole name and `_fill`: `s4_hopscotch_fill` for `s4_hopscotch`, never cut to 15 characters. A map in which no cell holds a value is loaded only as `<name>_fill` | Must |
| COL-5 | There is no fill copy when every value always has the same fill and every fill the same value, because the fills then say nothing new. A set of maps with values that would need more than 12 extra sheets gets none either, and _blocks says so. A set that is all colour gets its copies whatever their number, because nothing else of it can be read | Should |
| COL-6 | Fills are read as displayed, so conditional formatting counts. Colour scales, data bars and icons do not, because they only repeat the value. Font colour is not read | Should |
| COL-7 | A lookup whose key cells hold only a fill gets the hex codes as its keys, when its sheet has a copy, and is loaded from there | Should |
| COL-8 | The fills of a level's own input cells are read as well, when a colour key names them (LVL-14) | Should |

### Setup cell

| ID | Requirement | Priority |
|---|---|---|
| SET-1 | The setup cell goes in column B, in the blank row under the "Questions" label and above Level 1, with a yellow fill. This is where the practice files have it. The label is the last short text between the bonuses and Level 1 that starts with "Quest" and has no number in it, or else the first text under the bonuses. If there is none, or no blank row under it, the cell goes in the nearest blank row above Level 1. It is always written, because without it no table is loaded | Must |
| SET-2 | It holds one group of lines per block whose scope is whole case or intro and whose type is Record table, Lookup, Cross-tab, List, Text, Table collection, Map or Map collection. Blocks come in tab order | Must |
| SET-3 | Each group ends with a `print` naming the kind, the variable and its headers, keys or shape, as the practice files do | Must |
| SET-4 | Maps are written as `XMap(xl(range), "first cell")`, and map collections as a dict of them. A table collection is a dict of tables | Must |
| SET-5 | Example and Ignore blocks produce no code. They appear only on the _blocks sheet | Must |
| SET-6 | Variable names follow the naming rules: 6 to 12 characters as the aim, up to 15 sooner than under 6 and never more than 15, whole words, and a numeral on a duplicate (`matches_2`). They never equal a level's argument name, which the level cell sets as a variable; such a table gets `_table` or `_map` added. They never equal a Python keyword or built-in, a kit name, `l1` to `l9`, or a `games` or `ans` name | Must |

### Level skeletons

| ID | Requirement | Priority |
|---|---|---|
| LVL-1 | Each level gets one Python cell in column E on its first game row, so the answers spill down the level's answer cells | Must |
| LVL-2 | The cell starts with `#Level n` and the heading `#Setup`, under which any in-line tables are loaded (LVL-9). The heading is there in every level, as the place for what the level needs before its function | Must |
| LVL-3 | A level with one to three input columns gets one named argument per column, named from the column header by the naming rules (SET-6): all the words of the header when they fit in 20 characters, without "of", "the" and the like, and otherwise the leading words that leave room for the last one, because the last word says what the thing is: "Player Number List" gives `player_number_list` and "Training Dummy Move List" gives `training_dummy_list`. Until v0.9 the name was the leading words that fit in 15 characters, which made that column `player_number`. Tables and maps keep the 15 characters of SET-6. A word Python needs is swapped, so Time gives `clock` and Row gives `row_n`. A level with four or more gets a single argument for the whole row, `ldata` for "level data" (since v0.8; it was `row` before) | Must |
| LVL-4 | Under a blank line come the heading `#Solve`, then `@xrun`, `def ln(...):` and an empty `return`. Under another blank line stands the heading of the example, which carries the number of the level: `#Example5 (unrounded)` in Level 5. Then come the lines that read the example row into the example variables, the line `expected = xl("$E$213")`, which reads the answer the case gives for the example from the Answer column of its row, and `print(f"\U0001F3C1 Example5 Answer: {l5(game)} (expected {expected})")`. It prints `🏁 Example5 Answer: 0.16 (expected 7)`: a flag and not a tick, because the line shows whatever the function returns, right or wrong (since v0.9). The symbol is written as a Python escape code, so the VBA stays plain text. When the Answer cell of the example row is empty, and when the first game stands in for a missing example, there is no `expected` line and no bracket. The function and the example print do not round: the unrounded value is needed by later levels, and it is what the worked example in the instructions shows. Until v0.4 every level said `#Example1` | Must |
| LVL-5 | The cell ends, under a blank line, with the heading `#Other Games`, then `gamesN = ...`, `ansN = [...]` and `ansN`, the list of answers (`picksN` until v0.2), with every answer wrapped in `xround`. The default is no decimals; a level that needs some is changed by hand, as in `xround(l1(x), 2)`. Until v0.3 the example lines stood above the function and the cell had no headings | Must |
| LVL-6 | `gamesN` is a column read with `[0]` for one input column and `.values` for several | Must |
| LVL-7 | A level with several example rows gets one such section for each row, with a letter after the level number: `#Example3a (unrounded)`, `#Example3b (unrounded)`, each with its own reads and its own print. A level with no example row uses its first game row as the example, under a heading with that game's number, such as `#Game21 (unrounded)`, printed as "Game21 Answer". Until v0.4 several rows were read together as `examplesN` and printed as one list | Must |
| LVL-8 | The level's answer cells are emptied before the cell is written, and ErrorLog says so if they held anything, so the spill cannot be blocked | Must |
| LVL-9 | A block whose scope is in-line in Level n is loaded in that level's cell, under its `#Setup` heading and above the function, with the same lines and `print` it would have had in the setup cell | Must |
| LVL-10 | Every `xl()` that Setup writes, in the level cells and in the setup cell, is an absolute reference such as `xl("$I$59:$I$78")`. A cell that is copied to another place then still reads the same cells, and Excel still moves the reference when rows or columns are inserted. The address given to `XMap` as the map's first cell stays plain | Must |
| LVL-11 | A level that gets the single `ldata` argument (LVL-3) also gets its positions written on its sheet, in the row right above the level's headers: 0 over the first column the cell reads, and one more for every column up to the last, blank columns included. The number over a header is then the index to use, as in `ldata[2]`. The cells are light green (RGB 146, 208, 80) with black bold text, centred, with a thin border, so they show as made by the template. No row is added and nothing is written over: a cell that holds a value or a formula, is part of a merged cell or lies in a spill is skipped, and so is the whole row when it is a row of a table (a header, an example, a game or a bonus). A title the author put in that row, such as "Cards in Hand" over the first of twelve columns, therefore keeps its cell and that column gets no number; where the title is wider than its column, the number in the next cell cuts it short on screen. A level with named arguments gets no such row | Must |
| LVL-12 | Where the inputs end (since v0.10). They run from G over the columns that hold something in the level's game rows, and end at a gap of more than two empty columns, unless the next column in use has a header of its own: "Number" in column M, after three blank columns, is still an input. What stands beside the table is left out: everything from the first column right of G that has a cell merged over several rows among the example and game rows, which is a picture or a box, and a column without a header that holds a sentence in one or two of the games and in no example, which is a remark. _blocks says what was left out. A column without a header that most games use is still an input, so the rule is not "stop at the last header": that would cut real inputs in the levels where the author gave only the first column a header | Must |
| LVL-13 | The game number is passed too when the game is a key into the data (since v0.10): a loaded table with a header row, on a sheet without questions, has a column with the same header as column B of the level table, such as "Game #". Every level of the case then gets it as its first argument, named from that header: `def l7(game, player_number_list, number)`. The example reads `game = xl("$B$294")`, and the games are read column by column and zipped: `games7 = list(zip(xl("$B$296:$B$315")[0], xl("$I$296:$I$315")[0], xl("$M$296:$M$315")[0]))` with `ans7 = [xround(l7(g,x,y)) for g,x,y in games7]`. A level read as rows gets `list(zip(xl(...)[0], xl(...).values))` and `for g,x in`. Not in a case with the levels on sheets of their own | Should |
| LVL-14 | Fills on a level's input cells are read when they say something the values do not and a colour key names them (since v0.10): the fills differ within a column, they are not one to one with the values, and a key has at least two of them. Setup writes the key's word for each such cell two columns right of everything in the level's rows, in the shape of the inputs, under the bold label "Fills of G:R, named by Case!J146:N146" in the header row. The level then takes its inputs as rows with the fills beside them: `def l3(ldata, lfill)`, `lfill = xl("$T$182:$AE$182").values[0]` in the example, `games3_fill = xl("$T$184:$AE$203").values` and `ans3 = [xround(l3(x, f)) for x, f in zip(games3, games3_fill)]`, so `lfill[2]` is the fill of `ldata[2]`. A cell without a fill is blank there. Without a key nothing is written, because fills such as a shade on every other row are not data | Should |

### Bonus block

| ID | Requirement | Priority |
|---|---|---|
| BON-1 | Bonus rows are the rows above Level 1 whose label is "Bonus" or "Trivia" plus a number or letter, with points in D and an empty answer cell in E. A row with a name of its own ("Bronze Dial") counts too when it stands under a header with Points and Answer and has points in D and nothing in E ("Side Quest 1 (Easy)") | Must |
| BON-2 | The bonus block, with its title and header rows, is copied in columns B to F with its formats to the bottom of the Case sheet, below the last level | Must |
| BON-3 | Each answer cell at the top becomes a link to its copy: E33 holds `=E365` in 24 Hours of Le MEWC | Must |
| BON-4 | Each answer cell in the bottom copy is a Python cell with two lines made from the case's own label: the comment `#Bonus A` and `print("Bonus A")` where the case says Bonus A, `#Bonus 1` and `print("Bonus 1")` where it says Bonus 1. All of them are then listed in the Python editor from the start. The print is there because the editor keeps what a cell printed last until a run prints something that shows ([What Excel does](#what-excel-does)): without it an old message would stay after the code has changed. A level cell needs no such line, because it prints its example answer. The cell and the link above it display None until the bonus is solved. Until v0.5 the cell held only the comment | Must |
| BON-5 | The first check cell of the bottom copy holds a formula that spills the top check cells, `=F33:F37` in F365 for 24 Hours of Le MEWC. The bottom check cells carry the same format as the top ones, including the conditional format that draws the check and X icons | Must |
| BON-6 | The bottom copy keeps the question text, so each bonus can be read where it is coded | Should |
| BON-7 | When the bonuses have a sheet of their own, nothing is copied: the Python cells go in the answer cells of that sheet, and the sheet moves after the levels (SPLIT-5) | Must |

### AG and Hints

| ID | Requirement | Priority |
|---|---|---|
| AG-1 | AG is built as today: one row per game from every row labelled as a level question, with the answer looked up from Case column E by game number within its level | Must |
| AG-2 | AG needs no level tab. It reads the Case sheet, where the answers now arrive as spilled Python results. When the levels are on sheets of their own, it reads each level from its sheet (SPLIT-6) | Must |
| HINT-1 | Hints is built as today: the hint lines from Case column C, the game number, the lower and upper bound, my answer and a correct mark | Must |
| HINT-2 | The Hints formulas use built-in functions only. Game number and lower bound use `TEXTBEFORE` and `TEXTAFTER` with `TRIM`, in place of the `TEXTBETWEEN` LAMBDA | Must |
| HINT-3 | Game number, lower bound, upper bound and the correct mark are wrapped in `IFERROR(..., "")`. A hint that is not of the form "between X and Y" then shows blank cells, not #N/A | Must |

### Logging and speed

| ID | Requirement | Priority |
|---|---|---|
| LOG-1 | ErrorLog records errors and stage timings as today, plus one line for every block the classifier marked as uncertain | Must |
| LOG-2 | The run finishes within 15 seconds on the largest practice case | Must |
| LOG-3 | Calculation is manual during the build and automatic when the run ends (PREP-6) | Must |

### Other macros and the keyboard shortcut

These are listed so the template is complete. They are built separately from the setup, and the setup does not depend on them.

| ID | Requirement | Priority |
|---|---|---|
| MAC-1 | DebugPython is a VBA sub on Ctrl+Shift+Q. With a Python cell selected, or one of its answers, it writes a debug copy of the code into the first empty cell going straight up. Pressed again after an edit, it replaces that copy. The whole code stands in a traceback `try` block, so an error anywhere in the cell is reported. Inside every function defined in the cell it prints each assignment, each `return` and each turn of a `for` loop: the line itself, then the line with its values. Every printed line starts with a symbol (since v0.9): 👤 the line as typed, 💻 the same line with its values, 🔁 a turn of a `for` loop, ⛔ an error, 🏁 an answer. A 👤 line always has a 💻 line with it. Everything under `#Other Games` is commented out, so the prints cover the example. A bonus cell is treated as if the whole cell were the body of a level function: every line gets these prints, and its last line, the answer, is printed as `🏁 Bonus A Answer: 12` (since v0.8). The rules are under [Debug copies](#debug-copies) | Must |
| MAC-2 | Ctrl+Shift+Q is the only keyboard shortcut in the template. The four EFL shortcuts are removed. Their subs may stay in the workbook as backup | Must |
| MAC-3 | Guess-and-check keeps its two entry points, `create_gc_sheet` and `create_gc_sheet_alt`, and its feedback buttons. It is started from the Case sheet with one cell selected anywhere in a level, and it builds its sheet for that level. It does not need a level tab. A level whose example answer is not a single number gets a message and no sheet. The rules are in [docs/guess-and-check.md](docs/guess-and-check.md) | Must |
| MAC-4 | The level data table works as in the current template: `create_MEWC_level_table` builds its what-if sheet from a level's input range selected on the Case sheet. Select the table from its header row to its last game, with the game numbers in the first column. The sheet leaves out the Answer column and the check column beside it: with them it would depend on the level's Python cell, and every game but the first would show #CALC! after a recalculation. The formula must be an Excel formula, not Python (see [What Excel does](#what-excel-does)). It does not change the clipboard | Must |
| MAC-5 | DebugPython, guess-and-check and the level data table do not call a LAMBDA | Must |
| MAC-7 | The template carries a hidden sheet `_nums`, its last sheet, with plain values and no formulas: headings in row 1, then for n = 1 to 10,000 the number (A), the American cardinal "one hundred one" (B), the British cardinal "one hundred and one" (C), the American ordinal "one hundred first" (D), and `P` for a prime, `C` for a composite and nothing for 1 (E). Words are lower case, with a hyphen from twenty-one to ninety-nine and no commas. `write_nums_sheet` in `vba/number_sheet.bas` makes the words by rule, and the sync writes the sheet when the template has none. Setup carries it into every workbook and ends the setup cell with a commented-out line that loads it as the table `nums`. It replaces the `eng_card` macro of v0.3, which used Excel's online `TRANSLATE` | Should |
| MAC-6 | The repo's text files are the source of truth for the template's VBA and kit. `sync_all` imports every module whose text differs and rewrites the kit on Prep if a cell differs. It asks before it removes a module the repo does not have, notes when the repo folder is not on main, says what changed, and saves nothing. It finds the repo by itself when the template is in `<repo>\template`. Elsewhere it asks once, and the folder is remembered on the computer, not in the workbook | Must |
| MAC-8 | The template carries the EFL template's `utility_subs` and `utility_functions` as they are in mewc-lambdas. The macros, on Alt+F8: `write_background_color`, `frequency_table`, `frequency_table_by_char`, `tall_board`, `fill_color`, `flood_fill`, `convert_cse_to_dynamic`, `split_cols`, `split_rows`, `select_first_sheet` and `select_last_sheet`. The worksheet functions: `get_color`, `sheet_names`, `sheet_data`, `UNICODE_SPLIT` and `xconvert`. None of them calls a LAMBDA, goes online or starts another program, and Setup does not depend on them. No name in the two modules is also a name in another module of the template; `utility_subs` uses the template's own `SheetExists`, which is the same function as in the EFL template. They get no keyboard shortcut (MAC-2): Ctrl+Shift+Q, which runs `split_cols` in the EFL template, stays with DebugPython. The top of each file names the commit of mewc-lambdas it was copied from, and only that note and a few characters in comments differ, so a later change there can be copied over the file | Should |
| MAC-9 | The ribbon has a tab "MEWC PiE" whose first group, "Jump To", has 16 small buttons with text and no pictures, in three rows: `S`, `P`, `AG`, `H`; `L1` to `L7`; `B1` to `B5`. `P`, `AG` and `H` go to cell A1 of the Prep, AG and Hints sheets (since v0.9): Setup names those cells too (`jump_P`, `jump_AG`, `jump_H`), under whatever name each sheet has in the workbook (NAME-1), and before Setup has run the buttons look for a sheet named Prep, AG or Hints. A button selects one Python cell and scrolls to it, with column A at the left of the window and three rows showing above the cell: `S` the yellow Setup Data cell, `L3` the cell of Level 3, `B2` the cell of the second bonus, counted in row order. Setup gives each of these cells a workbook name as it writes it (`jump_S`, `jump_L3`, `jump_B2`), and the one macro behind all buttons, `jump_to`, looks the name up, so the cell is found after rows are added and after the workbook is saved under another name. A button for a level or bonus the case does not have goes to the last one there is: with five levels `L6` and `L7` go to Level 5. In a case with no bonuses the `B` buttons do nothing. A level past the seventh or a bonus past the fifth has a name but no button. The tab is part of the workbook file (`ribbon/customUI14.xml`, put in by `tools/build_template.ps1`), so it needs no Excel setting and shows whenever the template or a workbook made from it is the active window. The buttons need macros enabled, as Setup does | Should |
| MAC-10 | The tab's second group, "Tools", has five large buttons with pictures (since v0.9). **Debug** runs DebugPython (MAC-1) and **Setup** runs `setup_workbook`, as Ctrl+Shift+Q and the button on Prep do. **Python Kit Diagram** opens the kit's class diagram in the browser. The build stores `docs/python-kit-diagram.html` in the workbook as a custom XML part, without the two lines that fetch fonts from the web, so the page then uses the computer's fonts and needs no internet. The button writes it to `mewc-pie-kit-diagram.html` in the temp folder and opens that file. The page is the one for the kit in the same workbook. **Reset Python Runtime** and **Python Editor** press Excel's own Reset Runtime and Editor buttons of the Formulas tab. Excel has three of each, for the three ways an account can have Python in Excel (`PythonResetRuntimeLicensed`, `...Preview`, `...AllowRequestAndPurchase`, and the same for `PythonEditor`), and the macro presses the first that Excel allows. When none can be pressed, a message says to use the Formulas tab. All five call one macro, `ribbon_button`, which reads what to do from the button's tag | Should |

### VBA modules

What happens to each module of the EFL template.

| Module | In the PiE template |
|---|---|
| `button_subs` | Deleted. Setup is the only button outside the guess-and-check sheets |
| `formula_shortcuts` | Replaced by `debug_python`. The shortcut Ctrl+Shift+Q is stored with the macro itself, so every copy of the workbook has it. The four EFL shortcuts are removed |
| `gc_buttons` | Kept. Its messages go through `gc_say`, so a test in hidden Excel does not wait for a click |
| `guess_and_check` | Kept, and revised to start from the level selected on the Case sheet (MAC-3) |
| `jump_buttons` | New in v0.8: `jump_to`, which the small buttons of the MEWC PiE tab call (MAC-9). Since v0.9 also `ribbon_button` for the large buttons, and the kit diagram: `store_kit_diagram`, `kit_diagram_file` and `open_kit_diagram` (MAC-10). It has no `Option Private Module` line, so that the ribbon is sure to find the macros |
| `maze_solver_color` | Not in the template. Mazes are solved in Python, with the kit's `XMap` and `xpath` |
| `number_sheet` | New: `write_nums_sheet` for the hidden sheet `_nums` (MAC-7). The `number_words` module of v0.3 is gone |
| `setup_workbook_subs` | Edited for the PiE structure: no level tabs, AG and Hints kept, and everything in this document |
| `sync_template_from_repo` | Rewritten. There are no lambdas to load, so it syncs the VBA and the Python kit, and changes only what differs (MAC-6) |
| `table_maker` | Kept, for the level data table (MAC-4) and `create_data_table`. It leaves out the answer columns and no longer empties the clipboard |
| `utility_functions` | Kept as it is, since v0.6 (MAC-8) |
| `utility_subs` | Kept as it is, since v0.6 (MAC-8) |

## Release

| ID | Requirement | Priority |
|---|---|---|
| REL-1 | The template is published as a file of a GitHub release. The repo itself holds text only | Must |
| REL-2 | The published file holds the Prep sheet, the hidden sheet `_nums` with every row as `tools/nums_reference.py` makes it, the VBA, the kit, the ribbon tab (`ribbon/customUI14.xml`) and the kit diagram without its font lines (`customXml/item1.xml`), all as on main. It has no case content, no name but the author's, no sensitivity label, and no path or address of a person | Must |
| REL-3 | The file is the one `tools/build_template.ps1` made, not saved again elsewhere, because Excel stores the folder of the last save in it | Must |

## Detection rules

In `vba/find_blocks.bas`. The rules were worked out on the 77 practice cases and measured against the hand-classified blocks of Case Data Types v03 (T-4). White counts as no fill. "Labels" below means row numbers or column letters in even steps.

### Maps on the data sheets

Maps are looked for first, and their cells are then left out of the search for tables.

1. **Strips.** A strip is a run of five or more columns of about one width, or nine or more where two widths take turns. It can hold a map when its cells are about square (0.45 to 2 times as wide as tall). Wider cells count when the strip is nearly all filled in two or more colours, or is at least 25 columns wide.
2. **Tiles.** When a strip falls apart into two or more solid blocks with nothing left over, each block is a map. Three or more become a map collection. More than 40 become one map of them all.
3. **Edges.** Otherwise the whole strip is one map. Title bars, labels and blank edges are cut off. Columns of another width at the side are added when they carry the map's colours, or are narrower and hold something in a fifth of the rows.
4. **Not a map.** A strip is the middle of a table when the column beside it is full of values that do not occur in the strip.
5. **Painted blocks.** Any other block of at least 8 x 5 cells that is 90% filled in several colours and has few values is a map too.
6. **One map per place.** A map that a later rule finds on cells of a map already found is joined with it, so no cell is in two maps (since v0.10). Before, one sheet of a set could hold two maps, and the set then had one member too many and numbered keys in place of the sheet names.

### Tables on the data sheets

1. **Cutting.** What is left is cut at blank rows and columns, then into pieces that touch only at a corner. A blank cell counts when its fill differs from all four neighbours, because it can be the key of a legend.
2. **Tables that touch** are split where the header repeats itself, where each has its own title, or where the columns end at two different rows.
3. **Trimming.** Title rows above the header, a heading down the side, a note or total underneath and blank edges are cut off.
4. **Header.** The first row is a header when it is bold or filled and the next row is not, or when it is text above a column of numbers. A list is also given a header when its first cell has the fill of the header of a table beside it.
5. **Headers of two or three rows**, such as names with units under them, or groups of columns over the names. When the first row has a different text for every column, those are the names. Otherwise the lowest text that no other column has is the name.
6. **Headers apart.** A strip of texts one or two blank rows above a table without a header, on the same columns, holds its column names. Labels on the same rows, one or two blank columns to the left of a block of numbers, are its row names, and the block is then a Cross-tab. When the strip has two rows, the first gives the names and the two together are loaded as a Lookup.
7. **Records side by side.** When every row holds one sort of value and the columns mix them, each column is a record. The table is turned. A first column of different texts then gives the field names.

| Type | Rule |
|---|---|
| Text, List | One column. Text when the values are longer than 25 characters on average |
| Lookup | Two columns, with no repeats in the first or with fills as keys. It is loaded as a Series only when the first column is a key ([Generated code](#generated-code)) |
| Cross-tab | No repeats down the first column or across the first row, and one of these: the corner is empty, the same names stand on both sides, the row heads have a fill of their own, or the body is all one sort of value under a row of numbers that stands out or goes up |
| Record table | Any other table |
| Long text | One cell with 500 characters or more, alone in its block. It is loaded, and its length is printed |
| Example | The title or the sheet name says example, guide or visualisation. Not loaded |
| Ignore | Fewer than two values, or a text shorter than that. Not loaded |

### The Case sheet

The level tables are left out, and so is prose: a long text merged over three or more columns, or a text with nothing beside it. A table counts when its header looks different from the next row, when its names stand apart (rule 6 above), or when it is a solid table of short values above the Questions heading. A table of contents, with the levels or their difficulty and points, is left out. Row labels one or two columns to the left of a table are taken in, and make it a Cross-tab.

### Collections

- The same map range on two or more sheets is a map collection.
- Three or more tables with the same header, or at the same place on their sheets, are a table collection. So are three or more on one sheet in the same column with the same number of rows.
- A table repeated word for word on several sheets is loaded once.
- A sheet with the same sort of values at the same place belongs to the collection too when the table there touches something else, or has an empty last column. All its tables are then read at the same width.
- When the "headers" of the tables in a collection are values that come back in the other tables, they are data, and the tables are read without a header. If they are also at least three times as wide as tall, the records stand side by side.
- A set on sheets of their own is named after what the sheets are called, in the plural: `areas` for Area 1 to Area 25, `layers` for Layer 0 to Layer 4 (since v0.10). It is `maps` or `tables` only when the sheet names share no word.
- Each member gets a key: its sheet name when every member has a sheet of its own. Otherwise it is the title above it, then the text right above its first column, then the label in the first cell of a coloured map, then a number. The first of these that gives every member a different key is used for all.
- On sheets that share a collection, a cell with the same label on every sheet (at its left or above it) and different values is a Value collection.

### Names

The first of these that makes a name not yet used: the text in the three rows above the block, over its first or second column; the sheet name; the first header; for a table in a level's text, `level5_table`. The only map on a sheet takes the sheet name first. A text of more than 40 characters is a sentence and not a title.

Two names are made from another block's name and are never cut (since v0.10). The fills of a map are `<map>_fill` (COL-4). A table that explains a map is `<map>_legend`, and a second one `<map>_legend_2`: a table of at most four columns that holds the colour key naming the map's fills, or that stands on a sheet with the map, away from the questions, and has a column of which at least half the texts occur in the map. When a set of maps has a different legend on each sheet, each is named after its own sheet (`terrainmap_legend`), and one legend repeated on every sheet after the set (`areas_legend`). In-line tables of a level keep their names.

### Uncertain blocks

A block is marked uncertain, in _blocks and in ErrorLog, when the fills of a map could not be copied, when a lookup's keys are still only fills, when no header row was recognised, when the row labels stand apart from the numbers, or when the tables of a collection differ in their columns. That is 20 of the 300 blocks loaded in the 77 cases.

## Colours

In `vba/colour_maps.bas`. `xl()` reads values and never fills, so Setup writes the meaning of each fill in a copy of the sheet.

### Finding a colour key

A colour key is a run of touching cells in one column, outside every map, that each have a different fill. One cell without a fill may sit between two keys, or at the end, when there is a word beside it: that word is the meaning of "no fill". A run along a row counts when every cell in it holds a text.

- **Fit.** A key belongs to a map when the map has at least two of its fills and half of them, and when those are half of the fills in the map. A set of maps is judged together, because one map may show a single fill.
- **Where.** A key on the map's own sheet goes first, then one on the Case sheet, then one on another sheet.
- **Meaning.** The text in the key cell itself, else to its right, else to its left, else two, three or four to its right (since v0.10: a key with a number column between the fill and its name gave the numbers before). If none of those holds texts, the numbers in the same places.
- **Not a key.** Two cells with the same fill rule a run out. Ashfell has a list of places in the colours of the terrain, and two places share a colour. A bar above the key is left out.
- **The same word twice.** A merged word beside several fills is the meaning of all of them (the fossils in The Big Dig). The same word typed beside two fills does not tell them apart, so it is not used.

### Writing the copies

- Merged cells in the map are split in the copy, so every cell holds its meaning.
- A filled cell gets its word whether or not it holds a value, since the values are read from the original.
- A cell with neither a fill nor a value stays empty, also when the key has a word for "no fill".
- Numbers in a key are written as numbers. A word that Excel would change, such as `1/2` or `=A`, is written as text.
- Each copy also keeps everything outside the map as it was.

## Generated code

In `vba/block_code.bas`. Every reference is absolute (LVL-10). Every group of lines ends in a `print`, the groups are separated by a blank line, and the last print of a setup cell leaves out the final `\n`.

| Type | Lines |
|---|---|
| Record table | `drivers = xl("Drivers!$B$4:$J$184", headers=True)` |
| Record table with a header of several rows | `flows = xl("Flows!$A$1:$K$367", headers=True).iloc[1:].reset_index(drop=True).infer_objects()`, or the rows under the header with the names written out: `.set_axis(["Town", "Boat", "Bus"], axis=1)` |
| Record table with its header apart | `orders = xl("Orders!$B$5:$D$20").set_axis(xl("Orders!$B$3:$D$3").values[0], axis=1)` |
| Record table with the records side by side | `heroes = xl("Heroes!$B$2:$K$4").set_index(0).T.infer_objects()`, or without `.set_index(0)` when there are no field names |
| Lookup | The same, then `notes = notes.set_index(notes.columns[0]).iloc[:, 0]`. When the keys are fills that were not copied it stays a Dataframe. So does a table whose two columns hold the same thing (since v0.10): every row has a number in both or a text in both, and most rows a number, as in weight classes under the headers M and F. A first column that counts 0 or 1, 2, 3 is a key all the same, as in a place with its prize |
| Cross-tab | The same, then `distances = distances.set_index(distances.columns[0])` |
| Cross-tab with labels apart | `time_travel = xl("$G$155:$I$157", headers=True)`, then `time_travel.index = xl("$E$156:$E$157")[0]` |
| Cross-tab with both names apart | `costs = xl("$G$36:$O$46").set_axis(xl("$G$33:$O$33").values[0], axis=1)`, then `costs.index = xl("$D$36:$D$46")[0]`. A second row of names is loaded as `costs_names` |
| List | `ports = xl("Distances!$N$5:$N$7")[0]`, or `.iloc[:, 0]` after `headers=True`. A list along a row ends in `.iloc[0]` |
| Text | `lyrics = xl("Song!$B$2:$B$90")[0].dropna()` |
| Map | `numbers = XMap(xl("Numbers!$A$1:$Y$25"), "A1")` |
| Fills of a map | A second group of lines: `numbers_fill = XMap(xl("'Numbers fills'!$A$1:$Y$25"), "A1")`. For a map without any value it is the only group |
| Map collection | A dict of such maps: `"Area1": XMap(xl("Area1!$A$1:$P$16"), "A1"),` |
| Table collection | A dict of tables, then `programs = pd.concat(programs, names=["sheet", "row"]).reset_index()`. On one sheet the first name is `group`, or the word the titles share: `day` for Day 1, Day 2. Records side by side are turned in the same line: `pd.concat({k: v.T.infer_objects() for k, v in results.items()}, ...)` |
| Long text | `diary = xl("Diary!$B$2")` |
| Value collection | `rooms = pd.Series({"North": xl("North!$B$4"), "South": xl("South!$B$4")}, name="Rooms")` |

| Kind | Print |
|---|---|
| Dataframe | `print(f"Dataframe: drivers \nHeaders: {drivers.columns.values}\n")`. A Cross-tab adds `Index: {distances.index.values}` |
| Series | `print(f"Series: notes \nName: {notes.name}\n")` |
| Map | `print(f"Map: track \nShape: {track.shape}\n")`. A map with 12 different values or fills, or fewer, adds `Values: {track.counts()}`, which prints `Values: [('Grass', 581), ('Rock', 334), ('Water', 323)]` (since v0.10). A map with symbols that end in the hidden character U+FE0F adds a note saying so, because a typed symbol does not equal them |
| Maps | `print(f"Maps: alphabet \nKeys: {list(alphabet)}\n")`, with `Values: {xcounts(alphabet)}` under the same rule, counted over all the maps |

A block without a header row is read without `headers=True`. The members of a collection stand in reading order. Their keys are the sheet names, or the titles above the blocks when they share a sheet, or the labels in the first cell of each fill map, or numbers. When nothing was found the cell prints "No tables or maps found". The cell ends with the commented-out line that loads `_nums` (MAC-7). The level cells follow LVL-2 to LVL-10:

```python
#Level 5
#Setup

#Solve
@xrun
def l5(game):
    return 

#Example5 (unrounded)
game = xl("$B$213")
expected = xl("$E$213")
print(f"\U0001F3C1 Example5 Answer: {l5(game)} (expected {expected})")

#Other Games
games5 = xl("$B$215:$B$234")[0]
ans5 = [xround(l5(x)) for x in games5]
ans5
```

## Debug copies

In `vba/debug_python.bas`, with `xdebug` from the kit. The copy starts with a line such as `#Debug copy of E240`, which is how the macro finds it again. To get rid of a copy, clear its cell.

Every line a copy prints starts with a symbol (since v0.9), so the output can be scanned:

| Symbol | Line | Written as |
|---|---|---|
| 👤 | The line as typed, after a blank line | `print.t('...')`, from `xdebug` |
| 💻 | The same line with its values | `print.v(f'...')` |
| 🔁 | The start of a turn of a `for` loop, after a blank line, in place of 👤 | `print.f('...')` |
| ⛔ | An error: the traceback the copy catches, and the line `@xrun` prints for a failed game | `\u26D4` |
| 🏁 | An answer: the example line of a level cell, and the answer of a bonus | `\U0001F3C1` |

The VBA and the kit write the symbols as Python escape codes, which Python turns into the symbol when it prints, so the files stay plain text. The three helpers keep a copy short: each adds two characters to a print, where the escape code would add a dozen. In the table below the symbols are left out: every "the line" is a 👤 line, or a 🔁 line for a loop, and every line with values is a 💻 line.

| Line in a function | What is added |
|---|---|
| `night = (hour - 16) % 24` | After it: the line, then `2 = (18 - 16) % 24` |
| `return base * (1+extra)` | Before it: the line, then `30.1 * 1.05`. In a return, a bracket without brackets inside is shown as its value |
| `return best(routes)`, `return [f(x) for x in rows]`, `return 0` | No part of it can be shown before it runs. So the copy prints the line, runs `_ret = best(routes)`, prints `return 12` and ends with `return _ret` (since v0.9). A bare `return` gives `return None` |
| `total += pay[i]`, `n = n + 1` | Before it: the line, then `total = 4 + 2`. After it: `total = 6`. The old value is gone once the line has run |
| `last = stack.pop()`, and a line that both calls something and looks something up | The same, because the call can change what the line looks at |
| `if hit: return 0`, `a = 1; b = 2` | It is split over more lines, so that each print runs only when its statement does |
| `v = cost[town] if town else 0`, `and`, `or`, comprehensions | Only plain names are shown as values. `cost[town]` may be skipped by the line, so it is not looked up again |
| `for player_i in range(packs_ex.shape[0]):` | As the first lines of the loop, so once per turn: the line without its colon, then `for 2 in range(8)` |

- **Which functions.** Every function defined in the cell, helpers included. Lines outside a function get no prints, except in a bonus cell.
- **Always a values line** (since v0.9). Before, an assignment had no second line when no part of its right-hand side could be shown as a value, as in `best = ldata[max(i for i in range(7) if ldata[i] == "Yes")]`, so the copy never showed what `best` became. Now the second line is always printed: the new value of the target, an equals sign, and the right-hand side with whatever can be shown, or as code. With the symbols, a 👤 line without a 💻 line would also look like a failure. A return shows what it gives back (the table above). The only lines left without one are a `for` whose loop variables run over more than one line, and the short form for long code, which has no 👤 lines at all.
- **Bonus cells** (since v0.8). A bonus is one whole solve with no function around it, so its debug copy treats the cell as the body of a level function: every assignment and every turn of a `for` loop outside a function is printed by the rules above, and functions defined in the cell keep their prints. A cell is a bonus when its first line is a comment that is not the heading of another kind of cell (`#Level`, `#Setup`, `#Solve`, `#Example`, `#Game`, `#Other Games`, a debug copy). Setup starts every bonus cell with its name, `#Bonus A` or `#Side Quest 1`, so this holds for named bonuses too. The last line of a bonus is its answer. In a copy it would show nowhere, so the copy prints the line, the line with its values, and then `🏁 Bonus A Answer: 12`, the way a level prints its example. This applies when that line is a value on its own: not an assignment, a `print`, or a line inside a block. A heading with "level" in it and neither "bonus" nor "trivia", such as `#Better Level 1`, is a level cell. Nothing is commented out in a bonus, not even under `#Other Games` when a level function was pasted into it: a bonus has no example to fall back on, and its answer may need every game. So that such a function does not use up the prints, the copy starts with `print = xdebug(globals(), True)`: the cell itself counts as the level, and every function in it, `l5` included, goes quiet after 100 prints until a line of the bonus prints again.
- **Commented out.** In a level cell, every line under the heading `#Other Games`: `games5`, the line that plays all the games, and the final `ans5`. The example above the heading stays, so the copy prints the example only. In a cell without that heading, such as one made before v0.4, the line that plays all the games and later lines that use its result. Remove the `# ` to see every game.
- **For loops** (since v0.7). Every loop variable is shown as its value: `for i, (name, cost) in ...` gives `for 0, (Ann, 5) in ...`. What the loop runs over stays code, because it is the same on every turn and seldom one value: a queue of 300 addresses would be printed on every turn. Only the arguments of `range( )` are shown, as they are whole numbers: names and lookups by the rules above, and an argument that calls `len`, `int`, `max` or another call that changes nothing as one number, so `range(len(queue) - 1)` gives `range(4)`. An argument that calls anything else stays code. The values are those at the moment of the print, so a loop that changes `n` inside `range(n)` shows the new `n`. The prints take the indent of the first line in the loop. A `for` inside a comprehension, a `while` loop and a loop outside a function get none, and neither does the short form for long code. Two more prints per turn use up the 500 prints sooner (KIT-7).
- **Never called twice.** A print shows the arguments of a call and not its result, so it cannot use up an iterator or move a piece.
- **Long code.** When the copy would not fit in a cell, it prints only the results and says so on its first line. In the solved practice files this happened only to the kit's own cells.

## Where the best guess can be wrong

The practice templates were not built by rules alone, and the VBA will not match them by rules alone. Three parts had human or AI judgement in them: the block types came from Case Data Types v03, where 265 of the 955 rows were viewed or corrected by hand; the argument names of each level were chosen case by case; and three cases needed a one-off fix (level ranges in Origami and Lake Constance, input columns in Lost Instructions).

So the goal is a good first guess, made once. The yellow cell and the level cells are ordinary Python, so a wrong line is deleted or rewritten like any other code, with no need to run the setup again.

| Decision | Why a rule falls short | What the setup does | If it is wrong |
|---|---|---|---|
| Map or table | A grid of numbers with a label row looks like both | Follows the detection rules | Delete its lines in the yellow cell and load the range your way |
| Variable names | Titles can be long, repeated, missing or generic | Cuts them to 6 to 15 characters and numbers duplicates | Use the name as given, or rename it in the yellow cell |
| Argument names for a level | Input headers can be blank, repeated or a sentence | Uses the header's words up to 20 characters, keeping the last one, and the single `ldata` argument whenever a header gives no name | Edit the `def` line and the example lines |
| Which columns are inputs | An author can park hidden answers, notes or a picture to the right of the inputs | Takes the columns from G that the games use, and leaves out what stands beside the table by the rules of LVL-12. _blocks says what it left out | Edit the range in the example line and in the `gamesN` line |
| What a fill means | A map can use colour with no key anywhere, or explain it in a sentence | Writes the fill's hex code in the copy | Compare against the hex code in Python, or turn the codes into words with a dict |
| Repeated blocks | "The same table on 64 sheets" needs the sheets compared with each other | Makes a collection by the rules under [Collections](#collections) | Load the members you need yourself |
| Example or data | A worked example looks exactly like data | Ignores a block whose title or sheet name contains "Example" | Load it yourself if you need it |
| Meaning in font colour, borders or pictures | None of these reach `xl()` | Does not read them | Read them by eye |
| Which layout the case has | A data sheet can hold something that looks like a question table | Looks for levels on the Case sheet first, and on the other sheets only when it has none (SPLIT-1). ErrorLog names the sheets it took for levels | Copy a level cell from another level and change its ranges |

## Acceptance

The practice set already holds the expected answers for most of these tests: 77 delivered templates and the 955 classified blocks of Case Data Types v03, which covers 73 cases.

| ID | Test | Pass when | Result, Dec 16, 2026 |
|---|---|---|---|
| T-1 | The PY-1 scratch test | A VBA-written cell holding 8,000 characters, double quotes and a percent sign calculates | **Passed** |
| T-2 | Level cells on all 77 cases | Each level's cell address, example range and games range equal those in the delivered practice template | **517 of 525.** The 8 others are Lost Instructions (6), Origami and The Grand Excel Fair (1 each), where the templates have a fix made by hand or inputs no rule would pick. All 525 cells are in the right place, and 315 have the same argument names |
| T-3 | Bonus rows | On the five sample cases, the same bonus answer cells as in the sample. On the other 72, whose templates have no bonus block, every Bonus or Trivia row in the case has its cell | **Passed.** 384 bonuses in 77 cases |
| T-4 | Block types on the 265 hand-checked or viewed rows of Case Data Types v03 | Type and range agree on at least 90% of the Tables and Grids rows, and every miss is listed with its reason | **Just short: 242 of 270 (89.6%).** 262 (97%) are usable as loaded. [The misses](docs/detection-misses.md) |
| T-5 | The setup cell in Excel, all 77 cases | It runs with no error and prints one line per loaded block | **Passed.** Every loaded name is present at the end in all 77: 55 cases on Dec 15, before the colour copies were added, and the other 22 on Dec 16. Those 22 and 10 of the 55 were run with the colour copies, and Python in Excel counts all 263 fills of their 35 coloured maps as the legend on _blocks does. With a stand-in for `xl()` outside Excel, all 77 run and print their 353 lines, and in 71 of 71 coloured maps Python counts as many cells of each fill as the legend on _blocks |
| T-6 | Value copies on three fill maps checked by eye, starting with the Track sheet of 24 Hours of Le MEWC | Every cell of the copy holds the legend meaning of the original cell's fill | **Passed**, by comparison instead of by eye: the four copies in the sample files are the same in all 4,436 cells with a value, and so are their 21 legend rows. On all 77 cases, the 98 copied sheets were checked against a separate reading of the original fills |
| T-7 | The bonus block | Top links, placeholder cells and the spilled check copies match the five samples, and are present and formatted on every other case | **Passed** for links, cells and checks on all 77. The formats were compared on the five samples |
| T-8 | AG and Hints | Same rows and values as the EFL template produces for the same case | **Passed** against the five samples, cell by cell. On all 77, each of the 10,247 games has its AG row and every hint its formulas. Not compared with EFL output for the same case |
| T-9 | One case in all three file kinds | The generated Python cells are identical | **Passed.** 107 of 108 Hidden Feedback and Web Practice files give the same cells. In the other, Mzansi Hotel, the file itself gives most games 0 points |
| T-10 | Timing | The slowest practice case finishes within 15 seconds | **Passed.** 2.5 seconds is typical and 9 the slowest, with the detection and the colours. The colours take 0.1 seconds in a typical case and up to 2.5 |
| T-11 | Bad inputs: a wrong directory, a missing case file, a bad model file name, and No to the overwrite question | A message appears (none is needed after No), and the workbook is unchanged and unsaved | **Passed** |
| T-12 | Reopening the saved model file | Calculation is automatic | **Passed** |
| T-13 | The five sample cases | The VBA's output has the same Python cells, names and added sheets as the hand-built ready-to-solve files | Level and bonus cells, AG, Hints and tab order match. 3 of 35 levels have other argument names. The setup cells load the same tables from the same ranges; 3 of their 14 names differ. The added sheets have the same names, places and contents |
| T-14 | Current Score on all 77 cases, with every answer correct | The score equals the case's maximum, with no bonus counted twice | **Passed** on the 75 cases that have a score formula |
| T-15 | Debug copies of all 2,150 Python cells in 124 solved practice workbooks | Every copy that fits is valid Python, no added print fails, and no answer changes | **Passed** outside Excel, with a stand-in for `xl()`. 1,522 solve cells give the same answer after their debug copy has run, and also with the prints in place. Another 11 cannot run outside Excel, with or without a copy. 16 copies reach the limit of 500 prints. The example in Plans for PiE Template comes out the same, except for the marker line, the three lines for `xdebug`, and two spaces at the ends of lines. **Passed in Excel** on 14 solved cases: with a debug copy above every level, all 96 levels are right, and the prints are the same as outside Excel, except for the order of a set, the place of a line break, and how NumPy numbers are written. Pressed twice on each level of two cases in automatic mode, the answers stay the same |
| T-16 | Guess-and-check on the practice cases, with every row of every level selected in turn, and simulated rounds against the answer keys | The right level, games, points, examples and hints are read. The guesses are those of the EFL version, unless a rule was changed on purpose | **Passed** in hidden Excel. All 525 levels are read right from each of their 21,501 rows: 365 with number answers get a sheet, the other 160 the message. The 221 levels with a number key were played for 12 rounds. The guesses are the same as in the EFL version on 213 levels with the score of the level, and on 212 with a tick per game. The others differ on purpose: the EFL version missed hints with a thousands separator or a missing space, guessed nothing when the bounds of a hint were reversed, lost the last digit of some decimals, and stopped with an error above 2 billion. A sheet takes 0.1 to 0.6 seconds. The buttons were not clicked by hand |
| T-17 | The level data table on every level of the practice cases, with a formula over the inputs as the what-if formula | Every game gets the result for its own inputs, and the calculation mode and the clipboard are unchanged | **Passed** in hidden Excel on 524 of the 525 levels, with the Python cells taken out. The other has no columns besides the game number, and gets the message. With Python working, on two levels of 24 Hours of Le MEWC, the table and the answers linked back to the Case sheet stay right after a full recalculation |
| T-18 | Sync with copies of the repo: the same files, changed, new and deleted modules and kit files, and a folder that is no repo | Afterwards every module and kit cell has the text of the repo. A second sync changes nothing. Calculation stays automatic | **Passed** in hidden Excel, also for modules used just before, and in 10 of 10 tries while Python was still calculating. The kit runs afterwards and the Setup button keeps its macro. Not tested by hand: the folder picker and the two message boxes |
| T-19 | The release check on a fresh build, on an older build, and on files with planted problems | It passes the fresh build and names every problem in the others | **Passed.** It found the sample's author and sensitivity label in the older build, a folder with a user name in a build saved elsewhere, and all six planted problems: a path, a user name, a mail address, a changed kit cell, a second sheet and another author. Setup runs on three cases with the cleaned template, and the kit works within seconds of opening it |
| T-20 | Cases the detection rules were not made on: 23 other case files, and made-up cases with 13 kinds of layout (`tools/made_up_case.py`) | Setup runs, all loading code works, and in the made-up cases every layout gets the right range and type | **Passed.** In ten made-up cases run for the first time after the rules were finished, all 13 layouts are right. [Details](docs/detection-misses.md#cases-the-rules-were-not-made-on) |
| T-21 | What the yellow cells load on all 77 cases, against the hand-built ready-to-solve files | No table or map of the hand-built files is missing, and each difference has a reason | **None missing.** Of 330, 277 are the same, 4 have other labels, and 49 differ, mostly in the edge of a map |
| T-22 | The no-AI check (AI-3) on the repo, and on code with planted problems | It passes the repo and names every planted problem, among them `TRANSLATE` in any module | **Passed.** It runs on every push |
| T-23 | Copy-on-write (KIT-8): the solved practice workbooks replayed with their own kit and with the new one, on pandas 2 | The same answers, or a known reason | **3 of 916 cells differ**, in 2 of 78 workbooks (sudoku level 7, big dig levels 6 and 7). All three write into an array that came from `.values` and now stop as read-only; `.values.copy()` there gives the old answers. In Excel (pandas 2.2.2) the setting is on after the kit cells |
| T-24 | The sheet `_nums` (MAC-7) in a built template and in a workbook made by Setup | `tools/check_template.py` finds all 10,001 rows equal to `tools/nums_reference.py`, which makes the words apart from the VBA; the sheet is hidden and still there after Setup; a Python cell on the Case sheet reads it | **Passed** on Dec 24, 2026: all rows equal, 1,229 primes, and `nums.american[1234]`, `nums.british[1234]`, `nums.ordinal[21]` and `nums.prime[97]` right in Excel |
| T-25 | The kit guide (KIT-10): every example, and every kit name | `tools/guide_check.py` says ok on pandas 2 and 3, and names a wrong result and a missing name when they are planted | **Passed.** 120 examples |
| T-26 | Every symbol of `XALT` (KIT-9) | Each gives its direction, none is there twice, and every one whose Unicode name states a direction agrees with it | **Passed.** `➥` is the one judged by eye: it curves down and then points right |
| T-27 | A case whose sheets are named Prep, AG, Hints, ErrorLog and `_nums` (NAME-1 to NAME-3): six made-up cases, `tools/made_up_case.py` with the kind `clash` | The template's sheets are there as `_Prep`, `_AG`, `_Hints`, `_ErrorLog` and `__nums`, with the kit on `_Prep` as the first tab. The case's five sheets are unchanged and are loaded by their own names, and the yellow cell offers `__nums` | **Passed** in all six. No practice case has such a sheet |
| T-28 | Levels on sheets of their own (SPLIT-1 to SPLIT-8): Pick-A-Word, Ancient Scripts, and six made-up cases of the kind `split` | The level cells are on the levels' sheets and the yellow cell on Level 1's. The bonus sheet holds the bonus cells and stands right after the last level. AG has every game. No other practice case is taken for this layout | **Passed.** L1 to L7 each have their cell, B1-B5 has five and follows L7, and AG has 130 and 140 games. In Excel, on Ancient Scripts: every cell calculates, a solved Level 1 fills its ten answers and AG shows them, a bonus that counts in `ans1` gives 5, and a debug copy of the level cell works. Of the 79 practice cases only these two are taken for this layout, though three others have data sheets named like levels |
| T-29 | The level cells of v0.5 (LVL-2, LVL-4, LVL-7) on all 79 practice cases | Every cell has `#Setup`, `#Solve` and an example heading with its own level number, and a level with several example rows has a section for each | **Passed** for all 539 cells; 29 levels have several example rows. In the 77 cases that v0.4 was run on, every level cell reads the same cells as before and every other cell Setup writes is identical. Against the hand-built files the count is unchanged: 502 of 504 levels in 74 cases |
| T-30 | Row indexes (LVL-11) on all 79 practice cases | Every level read as rows has its positions in the row above its headers, counted from 0 over the first column it reads. Nothing that was on the sheets has changed, and a level with named arguments has none | **Passed**, Dec 26, 2026. All 123 levels read as rows have them, the 416 others have none. In 66 levels every column has its number. In 57, in 18 cases, 141 cells kept what the author put there, mostly one title; 28 of those titles are wider than their column and are now cut short on screen. The rows are 14 to 26 points high. Cell by cell, the 964 sheets differ from the v0.5 run only in the 2,637 index cells, and the Python cells only in the bonus prints. In Excel, on Number One Fan 2025 Part 2, Level 3 shows 0 to 4 over Type, a blank column, From, To and Radius, and `row[0]` and `row[2]` gave Type and From |
| T-31 | Bonus cells print their name (BON-4) on all 79 practice cases | Every bonus cell holds its comment and the print of the same name | **Passed** for all 394 cells, Dec 26, 2026. In Excel a bonus cell showed None as written, and its answer once a line was added under the print. What the editor shows was not looked at |
| T-32 | The utility modules (MAC-8) | They compile with the rest of the template, share no name with it, and work in a workbook Setup made | **Passed**, Dec 26, 2026. `tools/compile_check.ps1` says compiled, and the only name they share with another module is the call to `SheetExists`. In Excel, hidden: `get_color`, `sheet_names` and `xconvert` gave the right answers in cells, and `write_background_color` and `frequency_table` ran. `UNICODE_SPLIT` gave the two halves of an emoji as two items, as the same code does in the EFL template. The other macros were not run |
| T-33 | `xround` with an address, `xdie` and `XMap.table` (KIT-4, KIT-11, KIT-12) | The kit's tests pass, every example in the guide gives what the guide shows, and the solved practice files give the same answers as with their own kit | **Passed**, Dec 27, 2026. 47 tests. `tools/replay_solves.py`: 912 cells the same in 78 "solve complete" workbooks and 117 in 10 "untimed practice" workbooks, none different, 5 that fail with both kits. In Excel, hidden, on Number 1 Fan 2026 Part 2: a list of three `XAd` spilled as two columns of numbers (3 and 2, 4 and 2, 5 and 2), and through `xround` as B3, B4, B5 in one column; a level whose function returns an `XAd` filled its 20 answers with text and left the next column alone; `xdie` gave 3 for `⚂` read from a cell, `⚄` for 5 and 1, 6, 4 for a cell with three faces; `s4_hopscotch.table(colour=s4_fill)` gave 202 rows with ad, row, col, value and colour, and 1,740 rows with `blanks=True` |
| T-34 | For-loop prints in debug copies (MAC-1), on all 2,373 Python cells of the 142 workbooks with Python in the practice set's case folders, "ready to solve" files left out | Every copy is valid Python and is the v0.6 copy with the loop prints added. No added print fails and no answer changes | **Passed**, Dec 27, 2026. 429 `for` lines in 354 cells got their prints, no copy became too long for a cell, and nothing else in a copy changed. Outside Excel, with a stand-in for `xl()`: of 1,640 solve cells, 1,637 give the same answer after their debug copy has run, and also with the prints in place for every game. The 3 others differ in the same way with the v0.6 copies; two of them follow a debug copy that was left in the workbook. No print failed. 8 copies reach the limit of 500 prints, against 6 with v0.6. Cyclus takes longer than the test allows with either macro; run alone, its 13 cells are all the same. The two slowest copies, in Jumbled Jigsaw and Cyclus, take about 50 seconds; with v0.6 they took about 80, so a copy whose helper runs a long search was already slower than Excel's 30 seconds. In Excel, hidden, on Number 1 Fan 2026 Part 2: Ctrl+Shift+Q's macro on a level with a `for` over `range(len(row[:3]))` and a one-line `for name, cost in zip(...)` wrote a copy that ran, printed `for 0 in range(3)` to `for 2 in range(3)` and `for a, 1 in zip("ab", [1, 2])`, and left the level's 20 answers as they were. The prints were read by catching the copy's output in a cell, not in the editor |
| T-35 | The kit diagram (KIT-13): every signature, argument, function, method and example | `tools/kit_diagram.py --check` says ok on pandas 2 and 3, and the tests name a wrong result, a changed signature, a new function and a new method when they are planted | **Passed**, Dec 27, 2026, on pandas 2.3.3 and 3.1.2. The page has 27 method blocks, 19 function boxes and 88 examples that are run |
| T-36 | The line `@xrun` prints for a failed game (KIT-2) | A long argument is cut to 80 characters and the error name and message follow whole; a short call prints as before | **Passed**, Dec 29, 2026. The kit's tests pass on pandas 2.3.3 and 3.1.2. In Excel, hidden: a 750-character argument printed as its first 77 characters, `...`, then `failed: NameError: name 'mean' is not defined`, and `l9(3,) failed: NameError: name 'mean' is not defined` for a short one |
| T-37 | `ldata` for a level read as rows (LVL-3, LVL-11), on all 79 practice cases | Every such level says `ldata` in its `def` line and its example lines, and nothing else changes | **Passed**, Dec 29, 2026. Setup ran on all 79 cases with no error. All 123 levels read as rows use `ldata` (393 uses), and no level cell says `row`. Compared cell by cell with the v0.6 run, the other 1,363 Python cells outside the kit are identical, and so is every cell of the 964 sheets but the path of the case in Prep!C1. Against the hand-built files, 497 of 499 level cells match, as before. In Excel, hidden, a level solved with `ldata[0]` and `len(ldata)` gave its answers |
| T-38 | Debug copies of bonus cells (MAC-1), on the 2,373 Python cells of T-34 | Every copy is valid Python. A bonus gets its prints and its answer line, every other cell gets the v0.7 copy, no added print fails and no answer changes | **Passed**, Dec 29, 2026. The 2,277 cells that are not bonuses give the v0.7 copy, character for character. Of the 96 bonus cells, 46 are still the empty stub, and 49 of the other 50 end in a value and print it as their answer. Outside Excel, with a stand-in for `xl()`: of 1,627 solve cells, 1,624 give the same answer after their copy has run, and every printed bonus answer is the answer of its cell. The 3 others are the same three as with v0.7 and v0.6, and Cyclus again takes longer than the test allows. 4 bonus copies stop at the limit of 500 prints. A bonus with a level function pasted into it (Sunlight, Bonus 3) runs all 20 games, lets the function print 100 times, and ends with the lines of the bonus and its answer. In Excel, hidden, on Number 1 Fan 2026 Part 2: the macro of Ctrl+Shift+Q on a bonus with an assignment, a `for` loop, a helper and a last line `half(total) + 1` wrote a copy that printed each of them and `Bonus 1 Answer: 4.0`, and the bonus kept its answer. The prints were read by catching the copy's output in a cell, not in the editor |
| T-39 | The MEWC PiE tab (MAC-9), on all 79 practice cases | Every stub cell has its name, the built file and every workbook Setup saves hold the tab's XML, and the macro behind the buttons goes to the right cell | **Passed in part**, Dec 29, 2026. Setup wrote 1,012 names in 79 cases: 79 for the Setup Data cell, 539 for levels and 394 for bonuses, each pointing at the cell that holds that stub. 9 cases have fewer than seven levels, one has three bonuses and one has six. All 79 workbooks Setup saved kept `customUI/customUI14.xml` and its line in `_rels/.rels`, so Excel carries the tab through Save As. The VBA compiles with `IRibbonControl`, and `tools/check_template.py` finds the tab in the built file. In hidden Excel the macro went to the right cell in four workbooks, levels on sheets of their own included, with column A at the left and three rows above the cell: `L6` and `L7` went to Level 5 in a case with five levels, `B5` to Bonus 3 in a case with three, and in a workbook with no names nothing happened. **Not tested:** the tab on screen and a click on a button. Excel does not load a ribbon while it is hidden: a test callback in a copy of the template did not run. To look at in a visible Excel: the tab shows after Setup; a click on `L3` goes to Level 3; three rows above the cell is the right place to land |
| T-40 | Symbols and values lines in debug copies (MAC-1, KIT-7), on the 2,373 Python cells of T-34 | Every copy is valid Python, every typed line has a values line, no added print fails and no answer changes | **Passed**, Dec 29, 2026. All 2,373 copies are valid Python. They hold 7,238 typed lines and 439 loop lines, the same statements as in v0.8, and 19,622 values lines, up from 18,667: 359 returns now show what they give back, 166 bare returns say `return None`, and the rest are assignments that had no second line. Only 11 typed lines have no values line, each the answer line of a bonus with nothing to show, and its 🏁 line follows. 264 copies are in the short form, as before. Replayed outside Excel on pandas 3.1.2: 1,627 cells, 1,624 give the same answer with the prints in place, and the other 3 differ in the same way with v0.8 copies. One workbook is not replayed, as before, because its copies run past the time limit. In hidden Excel with Python, on Number 1 Fan 2026 Part 2: the copy of a level printed 👤, 💻 and 🔁 lines, among them `💻: A15 = ldata[max(i for i in range(3) if ldata[i] == ldata[i])]`, a line that had no values line before; the copy of a bonus ended in `🏁 Bonus 1 Answer: 4.0`; `@xrun` printed `⛔ l9(3,) failed: NameError: name 'mean' is not defined`; and the level and the bonus kept their answers. The prints were read by catching the copy's output in a cell, not in the Python editor |
| T-41 | The example print with its flag and expected answer (LVL-4), on all 79 practice cases | Every level cell differs from its v0.8 cell only in the example lines, and every `expected` reads the Answer cell of the example's own row | **Passed**, Dec 29, 2026. 539 level cells, 573 example prints. Every one has its `expected` line: no practice case has an example without an answer, or a level without an example row. The answers are 365 whole numbers, 193 texts and 15 decimals. No other Python cell differs from the v0.8 run but the two changed kit cells, and no other cell of the 964 sheets but the case path in Prep!C1. In hidden Excel with Python the cell printed `🏁 Example1 Answer: Snacks|23 (expected 18)` |
| T-42 | The new buttons of the MEWC PiE tab (MAC-9, MAC-10) | `P`, `AG` and `H` have their names, the five large buttons have a macro and a picture Excel knows, and the kit diagram comes out of the workbook as the repo has it | **Passed in part**, Dec 29, 2026. Setup wrote 1,249 names in 79 cases, 237 of them for the three sheets, each pointing at A1 of the right sheet. In a made-up case with sheets named Prep, AG and Hints the names point at `_Prep`, `_AG` and `_Hints`. All 79 workbooks Setup saved kept the tab and the kit diagram. In hidden Excel: `P`, `AG` and `H` went to A1 of their sheets; in the bare template `P` went to Prep and `AG` did nothing; Excel has a picture for each of the five picture names and refuses an invented one; `kit_diagram_file` wrote a page equal to `docs/python-kit-diagram.html` without its two font lines, symbols included; Excel let `PythonResetRuntimeLicensed` and `PythonEditorLicensed` be pressed; and the macro behind the Debug button wrote the debug copy of T-40. `tools/check_template.py` compares the stored page with the repo and refuses one with a link to the web. **Not tested:** the buttons on screen, a click on one, the browser opening the page, and the editor pane showing, because Excel loads no ribbon while hidden. To look at in a visible Excel: the three small and five large buttons show with their pictures; Python Kit Diagram opens the page; Reset Python Runtime and Python Editor do what the Formulas tab does |
| T-43 | Colours in one place (COL-3 to COL-5), on all 79 practice cases against the v0.9 run | No values copy is left, every fill twin is named `<map>_fill`, the values of every map are read from its own sheet, and no legend word changes but by a changed rule | **Passed**, Dec 31, 2026. The 79 workbooks have 101 fill copies and no values copy, where v0.9 had 53 and 48: the number of tabs is the same. All 71 fill twins have their map's whole name, where 11 did not in v0.9. The words in the copies changed in one case: the 17 fills of Cyclus Fractus are colour names, Crimson to Abyss, where they were the numbers 1 to 17. The other differences are fills of cells that hold a value, which the values copy left out |
| T-44 | Names, sets and two-column tables (Names, Collections, Generated code), on all 79 cases | Each legend is named after its map, a set after its sheets, no range is loaded twice, and a two-column table is a Series only when its first column is a key | **Passed**, Dec 31, 2026. 34 tables in 25 cases are `<map>_legend`. Three sets are named after their sheets: `areas` twice (Area 1 to Area 25, and Area1 to Area64) and `layers`; the other 17 stand on one sheet, or on sheets that share no word. Bigger Portals has 12 maps keyed 1 to 11 and New Area, where it had 13 with sheet 5 twice, and no setup cell of the 79 reads a range twice. 145 of the 332 members of sets are keyed by their sheet name, against 101 of 307. Two of the 67 two-column lookups are now two columns of data: the weight classes of Powerlifting and the coin values of Vending Machine. `tools/score_blocks.py` gives the same 262 of 270 usable as v0.9 |
| T-45 | Level inputs and arguments (LVL-3, LVL-12 to LVL-14), on all 79 cases | A level cell reads other cells than in v0.9 only where a rule of v0.10 says so | **Passed**, Dec 31, 2026. 530 of the 539 level cells read the same cells. The nine: six levels of Lost Instructions take the game number first, and its Level 7 also reads Number in column M (its Level 5 has no inputs and read the game number already); The Grand Excel Fair Level 2 leaves out the remark in K; Origami Level 1 reads G and leaves out the picture from I on; World of Warcraft Level 3 takes the fills of its 12 input columns as `lfill`, named by the legend at J146:N146. 34 other cells differ only in argument names, which keep the last word of their header. Against the hand-built practice files 498 of 499 level cells match, where it was 497: Origami and the Fair now agree, and World of Warcraft Level 3 differs because the hand-built file has no fills |
| T-46 | Checks for a case without them (CASE-7), on all 79 cases | Only a case with an Answers sheet and no checks gets them, with the example's own pattern | **Passed**, Dec 31, 2026. Text Me Back gets 145: 140 games with the `EXACT` check of its example rows, and 5 bonuses with the usual check. The other 78 cases have their checks or no Answers sheet, and Setup wrote none there |
| T-47 | Everything Setup writes, and the kit changes (KIT-14 to KIT-16), run as Python | No cell fails, and the new lines print what they should | **Passed**, Dec 31, 2026. Outside Excel, all 1,012 setup, level and bonus cells of the 79 workbooks run without an error against the kit, with a stand-in for `xl()` that reads the saved values. 88 map prints have a `Values:` line, none longer than 400 characters, and 5 have the U+FE0F note. With functions typed in, the Lost Instructions cells gave `121\|22,6,4...\|4` for game, list and number, and the World of Warcraft cell gave the legend's words for the filled cells, such as `Tin` and `Thorium`. The kit's 67 tests pass on pandas 2.3.3 and 3.1.2, every example in the guide gives what the guide shows, and the diagram is current. In Excel with Python, hidden, on Tower Defense: the setup cell printed its `Values:` lines, with the legend's words for the fills (`Sand` 390, `Path` 127, `Water` 50); `XRng` from an `XAd`, a tuple and text each gave `C3:C3`; `counts` and `xcounts` gave the same lists as outside Excel; the stubs with the game number, with named inputs and with rows and fills, gave their answers; and the level cell as Setup wrote it gave its answers once a return value was typed in. Python in Excel had answered `#BLOCKED!` to a lone `1+1` right after the runs of T-43, as on Dec 15, and answered again about half an hour later. 12 made-up cases (6 plain, 3 with clashing sheet names, 3 with levels on their own sheets) are all right |

`tools/run_setup.ps1` runs the setup on every practice case with Excel hidden, on copies outside the case folders, `tools/compare_setup.py` does T-2, T-3 and the Python cells of T-13, and `tools/score_blocks.py` does T-4. Run all three after any change to the VBA. The other results come from one-time checks.

## What Excel does

Measured in Excel build 20625 on Dec 15, 2026, with Python cells written and edited from VBA.

| Situation | What happens |
|---|---|
| A formula of 8,192 characters | Works. At 8,193 the write fails with the misleading error "Out of memory" |
| A cell runs for 30 seconds | It stops with #TIMEOUT!. The limit is per cell: two 20-second cells in a row both finish |
| An error in one cell | Later cells still run, but names the failed cell had not reached yet do not exist |
| Automatic mode: an existing Python cell is edited, or a cell that `xl()` reads changes | Every Python cell runs again from the top, and all variables are cleared first |
| Automatic mode: typing in a cell no Python reads | Nothing runs |
| Partial mode: a Python cell is edited | Only that cell runs. It can use everything the cells above defined, and ordinary formulas that read its answers update |
| Partial mode: a cell above is edited, or an input changes | Cells below keep their old answers until they are edited or F9 is pressed. F9 clears the variables and runs everything |
| The kit | All its cells together take about 0.8 seconds per run |
| A Python cell gives None | It shows None, but 0 where the author formatted the cell with `0` |
| Excel is hidden (started by a script) | Python cells still calculate, and the setup's zoom and scroll are kept |
| Many workbooks calculated in a short time | Python cells showed #BLOCKED! after 55 workbooks in about 15 minutes, and still did 18 hours later, also in a new Excel. It worked again after about a day. Whether time or a change of account ended it is not known. About 60 workbooks in three hours, with pauses, did not bring it back. Blocked cells stay that way until they are recalculated |
| Python is blocked, and a level's Python cell is overwritten | Excel crashed in 8 of 10 tries, hidden and with no macro involved. With Python working, in none of 5. Save first when Python is blocked |
| A Python cell is the formula of a what-if table | It works in one table per workbook, with one or more formulas. In a second table every game silently gets the same wrong answer |
| A formula in a what-if table depends on a Python cell elsewhere | Every game but the current one shows #CALC! after a full recalculation, and stays that way |
| A sheet is copied after the last tab, and that tab is hidden | The copy lands before the last visible tab. A Hidden Feedback file ends in a hidden Answers sheet |
| `TRANSLATE(BAHTTEXT(SEQUENCE(500)),"th","en")` (Dec 18, 2026) | #BUSY! for about 25 seconds, then 500 results. 475 end in "baht only" and 25 in "baht exactly". The words are right and tens and units are hyphenated, but 7 of the 396 numbers with something after the hundreds have "and" (101, 102, 103, 301, 401 among them) and the other 389 have none. No longer used: since v0.4 the number words are plain values on `_nums` |
| A Python cell on a sheet between Prep and Case | It runs after the kit and before the level cells, so a name it makes is there for them |
| Versions | Python 3.12.4 on Linux, pandas 2.2.2, numpy 1.26.4 |

### What the editor shows of a cell's prints

Reported by Eric on Dec 26, 2026, from his own use of the Python editor. Microsoft does not document it, and it was not measured again here. The bonus cells print their name because of it (BON-4).

| Situation | What happens |
|---|---|
| The two parts of a cell in the editor | The result, which is the value of the last line, and the printed output are stored and refreshed separately |
| The result | Always current. Every run replaces it |
| A run prints something that shows | The printed output is replaced |
| A run prints nothing | The text of the run before stays. Printed output is only written over, never cleared |
| A run prints only spaces and line breaks | That counts as nothing, and the old text stays. Blank lines are kept only next to text that shows. `"\u200b"`, a zero-width space, counts as text that shows |
| A run ends in an error that is not caught | The error message takes the place of the printed output |
| The runtime is reset | Python starts again and everything recalculates, but the old printed text is still there. The editor holds it, not Python |

## Sample files

Five practice cases are built by hand in this format, each as a pair: the file the setup should leave, and the same file after an expert solve. They are in the case folders of Practice Set - 2027, which is not in this repo: case files belong to their authors.

| Case | Ready to solve | Solve complete | What it shows |
|---|---|---|---|
| 24 Hours of Le MEWC | `24 hours - template ready to solve.xlsm` | `24 hours - template solve complete.xlsm` | Two in-line tables loaded in their level cells. A fill map with a colour key (Track values) |
| A Bit of Music | `music - template ready to solve.xlsm` | `music - template solve complete.xlsm` | A table on the Case sheet above Level 1, loaded in the setup cell. No map |
| All Shapes and Sizes | `shapes - template ready to solve.xlsm` | `shapes - template solve complete.xlsm` | A collection of 26 fill maps with no colour key, so hex codes (Alphabet values). A value map with a fill copy (Numbers fills) |
| Ashfell | `ashfell - template ready to solve.xlsm` | `ashfell - template solve complete.xlsm` | Two in-line lookups. A fill map with 17 fills and no key (Map of Ashfell values). A level with a `row` argument and a level with two example rows |
| Axel the Elf | `axel - template ready to solve - Claude.xlsm` | `axel - template solve complete.xlsm` | One in-line lookup. A 10,000-row table. No map. A whole-column Current Score formula, cut back under CASE-5 |

| Check | Result |
|---|---|
| In Excel, on the 24 Hours ready-to-solve file | Comment-only bonus cells and the links to them display None. `=F33:F37` in F365 spills the five check icons. Hints lists all 18 hints |
| Outside Excel, all ten files | Every Python cell runs without error in an emulator, and each solve-complete file scores 1,250 of 1,250 |

The samples hold no VBA. Their Setup button has no macro, and the macros of MAC-1 to MAC-5 are absent. They carry the first version of the kit, in eight cells. Their block types and ranges came from Case Data Types v03, not from a classifier; the three 24 Hours blocks that needed hand correction there are marked uncertain on its _blocks sheet. ErrorLog lists the stages without timings.
