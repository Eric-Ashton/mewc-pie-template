# PiE template setup in VBA: requirements v01

Dec 15, 2026 · Eric Ashton

The setup is one VBA run that turns a case workbook into a "template ready to solve" file at the start of a round, with no AI tool involved. It keeps the EFL template's Prep inputs, import, row classification, AG sheet and Hints sheet. It replaces the level tabs with Python skeleton cells on the Case sheet, and it adds a pass that finds and names every table and map so the setup cell can load them.

The setup runs once, with no questions and no second pass. It makes its best guess at every table, map and level, and that guess is the starting point. Whatever it gets wrong is fixed afterwards in Python: delete the lines you do not like in the yellow cell and write your own.

## Purpose and scope

The measure of success is time. After the run, the first thing you type should be the body of `def l1`, with every table and map already loaded under a readable name.

| In scope | Out of scope |
|---|---|
| Prep inputs, validation, backup and Save As, as the EFL template does them today | Solving anything, or choosing how to solve it |
| Importing the case sheets and classifying each row of the Case sheet | Level tabs `_L1` to `_L7` and their alignment and links. The PiE template has none |
| Classifying every data block on every sheet as a table, lookup, map or something to ignore | The Python kit's code. It is written already, and the setup only places it on Prep |
| Colour work: reading legends, and making copies of maps whose meaning is in the fills | The LAMBDA library. The PiE template carries none |
| Writing the Python cells: the setup cell, a skeleton per level and a placeholder per bonus | A second pass. The setup is not re-run, and it has no settings for correcting its guesses |
| The bonus block at the bottom of the Case sheet, the AG sheet and the Hints sheet | Building DebugPython, guess-and-check and the level data table. The template must have them (MAC requirements), but they are not part of the setup run |
| An error log and stage timings, as today |  |

Writing Python cells from VBA is already proven. Your older module `python_code_writers.bas` writes working cells with `Range.Formula2 = "=PY(""code"", 1)"`, using `Chr(10)` for line breaks and 0 or 1 for the return type. Microsoft documents the same `=PY(python_code, return_type)` form for add-ins (PY function). Requirement PY-1 is therefore a short test of the details that module does not exercise, not a test of whether the approach works.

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
| Prep | Your inputs, the Setup button, the reference tables and the Python kit in A36 to A43 |
| Case | The author's sheet, plus one yellow setup cell, one Python skeleton cell per level, and the bonus block copied to the bottom |
| AG | One row per game across all levels, as in the EFL template |
| Hints | The hint tracker, as in the EFL template |
| The author's data sheets | Untouched, in their original order |
| One copy per colour map | `<sheet> values` for a fill map, and `<sheet> fills` for a value map that also has fills. Each copy sits after its original (COL-3, COL-5) |
| ErrorLog | Hidden. Errors, uncertain blocks and stage timings |
| _blocks | Hidden, and the last tab. A record of what the setup found: one row per block, then the colour legend. It is there for debugging and stays out of the way while solving |

The tabs end up in the order of this table. Prep is first because Python cells run sheet by sheet in tab order, and the kit has to run before the Case sheet.

## Run sequence

The run follows the order of `setup_workbook` in `setup_workbook_subs.bas`. Seven of its stages carry over, one is replaced, five are new and three subs are dropped. As today, every stage after the import is best-effort: a stage that fails logs its error and the run goes on, because a partly built template beats none.

| Step | Stage | EFL sub today | In the PiE setup |
|---|---|---|---|
| 1 | Check the three Prep inputs before anything is saved | `setup_inputs_valid` | Reused |
| 2 | Back up any existing model file, Save As, open the case read-only, copy its sheets in | `import_case` | Reused |
| 3 | Pin the Normal style and restore column widths | `set_normal_style` | Reused |
| 4 | Label every row of the Case sheet: instructions, level header, example, question, bonus | `classify_rows` | Reused. Its labels drive steps 8 to 11 |
| 5 | Find and classify every data block on every sheet | None | New (DATA requirements) |
| 6 | Read colour legends and build value copies of colour maps | None. `get_color` and the older WriteBackgroundColorRGB sub are starting points | New (COL requirements) |
| 7 | Place the Python kit on Prep | None | New (PY-2). The kit travels with the template, so this is a check, not a build |
| 8 | Write the yellow setup cell | None | New (SET requirements) |
| 9 | Write one skeleton cell per level | `create_level_worksheets`, `align_level_worksheets` | Replaced (LVL requirements) |
| 10 | Copy the bonus block to the bottom, link it, add placeholders and check copies, and cut the Current Score ranges back | None | New (BON requirements) |
| 11 | Build AG | `create_all_games_worksheet` | Reused, reading from the Case sheet only |
| 12 | Build Hints | `create_hints_sheet` | Reused |
| 13 | Order the tabs, write timings, hide ErrorLog and _blocks, land on the Case instructions | `order_worksheets`, `WriteTimingLog`, `show_case_instructions` | Reused |

Dropped: `create_level_worksheets`, `align_level_worksheets` and `create_internal_links`, which exist only to serve the level tabs.

## Requirements

Each requirement has an ID so it can be ticked off in testing. "Must" means the template is not usable without it. The rules behind the DATA and COL groups are in Detection rules, and the exact text of every generated cell is in Generated code.

### Python cells

| ID | Requirement | Priority |
|---|---|---|
| PY-1 | Python cells are written through `Range.Formula2` as `=PY("code", type)`, the way `python_code_writers.bas` does. A scratch test first settles what that module does not exercise: code of 8,000 characters, and double quotes and percent signs inside the code | Must |
| PY-2 | The kit cells sit on Prep in A36 to A43 and return Python objects. The setup checks they are present and that Prep is the first tab, because Python cells run sheet by sheet in tab order | Must |
| PY-3 | No generated cell exceeds the 8,192-character limit. A setup cell that would exceed 7,500 characters is split into a second cell directly below | Must |
| PY-4 | Level and bonus cells return Excel values. The setup cell returns a Python object | Must |
| PY-5 | Every Python cell is written by one helper. It takes plain Python text with ordinary double quotes, doubles them, wraps the text in `=PY("...", type)` and assigns it to `Formula2`. No other code writes a Python cell | Must |

### Prep and files

| ID | Requirement | Priority |
|---|---|---|
| PREP-1 | The three inputs are in C1 to C3 | Must |
| PREP-2 | The inputs are checked before anything else, with the same checks and messages as `setup_inputs_valid`. A wrong directory, a missing case file or a bad model file name stops the run with a message, and the workbook is left exactly as it was: nothing saved and nothing half built | Must |
| PREP-3 | An existing model file is backed up before it is overwritten, and the author's case file is opened read-only and never saved | Must |
| PREP-4 | The finished workbook contains no LAMBDA: no Lamb sheet, no defined name holding a LAMBDA, and no formula written by the setup that calls one | Must |
| PREP-5 | Prep has one button, Setup, which runs the whole sequence once. It is the form-control button already on your PiE Prep sheet, over P1 to S3. It is the only button in the template outside the guess-and-check sheets | Must |
| PREP-6 | The model file is saved with calculation set to automatic, so it opens that way the next time | Must |
| PREP-7 | The setup asks no questions and has no settings beyond the three inputs | Must |

### Case sheet

| ID | Requirement | Priority |
|---|---|---|
| CASE-1 | `classify_rows` gives the same labels as today, including its handling of other languages, merged cells, error cells and protected sheets | Must |
| CASE-2 | For each level the setup records the header row, the example row, the first and last game row, the input columns, and the columns for points (D), answer (E) and check (F) | Must |
| CASE-3 | Input columns run from G to the last column used in the level's game rows. Their header texts are kept for naming | Must |
| CASE-4 | A level whose inputs are not a single block from G is flagged, and its skeleton uses the zip form | Should |
| CASE-5 | The Current Score formula stops at the last game row of the last level. The setup finds the formula under the "Current Score" label and checks every range in it. A range that runs further down, or that names a whole column, is cut to end at that row. Without this the bonus block copied to the bottom is counted a second time. Axel the Elf has such a formula, `=SUMPRODUCT(--(F:F=1),D:D)` | Must |

### Data blocks

| ID | Requirement | Priority |
|---|---|---|
| DATA-1 | Every visible sheet except Prep, AG, Hints, ErrorLog, _blocks and any Answers sheet is scanned and split into blocks separated by blank rows and columns | Must |
| DATA-2 | Each block gets one of the types in Case Data Types v03: Record table, Lookup, Cross-tab, List, Text, Table collection, Map, Map collection, Example or Ignore | Must |
| DATA-3 | Each block gets a scope: whole case, intro (on the Case sheet above Level 1), or in-line in Level n when it sits on the Case sheet within that level's instruction rows | Must |
| DATA-4 | The result is written to a hidden sheet named _blocks, the last tab, one row per block: sheet, range, type, scope, variable name, the cell that loads it, attributes, where the name came from and a confidence flag. Under it sits the colour legend: map, fill, what was written in the copy, and cell count. Level and bonus rows have no variable name, because no variable holds a whole level table: a level is reached through its function and its games list, and answers across levels are read from AG. The sheet is a record for reading and for testing the VBA | Must |
| DATA-5 | Values are read into arrays one block at a time, never cell by cell, so the scan stays fast on sheets of 60,000 cells | Must |

### Colour

| ID | Requirement | Priority |
|---|---|---|
| COL-1 | Each map is marked as a fill map (mostly fill, with few or no values), a value map with fills, or a plain value map, with its number of distinct fills | Must |
| COL-2 | Colour keys are found: small blocks whose key cells carry fills that also occur in a map | Must |
| COL-3 | Each fill map gets a value copy: a copy of the map's whole sheet, named `<sheet> values` and placed after it. Every filled map cell with no value of its own holds the legend meaning of its fill. When no legend matches, it holds the fill's hex code as text with a leading #, such as `#156082`. A cell that already holds a value keeps it. Addresses match the original, and the fills stay | Must |
| COL-4 | The setup cell loads the value copy, not the original, for a fill map | Must |
| COL-5 | A value map in which only some cells are filled, or which has more than one fill, also gets a fill copy: a copy of its sheet named `<sheet> fills`, in which each filled map cell holds the hex code of its fill and every other map cell is empty. It is loaded as `<name>_fill` | Should |
| COL-6 | Fills are read as displayed, so conditional formatting counts. Font colour is not read | Should |

### Setup cell

| ID | Requirement | Priority |
|---|---|---|
| SET-1 | The setup cell goes in column B, in the blank row under the "Questions" label and above Level 1, with a yellow fill. This is where the practice files have it | Must |
| SET-2 | It holds one group of lines per block whose scope is whole case or intro and whose type is Record table, Lookup, Cross-tab, List, Text, Table collection, Map or Map collection. Blocks come in tab order | Must |
| SET-3 | Each group ends with a `print` naming the kind, the variable and its headers, keys or shape, as the practice files do | Must |
| SET-4 | Maps are written as `XMap(xl(range), "first cell")`, and map collections as a dict of them. A table collection is a dict of tables | Must |
| SET-5 | Example and Ignore blocks produce no code. They appear only on the Blocks sheet | Must |
| SET-6 | Variable names follow the naming rules: 6 to 12 characters as the aim, up to 15 sooner than under 6 and never more than 15, whole words, and a numeral on a duplicate. They never equal a Python keyword or built-in, a kit name, `l1` to `l9`, or a `games` or `picks` name | Must |

### Level skeletons

| ID | Requirement | Priority |
|---|---|---|
| LVL-1 | Each level gets one Python cell in column E on its first game row, so the answers spill down the level's answer cells | Must |
| LVL-2 | The cell starts with `#Level n`, then loads any in-line tables (LVL-9), then reads the example row into example variables | Must |
| LVL-3 | A level with one to three input columns gets one named argument per column, named from the column header by the naming rules. A level with four or more gets a single `row` argument | Must |
| LVL-4 | Then come `@xrun`, `def ln(...):`, an empty `return`, and a `print` of the function on the example | Must |
| LVL-5 | The cell ends with `gamesN`, `picksN` and `picksN`, with every answer wrapped in `xround` | Must |
| LVL-6 | `gamesN` is a column read with `[0]` for one input column and `.values` for several | Must |
| LVL-7 | A level with no example row uses its first game row as the example. A level with several example rows prints the function over all of them | Must |
| LVL-8 | The level's answer cells are confirmed empty before the cell is written, so the spill cannot be blocked | Must |
| LVL-9 | A block whose scope is in-line in Level n is loaded in that level's cell, directly under `#Level n` and above the example lines, with the same lines and `print` it would have had in the setup cell | Must |

### Bonus block

| ID | Requirement | Priority |
|---|---|---|
| BON-1 | Bonus rows are the rows above Level 1 whose label is "Bonus" or "Trivia" plus a number or letter, with points in D and an empty answer cell in E | Must |
| BON-2 | The bonus block, with its title and header rows, is copied in columns B to F with its formats to the bottom of the Case sheet, below the last level | Must |
| BON-3 | Each answer cell at the top becomes a link to its copy: E33 holds `=E365` in 24 Hours of Le MEWC | Must |
| BON-4 | Each answer cell in the bottom copy is a Python cell holding only a comment made from the case's own label: `#Bonus A` where the case says Bonus A, `#Bonus 1` where it says Bonus 1. All of them are then listed in the Python editor from the start. The cell and the link above it display None until the bonus is solved | Must |
| BON-5 | The first check cell of the bottom copy holds a formula that spills the top check cells, `=F33:F37` in F365 for 24 Hours of Le MEWC. The bottom check cells carry the same format as the top ones, including the conditional format that draws the check and X icons | Must |
| BON-6 | The bottom copy keeps the question text, so each bonus can be read where it is coded | Should |

### AG and Hints

| ID | Requirement | Priority |
|---|---|---|
| AG-1 | AG is built as today: one row per game from every row labelled as a level question, with the answer looked up from Case column E by game number within its level | Must |
| AG-2 | AG needs no level tab. It reads the Case sheet, where the answers now arrive as spilled Python results | Must |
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
| MAC-1 | DebugPython, as specified in Plans for PiE Template: a VBA sub on Ctrl+Shift+Q. With a Python cell selected, it writes a debug copy of that cell's code into the cell above it, or into the first empty cell going straight up. The copy puts the whole code inside a traceback `try` block, so an error anywhere in the cell is reported, not only one inside the level function. Inside the level function it adds a `print` after each assignment and before each `return`, showing the line and the values in it. The line holding the list comprehension is commented out, so the prints cover one game; uncommenting it gives every game. The `gamesN` and `picksN` lines stay as they are | Must |
| MAC-2 | Ctrl+Shift+Q is the only keyboard shortcut in the template. The four EFL shortcuts are removed. Their subs may stay in the workbook as backup | Must |
| MAC-3 | Guess-and-check keeps its two entry points, `create_gc_sheet` and `create_gc_sheet_alt`, and its feedback buttons. It is started from the Case sheet with one cell selected inside a level's table, and it builds its sheet for that level. It does not need a level tab | Must |
| MAC-4 | The level data table works as in the current template: `create_MEWC_level_table` builds its what-if sheet from a level's input range selected on the Case sheet | Must |
| MAC-5 | DebugPython, guess-and-check and the level data table do not call a LAMBDA | Must |

### VBA modules

What happens to each module of the EFL template.

| Module | In the PiE template |
|---|---|
| `button_subs` | Deleted. Setup is the only button outside the guess-and-check sheets |
| `formula_shortcuts` | Replaced. It binds one shortcut, Ctrl+Shift+Q for DebugPython. The four EFL shortcuts are removed, and their subs can stay as backup |
| `gc_buttons` | Kept |
| `guess_and_check` | Kept, and revised to start from the level selected on the Case sheet (MAC-3) |
| `maze_solver_color` | Kept as backup |
| `setup_workbook_subs` | Edited for the PiE structure: no level tabs, AG and Hints kept, and everything in this document |
| `sync_template_from_repo` | Edited for the new repo workflow, when that workflow is set |
| `table_maker` | Kept as backup |
| `utility_functions` | Kept, mostly as backup |
| `utility_subs` | Kept, mostly as backup |

## Where the best guess can be wrong

The practice templates were not built by rules alone, and the VBA will not match them by rules alone. Three parts had human or AI judgement in them: the block types came from Case Data Types v03, where 265 of the 955 rows were viewed or corrected by hand; the argument names of each level were chosen case by case; and three cases needed a one-off fix (level ranges in Origami and Lake Constance, input columns in Lost Instructions).

So the goal is a good first guess, made once. The yellow cell and the level cells are ordinary Python, so a wrong line is deleted or rewritten like any other code, with no need to run the setup again.

| Decision | Why a rule falls short | What the setup does | If it is wrong |
|---|---|---|---|
| Map or table | A grid of numbers with a label row looks like both | Follows the detection rules, and logs the block as uncertain when the two best scores are close | Delete its lines in the yellow cell and load the range your way |
| Variable names | Titles can be long, repeated, missing or generic | Cuts them to 6 to 15 characters and numbers duplicates | Use the name as given, or rename it in the yellow cell |
| Argument names for a level | Input headers can be blank, repeated or a sentence | Uses a single `row` argument whenever a header gives no name | Edit the `def` line and the example lines |
| Which columns are inputs | An author can park hidden answers or notes to the right of the inputs. Lost Instructions does | Takes columns from G up to the first gap wider than two columns | Edit the range in the example line and in the `gamesN` line |
| What a fill means | A map can use colour with no legend anywhere | Writes the fill's hex code in the copy | Compare against the hex code in Python, or turn the codes into words with a dict |
| Repeated blocks | "The same table on 64 sheets" needs the sheets compared with each other | Makes a collection when three or more sheets share a used range, or several equal blocks sit side by side | Load the members you need yourself |
| Example or data | A worked example looks exactly like data | Ignores a block whose title or sheet name contains "Example" | Load it yourself if you need it |
| Meaning in font colour, borders or pictures | None of these reach `xl()` | Does not read them | Read them by eye |

## Acceptance

The practice set already holds the expected answers for most of these tests: 77 delivered templates and the 955 classified blocks of Case Data Types v03, which covers 73 cases.

| ID | Test | Pass when |
|---|---|---|
| T-1 | The PY-1 scratch test | A VBA-written cell holding 8,000 characters, double quotes and a percent sign calculates |
| T-2 | Level cells on all 77 cases | Each level's cell address, example range and games range equal those in the delivered practice template |
| T-3 | Bonus rows on all 77 cases | The same bonus answer cells are found as in the delivered template |
| T-4 | Block types on the 265 hand-checked or viewed rows of Case Data Types v03 | Type and range agree on at least 90% of the Tables and Grids rows, and every miss is listed with its reason |
| T-5 | The setup cell in Excel, all 77 cases | It runs with no error and prints one line per loaded block |
| T-6 | Value copies on three fill maps checked by eye, starting with the Track sheet of 24 Hours of Le MEWC | Every cell of the copy holds the legend meaning of the original cell's fill |
| T-7 | The bonus block | Top links, placeholder cells and the spilled check copies are present and formatted on every case |
| T-8 | AG and Hints | Same rows and values as the EFL template produces for the same case |
| T-9 | One case in all three file kinds | The generated Python cells are identical |
| T-10 | Timing | The slowest practice case finishes within 15 seconds |
| T-11 | Bad inputs: a wrong directory, a missing case file, a bad model file name | A message appears, and the workbook is unchanged and unsaved |
| T-12 | Reopening the saved model file | Calculation is automatic |
| T-13 | The five sample cases | The VBA's output has the same Python cells, names and added sheets as the hand-built ready-to-solve files |
| T-14 | Current Score on all 77 cases, with every answer correct | The score equals the case's maximum, with no bonus counted twice |

T-2 to T-4 can run unattended from a test macro that loops over the practice folders. T-5 onwards need Excel with Python and someone looking.

## Sample files

Five practice cases are built by hand in this format, each as a pair: the file the setup should leave, and the same file after an expert solve. They are in the case folders of Practice Set - 2027.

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

The samples hold no VBA. Their Setup button has no macro, the macros of MAC-1 to MAC-5 are absent, and PY-1 is untested. Their block types and ranges came from Case Data Types v03, not from a classifier; the three 24 Hours blocks that needed hand correction there are marked uncertain on its _blocks sheet. ErrorLog lists the stages without timings.
