# Python kit user guide

The kit is the pre-made Python that the template loads before you solve. It lives in the cells of the Prep sheet from A36 down, one cell per file in [`kit/`](../kit), and each of those cells shows the names it gives you. Every name starts with `x` (functions) or `X` (classes and constants), so nothing collides with your own names.

This guide follows the kit: when a function is added or changed, the guide changes in the same commit. A test fails if a kit name is missing here, and it runs every example below that has a `# →` result.

For the whole kit on one page, open `python-kit-diagram.html`, which sits beside this guide, in a browser. It is a class diagram: a box for each class with its data and a block for each method, and a box for each function, with the data types of the arguments and of the result.

- [How the kit is put together](#how-the-kit-is-put-together)
- [Tables: copy-on-write](#tables-copy-on-write)
- [Rounding](#rounding)
- [Directions and arrows](#directions-and-arrows)
- [Cell addresses and ranges](#cell-addresses-and-ranges)
- [Maps](#maps)
- [Routes and regions on a map](#routes-and-regions-on-a-map)
- [Routes between anything](#routes-between-anything)
- [Text and lookups](#text-and-lookups)
- [Lists, routes as text, small maps, tours](#lists-routes-as-text-small-maps-tours)
- [Games that fail: @xrun](#games-that-fail-xrun)
- [Debug copies](#debug-copies)
- [Number words and primes: the _nums sheet](#number-words-and-primes-the-_nums-sheet)

## How the kit is put together

The kit has three kinds of names. Which kind a name is tells you how to use it.

| Kind | Spelled | How you use it | Names |
|---|---|---|---|
| Function | `xname` | On its own: `xdist("C3", "F5")` | `xround` `xdir` `xarrow` `xcol` `xdist` `xhit` `xpath` `xchars` `xnums` `xroman` `xdie` `xapprox` `xblank` `xflat` `xcounts` `xmoves` `xgrid` `xtour` `xrun` `xdebug` |
| Class | `XName` | You make an object once, then call its methods after a dot: `maze = XMap(...)`, then `maze.find("#")` | `XAd` `XRng` `XMap` `XCosts` |
| Ready-made value | `XNAME` | You read it, or set it | `XARROWS` `X4` `X8` `XWORDS` `XALT` `XSEEN` `XKNIGHT` `XHEX` `XBUDGET` `XBEGAN` `XDEPTH` `XPRINTS` |

A name with a dot in front of it in this guide, like `.costs` or `.near`, is a method: it exists only on an object of its class, so you write `maze.costs("C3")` and never `costs("C3")`. `XStop` is the error a debug copy raises when it has printed enough.

The four classes:

| Class | What one object is | How you get one | What its methods give back |
|---|---|---|---|
| [`XAd`](#cell-addresses-and-ranges) | One cell address | `XAd("C3")`. You seldom need to: see below | An `XAd`, or a list of them |
| [`XRng`](#cell-addresses-and-ranges) | One range | `XRng("B4:C5")` | An `XRng`, or a list of `XAd` |
| [`XMap`](#maps) | A block of cells that knows where it sits on the sheet | `XMap(xl("$C$3:$F$5"), "C3")`. Setup writes this line for each map it finds | Values, `XAd`s, lists of `XAd`, new `XMap`s, and from `.costs` an `XCosts` |
| [`XCosts`](#routes-and-regions-on-a-map) | The result of a route search: the least cost to every place reached | You never make one yourself. `maze.costs(...)` and `xpath(...)` give you one | Costs as numbers, and routes as lists |

### An address can be text, a tuple or an XAd

Wherever the kit asks for an address (the arguments named `spot`, `start`, `goal`, `avoid`, `first`, `second` and `origin`), you can give any of these:

- text as the sheet writes it: `"C5"`, and also `"$C$5"` or `"Case!C5"`
- a tuple `(row, col)`: `(5, 3)`. The row comes first, as in numpy, so this is not (x, y)
- an `XAd`

So you never have to wrap an address yourself. What the kit gives back is always an `XAd`, which prints as `C5` and still works as the tuple `(5, 3)`.

```python
maze = XMap([["S", ".", "#", "."],
             [".", ".", "#", "."],
             [".", ".", ".", "E"]], "C3")
maze["C5"], maze[(5, 3)], maze[XAd("C5")]       # → ('.', '.', '.')
maze.near("C5") == maze.near((5, 3)) == maze.near(XAd("C5"))    # → True
spot = maze.find("E")[0]
spot, type(spot).__name__                       # → (F5, 'XAd')
spot == "F5", spot == (5, 6), spot.row, spot.col    # → (True, True, 5, 6)
```

Text works for looking up in a map, in an `XCosts`, and in a list. Only a plain Python set or dictionary that you made yourself with `XAd`s in it needs a tuple or an `XAd`:

```python
seen = {XAd("C5")}
"C5" in seen, (5, 3) in seen, XAd("C5") in seen     # → (False, True, True)
"C5" in [XAd("C5")]                                 # → True
```

The same goes for ranges: `"D3:E4"`, the tuple `(top, left, bottom, right)` or an `XRng`.

## Tables: copy-on-write

The first kit cell turns on `pd.options.mode.copy_on_write`. A piece of a table is then its own table: writing to the piece never changes the table it came from. pandas 3 always works this way.

```python
table = pd.DataFrame({"name": ["Ann", "Bo", "Cy"], "score": [4, 5, 6]})
piece = table[table.score > 4]
piece["score"] = 0
table.score.tolist()                         # → [4, 5, 6]
table.loc[table.score > 4, "score"] = 0      # the way to change the table itself
table.score.tolist()                         # → [4, 0, 0]
```

Three things to know:

- `df["col"][mask] = value` and `df["col"].fillna(0, inplace=True)` do nothing. Write `df.loc[mask, "col"] = value` and `df["col"] = df["col"].fillna(0)`.
- `grid = xl("C3:F5").values` cannot be written to when the table is all text or all numbers: `grid[0, 0] = "#"` stops with "assignment destination is read-only". Take `xl("C3:F5").values.copy()`, or use an [`XMap`](#maps), which makes its own copy.
- `other = table` is still the same table under two names, and a function that adds a column to the table it is given still changes that table.

## Rounding

`xround(x, n=0, mode="n")` rounds the way Excel does. Python's own `round(2.5)` gives 2; `xround` gives 3, and it removes float noise first. Setup wraps every answer in it. Anything else that is not a number passes through unchanged.

```python
xround(2.5)                 # → 3.0
xround(-2.5)                # → -3.0
xround(1.005, 2)            # → 1.01
xround(100 * 1.16)          # → 116.0
xround(7.21, 1, "c")        # → 7.3
xround(7.29, 1, "f")        # → 7.2
xround("n/a")               # → 'n/a'
```

`mode` is `"n"` for nearest, `"f"` for floor and `"c"` for ceiling.

An address comes back as its text. So when the answer of a level is a cell, each game spills `B3` into one cell. Without this, Excel would spill an `XAd` as two numbers, its row and its column.

```python
xround(XAd("B3"))           # → 'B3'
xround(XAd("B3").go("→", 2))    # → 'D3'
xround(XRng("B4:C5"))       # → 'B4:C5'
```

## Directions and arrows

A direction is a step `(rows, cols)`: up is `(-1, 0)`, right is `(0, 1)`.

| Name | What it is |
|---|---|
| `X4` | The four steps up, right, down, left |
| `X8` | The eight steps, clockwise from up |
| `XARROWS` | The eight standard arrows `↑↗→↘↓↙←↖`, in the same order |
| `XALT` | About 300 other arrows, triangles and pointing hands, grouped by the standard arrow they mean |
| `XWORDS` | The codes and words `xdir` knows: U, UP, N, NORTH, UR, NE, R, RIGHT, E, EAST, DR, SE and so on |
| `XSEEN` | The kit's own memory of directions it has worked out. Leave it alone |

`xdir(way, turn=0)` turns any of these into a step. `turn` is in eighths of a turn clockwise: 2 is a right turn, 4 is back, -2 is a left turn.

```python
xdir("→")                   # → (0, 1)
xdir("⮕")                   # → (0, 1)
xdir("NE")                  # → (-1, 1)
xdir("left")                # → (0, -1)
xdir("↑", 2)                # → (0, 1)
xdir((3, 0))                # → (3, 0)
```

`xarrow(way, turn=0)` gives the standard arrow. It takes the same things, and also the difference between two cells.

```python
xarrow("S")                 # → '↓'
xarrow("👉")                # → '→'
xarrow("↑", -2)             # → '←'
xarrow((5, -5))             # → '↙'
```

Arrows with no single direction, such as `↔`, `↕`, `↻` and `↺`, are not directions: `xdir` raises a `KeyError` for them.

## Cell addresses and ranges

`xcol` changes column letters to a number and back.

```python
xcol("AA")                  # → 27
xcol(27)                    # → 'AA'
```

`XAd` is a cell address. It is the tuple `(row, col)` and the text `"C3"` at once, so it works as a dictionary key, sorts, and compares with either form.

```python
spot = XAd("C3")
spot                        # → C3
tuple(spot)                 # → (3, 3)
spot.row, spot.col          # → (3, 3)
spot == "C3", spot == (3, 3)    # → (True, True)
XAd(3, 3)                   # → C3
spot + "→"                  # → D3
spot.go("↓", 4)             # → C7
XAd("F5") - spot            # → (2, 3)
spot.near()                 # → [B2, C2, D2, B3, D3, B4, C4, D4]
spot.near(diag=0)           # → [C2, B3, D3, C4]
spot.walk("→→↓")            # → [C3, D3, E3, E4]
```

The methods of an `XAd` know nothing about a map. They work on the sheet as a whole:

- `.go(way, steps=1)` gives the address `steps` away. `spot + way` is one step.
- `.near(size=1, diag=1)` lists the addresses around a cell: `diag=1` is a square, `diag=0` a diamond, `size` how far out. Addresses off the top or left of the sheet are left out.
- `.walk(moves)` lists the addresses visited following a route, starting with the cell itself. Nothing stops it.

An `XMap` has methods with the same three names that take the address as their first argument and stay on the map: see [Maps](#maps).

`xdist(first, second, diag=1)` is the distance between two addresses or two points: `diag=1` counts a diagonal step as one (chessboard), `0` counts rows plus columns (taxicab), `-1` is the straight line.

```python
xdist("C3", "F5")           # → 3
xdist("C3", "F5", 0)        # → 5
xround(xdist("C3", "F5", -1), 3)    # → 3.606
```

`XRng` is a range: the tuple `(top, left, bottom, right)` and the text `"B4:C5"`.

```python
box = XRng("B4:C5")
box                         # → B4:C5
tuple(box)                  # → (4, 2, 5, 3)
box.shape                   # → (2, 2)
"C4" in box                 # → True
box.go("→", 2)              # → D4:E5
box.grow(down=1, right=1)   # → B4:D6
box.cells()                 # → [B4, C4, B5, C5]
XRng("C5", "B4")            # → B4:C5
XRng("C3"), XRng(XAd("C3")), XRng((3, 3))      # → (C3:C3, C3:C3, C3:C3)
```

One address makes a range of one cell, in any of the three spellings an address has. So a method that wants a range also takes the address you already hold: `maze[XRng(spot)]` is a map of that one cell.

## Maps

`XMap` is a block of cells that you address the way the sheet does. Give it the values and the address of its top-left cell:

```python excel
maze = XMap(xl("Maze!C3:F5"), "C3")
```

Setup writes lines like this one for every map it finds. The examples below use the same map typed in:

```python
maze = XMap([["S", ".", "#", "."],
             [".", ".", "#", "."],
             [".", ".", ".", "E"]], "C3")
maze["C3"]                  # → 'S'
maze["F5"]                  # → 'E'
maze["Z9"] is None          # → True
"D4" in maze                # → True
maze.rng                    # → C3:F5
maze.shape                  # → (3, 4)
maze.find("#")              # → [E3, E4]
maze.find(lambda value: value in "SE")      # → [C3, F5]
maze.cells()[:3]            # → [(C3, 'S'), (D3, '.'), (E3, '#')]
maze.counts()               # → [('.', 8), ('#', 2), ('S', 1), ('E', 1)]
```

`.counts()` is the first thing to look at in a new map: each value that stands in it with the number of cells that hold it, most common first, blanks left out. Text keeps its quotes, so you see whether a cell holds the number `1` or the text `'1'`. Setup prints this list under a map that has 12 different values or fewer.

A cell off the map reads as `None`, so you rarely have to test for the edge. Writing works the same way, and a range gives a smaller map that keeps its addresses:

```python
board = maze.copy()
board["D3"] = "x"
board["D3"], maze["D3"]     # → ('x', '.')
part = maze["D3:E4"]
part.rng                    # → D3:E4
part.a.tolist()             # → [['.', '#'], ['.', '#']]
board["C5:D5"] = "~"
board.a[2].tolist()         # → ['~', '~', '.', 'E']
```

| Name | What it gives |
|---|---|
| `.a` | The values as a numpy array, blanks as `None`. Everything numpy can do with it also works on the map itself: `maze.shape`, `maze.T`, `maze.tolist()` |
| `.df` | The values as a table with the sheet's column letters and row numbers. `XMap(table)` reads such a table back with its addresses |
| `.rng` | The map's range, as an `XRng` |
| `.num(fill=0)` | The values as numbers, with `fill` where a cell holds no number |
| `.copy()` | A separate map |
| `.cells()` | `(address, value)` for every cell that is not blank, row by row |
| `.table(blanks=False, **layers)` | A DataFrame with one row per cell that is not blank. See [A map as a table](#a-map-as-a-table) |
| `.counts()` | `(value, count)` for each different value, most common first, blanks left out |
| `.find(what)` | The addresses whose value equals `what`, or passes the test `what(value)` |
| `.box(range)` | The part of a range that lies on the map. `maze["D3:E4"]` uses it |

### A map as a table

`.table()` gives the map as a DataFrame with one row per cell that is not blank, and the columns `ad`, `row`, `col` and `value`. `ad` is the address as text. Use it when you want pandas to filter, sort or group the cells.

```python
tiles = XMap([[3, None, 5],
              [2, 4, None]], "F4")
tiles.table().values.tolist()       # → [['F4', 4, 6, 3], ['H4', 4, 8, 5], ['F5', 5, 6, 2], ['G5', 5, 7, 4]]
```

A second map that you pass by name becomes one more column, lined up by address. This is how a cell's value and its fill colour get into one row:

```python
fills = XMap([["red", None, "blue"],
              ["blue", "red", None]], "F4")
both = tiles.table(colour=fills)
list(both.columns)                  # → ['ad', 'row', 'col', 'value', 'colour']
both[both["colour"] == "red"]["ad"].tolist()        # → ['F4', 'G5']
both.groupby("colour")["value"].sum().to_dict()     # → {'blue': 7, 'red': 7}
```

You choose the name of the extra column, and you can pass several maps. A cell that is blank on the map itself is left out even when another map has something there. `blanks=True` keeps every cell:

```python
len(tiles.table(blanks=True))       # → 6
```

`.cells()` gives the same cells as `(address, value)` pairs, which is handier in a loop.

Moving around:

```python
maze.near("C3")             # → [D3, C4, D4]
maze.near("C3", diag=0)     # → [D3, C4]
maze.go("C3", "→")          # → D3
maze.go("C3", "↑") is None  # → True
maze.go("C3", "↑", wrap=True)       # → C5
maze.ray("C5", "→")         # → [D5, E5, F5]
maze.ray("C3", "→", stop="#")       # → [D3]
maze.ray("C3", "→", stop="#", last=True)    # → [D3, E3]
```

All three are methods of the map, and `spot` can be text, a tuple or an `XAd`:

- `.near(spot, size=1, diag=1)` gives a list of `XAd`: the cells around `spot` that are on the map. It looks only at where the cells are, never at what they hold, so a wall is a neighbour too. It is `XAd.near` without the cells off the map.
- `.go(spot, way, steps=1, wrap=False)` gives one `XAd`, the address `steps` away, or `None` off the map. `wrap=True` comes back in on the other side.
- `.ray(spot, way, stop=None, last=False)` gives a list of `XAd`: the cells from the next one out to the edge. It stops before the first value that is in `stop` or passes `stop(value)`; `last=True` keeps that cell.

Turning, mirroring and sliding give new maps with the same top-left address:

```python
small = XMap([[1, 2], [3, 4]])
small.rot().a.tolist()              # → [[3, 1], [4, 2]]
small.rot(-1).a.tolist()            # → [[2, 4], [1, 3]]
small.flip("|").a.tolist()          # → [[2, 1], [4, 3]]
small.flip("-").a.tolist()          # → [[3, 4], [1, 2]]
small.flip("\\").a.tolist()         # → [[1, 3], [2, 4]]
small.shift("→").a.tolist()         # → [[None, 1], [None, 3]]
small.shift("→", wrap=True).a.tolist()      # → [[2, 1], [4, 3]]
small.shift("↓", fill=0).a.tolist()         # → [[0, 0], [1, 2]]
float(small.num().sum())            # → 10.0
```

- `.rot(turns=1)` makes quarter turns clockwise; a negative number turns the other way.
- `.flip(mirror)` mirrors in a line drawn as `|`, `-`, `\` or `/`. `↔` and `↕` work too.
- `.shift(way, steps=1, fill=None, wrap=False)` slides every value. Values pushed off the edge are lost unless `wrap=True`.

`xhit(rule, value)` is the test the map functions use for `block`, `only`, `stop` and `what`: `rule` is a text of single characters, a list or set of values, or a function.

```python
xhit("#~", "#"), xhit(["Water", "Rock"], "Water"), xhit(lambda value: value > 3, 5)     # → (True, True, True)
```

### What Setup loads with a map

Setup writes up to three names for a map on a sheet named Yard:

| Name | What it holds |
|---|---|
| `yard` | The cell values, as text and numbers. Colours are never mixed into it |
| `yard_fill` | A second map of the same cells with what each fill means: the word the case's legend gives it, or its hex code such as `#A9D08E` when no legend names it. It is there only when the fills say something the values do not. A map in which no cell holds a value is loaded only as `yard_fill` |
| `yard_legend` | The table that explains the map, when there is one: the colour key, or a table on the map's sheet whose keys stand in the map. A second one is `yard_legend_2` |

The two maps share their addresses, so `yard_fill["C5"]` is the colour of the cell whose value is `yard["C5"]`, and `yard.table(colour=yard_fill)` puts both in one row.

A set of sheets with the same map on each is one dictionary, keyed by sheet name and named after what the sheets are called: `areas["Area 3"]["C5"]`, with `areas_fill` beside it. `xcounts(areas)` counts across all of them.

Under a map that holds 12 different values or fewer, the setup cell also prints the `Values:` line, which is `yard.counts()`.

**Symbols with a hidden character.** Some emoji are stored as two characters: the symbol and U+FE0F, which only tells the screen to draw it in colour. A snowflake typed on the keyboard has no such character, so it does not equal the one in the map. Setup prints a note under a map that holds such symbols. Copy the symbol from the sheet, or take the character off before comparing:

```python
lake = XMap([["\u2744\ufe0f", "\u26c4"]], "A1")
len(lake["A1"])                             # → 2
lake["A1"] == "\u2744"                      # → False
lake["A1"].replace("\ufe0f", "") == "\u2744"       # → True
```

Setup leaves the character in the map on purpose: the same symbols often stand in a level's inputs and in the legend, which `xl()` reads as they are, and all of them still match each other.

## Routes and regions on a map

Four more methods of `XMap` move over the map by what the cells hold. With `.near` from the section above, these are the ones that are easy to mix up:

| You write | What it does | What you get |
|---|---|---|
| `maze.near("C3")` | Looks one step around a cell. Checks nothing but the edge of the map | A list of `XAd` |
| `maze.walk("C3", "→→↓")` | Follows a route that you give, move by move | A list of `XAd`: the cells visited, in order |
| `maze.costs("C3", block="#")` | Searches for the cheapest way from a start to every cell it can reach | An `XCosts` |
| `maze.fill("D3")` | Finds every cell joined to one cell through the same value | A list of `XAd` |
| `maze.groups("#")` | Finds every connected region | A list of lists of `XAd` |

Three words look alike here and are different things:

- `.costs(...)` is the method that runs the search.
- `XCosts` is the class of what `.costs` gives back. You never write `XCosts(...)` yourself.
- `cost=` is one argument of `.costs`. It says what a single step costs.

### .costs and its result

```python
reach = maze.costs("C3", block="#")
type(reach).__name__        # → 'XCosts'
reach["F5"]                 # → 5
reach.route("F5")           # → [C3, D3, D4, D5, E5, F5]
"E3" in reach               # → False
reach.get("E3", -1)         # → -1
len(reach)                  # → 10
reach.nearest(["F3", "F5"]) # → F5
```

`reach` is only a name chosen for this guide. The object is an `XCosts`: a dictionary with one entry per cell that can be reached, the address as its key and the least cost of getting there as its value. On top of what a dictionary does, it takes addresses as text or tuples and has three methods:

| On the result | What it gives |
|---|---|
| `reach["F5"]` | The least cost to F5, as a number. An error if F5 cannot be reached |
| `reach.get("F5", default)` | The same, or `default` if F5 cannot be reached |
| `"F5" in reach` | Whether F5 can be reached |
| `len(reach)`, `list(reach)`, `reach.items()` | As for any dictionary. The keys are `XAd`s, and the start is among them at cost 0 |
| `reach.route("F5")` | The cells on the cheapest way from the start to F5, both ends included, as a list of `XAd`. The number of steps is `len(...) - 1` |
| `reach.nearest(["F3", "F5"])` | The one of several goals that is cheapest to reach, as an `XAd`, or `None` if none can be reached |
| `reach.prev` | A plain dictionary with the step before each cell on its cheapest way |
| `reach.key("F5")` | How it reads a key: address text becomes an `XAd`, anything else stays as it is |

One call to `.costs` answers every question from the same start, so keep the result in a variable when a level asks about several goals.

The arguments of `.costs(start, goal=None, block=None, only=None, cost=None, diag=0, avoid=(), ways=None)`:

| Argument | What it does |
|---|---|
| `start` | One address, or a list of them (then the cost is from whichever start is nearest) |
| `goal` | An address you may enter whatever it holds. It does not end the search |
| `block` | Values you cannot enter |
| `only` | The only values you can enter |
| `avoid` | A list of addresses you cannot enter |
| `diag` | `0` for 4 directions, `1` for 8, `-1` for 8 with a diagonal step costing 1.414 |
| `ways` | Your own directions: a text of arrows, a list of codes, or `XKNIGHT` or `XHEX` |
| `cost` | `None` for 1 a step, `"in"` for the number in the cell entered, or your own function `cost(a, b, way)`, which gives a number, or `None` for no entry. `a` and `b` are the `XAd`s of the cell you leave and the cell you enter, `way` the step as `(down, right)` |

`block`, `only` and `avoid` do not apply to the start. `block` and `only` take what [`xhit`](#maps) takes: a text of single characters, a list or set of values, or a test.

```python
maze.costs("C3", block="#", diag=1)["F5"]       # → 3
maze.costs("C3", only="S.E", avoid=["D4"]).route("F5")      # → [C3, C4, C5, D5, E5, F5]
maze.costs(["C3", "F3"], block="#")["F4"]       # → 1
hills = XMap([[1, 9, 1],
              [1, 9, 1],
              [1, 1, 1]])
hills.costs("A1", cost="in")["C1"]      # → 6
hills.costs("A1", cost=lambda a, b, way: abs(hills[b] - hills[a]) + 1)["C1"]    # → 6
hills.costs("A1", ways=XKNIGHT)["C2"]   # → 1
hills.costs("A1", ways="→↓")["C3"]      # → 4
```

### .walk, .fill and .groups

```python
maze.walk("C3", "→→↓↓", block="#")      # → [C3, D3, D4, D5]
maze.walk("C3", "→→↓↓", block="#", stop=True)   # → [C3, D3]
maze.walk("C3", "R2 D2")[-1]            # → E5
maze.fill("D3")             # → [D3, C4, D4, C5, D5, E5]
maze.groups("#")            # → [[E3, E4]]
[len(group) for group in maze.groups()]     # → [6, 2, 2, 1, 1]
```

- `.walk(spot, moves, block=None, only=None, wrap=False, stop=False)` gives a list of `XAd`: the addresses visited, starting with `spot`. `moves` is a route in any spelling that [`xmoves`](#lists-routes-as-text-small-maps-tours) reads. A move off the map or into a blocked cell is skipped; `stop=True` ends the walk there. It searches for nothing: it goes where the moves say. `XAd("C3").walk(moves)` is the same without a map, so nothing blocks it.
- `.fill(spot, diag=0)` gives a list of `XAd`: every address joined to `spot` through cells with the same value, `spot` included.
- `.groups(what=None, diag=0, same=True)` gives a list of regions, biggest first, each a list of `XAd`. `what` picks the cells that count (every cell that is not blank if left out). `same=False` joins neighbours whatever they hold.

## Routes between anything

`xpath(start, step)` is a function on its own, with no map. It is the search that `.costs` runs, for when a state is more than a cell: a cell and a key, a cell and a direction, a tuple of anything. It gives back an `XCosts`, the same kind of result as `.costs`, with your states as its keys.

`step` is a function that you write: `step(state)` gives `(next state, cost)` pairs. Here a state is a floor and whether you hold the key, which takes 3 minutes to pick up on floor 2.

```python
def step(state):
    floor, has_key = state
    if floor < 5:
        yield (floor + 1, has_key), 1
    if floor == 2 and not has_key:
        yield (floor, True), 3
reach = xpath((0, False), step)
type(reach).__name__        # → 'XCosts'
reach[(5, False)]           # → 5
reach[(5, True)]            # → 8
reach.route((5, True))      # → [(0, False), (1, False), (2, False), (2, True), (3, True), (4, True), (5, True)]
```

`start` may be a list of states. A cost of `None` means no move, and costs cannot be negative.

## Text and lookups

```python
xchars("a👍🏽b")             # → ['a', '👍🏽', 'b']
xnums("3 apples, -2.5 kg and 10-12")    # → [3, -2.5, 10, 12]
xroman(2026)                # → 'MMXXVI'
xroman("MMXXVI")            # → 2026
xdie("⚂")                   # → 3
xdie(5)                     # → '⚄'
[xdie(face) for face in "⚀⚅⚃"]      # → [1, 6, 4]
```

- `xchars(text)` splits a text into the symbols a person sees. An emoji stays whole with its skin tone, joiners, flags and accents, where `list(text)` would cut it up.
- `xnums(text)` finds every number. A minus sign counts only when no letter or digit comes straight before it.
- `xroman(value)` turns a number into Roman numerals and numerals into a number.
- `xdie(face)` turns a die face, `⚀` to `⚅`, into its number, and a number from 1 to 6 into its die face. Anything else stops with an error.

`xapprox(value, keys, gives=None, mode=-1)` is an approximate match, like XLOOKUP and XMATCH. `mode=-1` is exact or the next smaller, `1` exact or the next larger, `0` exact only. The keys need no sorting, and no match gives `None`.

```python
xapprox(72, [0, 50, 70, 90], ["F", "C", "B", "A"])      # → 'B'
xapprox(72, [0, 50, 70, 90])                            # → 2
xapprox(72, {0: "F", 50: "C", 70: "B", 90: "A"}, mode=1)    # → 'A'
xapprox(-5, [0, 50]) is None                            # → True
```

With `keys` alone, a list gives the position (counted from 0), and a dictionary or Series gives its value.

## Lists, routes as text, small maps, tours

```python
xblank(None), xblank(""), xblank(float("nan")), xblank(0)      # → (True, True, True, False)
xflat([1, [2, None]], "a", maze["C3:D3"])                       # → [1, 2, 'a', 'S', '.']
xcounts(["a", "b", "a"], maze["E3:F5"])                         # → [('.', 3), ('a', 2), ('#', 2), ('b', 1), ('E', 1)]
xcounts({"one": maze, "two": maze})[:2]                         # → [('.', 16), ('#', 4)]
xmoves("U2 R3")             # → [(-1, 0), (-1, 0), (0, 1), (0, 1), (0, 1)]
xmoves("3 ↑ 2 →") == xmoves("↑↑↑→→") == xmoves(["N3", "E", "E"])     # → True
xgrid("1,2;3,4").a.tolist()         # → [[1, 2], [3, 4]]
xgrid("a,b,c,d").a.tolist()         # → [['a', 'b'], ['c', 'd']]
```

- `xblank(value)` is true for `None`, an empty text and NaN.
- `xflat(*things)` takes any mix of tables, ranges, maps, lists and single values and gives one flat list without the blanks. A dictionary counts as its values, so the maps of a set of sheets go in as they are.
- `xcounts(*things)` takes the same things and counts them: `(value, count)` for each different value, most common first. `maze.counts()` is `xcounts(maze)`, and `xcounts(areas)` counts across all the maps of a dictionary.
- `xmoves(route)` reads a route in any spelling as a list of single steps. `XAd.walk` and `XMap.walk` use it.
- `xgrid(text, rows=";", cols=",")` makes a map from one text. With no row mark, the cells fill a square. Numbers become numbers.
- `XKNIGHT` and `XHEX` are sets of steps for `.costs(ways=...)`: the eight knight moves, and the six neighbours on a hex grid drawn with every other cell.

`xtour(stops, dist, start=None, end=None)` finds the shortest way to visit every stop, by trying every order, and gives `(length, order)`. Keep it to about 9 stops. `dist` is a function `dist(a, b)` that gives the distance between two stops, or a table or dictionary read as `dist[a][b]`. The stops are used as you give them, so with `xdist` they can be text.

```python
xtour(["B2", "F2", "B6"], lambda a, b: xdist(a, b, 0), start="A1")     # → (14, ['A1', 'B2', 'F2', 'B6'])
```

## Games that fail: @xrun

Setup puts `@xrun` above every level function. A game that fails or runs too long then answers `"ERR"`, and the other games still get their answers, which is what partial credit needs.

```python
@xrun
def l1(laps):
    return 100 // laps
[l1(laps) for laps in [4, 0, 5]]    # → [25, 'ERR', 20]
```

The first failure prints the lines that led to it, and later ones print one line each. That line is `⛔ l1(0,) failed: ZeroDivisionError: division by zero`: a no-entry sign, the call, then the error. Arguments longer than 80 characters are cut short with `...`, so the error always shows. Excel stops a Python cell after 30 seconds, so one game may use a quarter of what is left of the cell's `XBUDGET` seconds (25 to begin with). Set `XBUDGET = 60` at the top of a cell to give it more, at the risk that Excel stops the cell. Inside another `@xrun` function, an error passes up to the outer one. `XBEGAN` and `XDEPTH` are the kit's own notes for this, and `XStop` is how a debug copy ends a cell.

## Debug copies

Ctrl+Shift+Q writes a debug copy of the Python cell you are on. The copy prints every step of every function in the cell and any error. It starts with `print = xdebug(globals())` and ends with `print.restore()`, both written for you. Until that last line, the copy works on copies of your variables, so it cannot change the answers of the cells below it.

Every line the copy prints starts with a symbol, so you can scan the output:

| Symbol | What the line is |
|---|---|
| 👤 | A line as you typed it |
| 💻 | The same line with its values filled in |
| 🔁 | The start of a turn of a `for` loop |
| ⛔ | An error |
| 🏁 | An answer: the example of a level, or the answer of a bonus |

```
👤: dam = towers.loc[tower, "Damage"]
💻: 8 = 8

👤: n_hits = hits(cell)
💻: 2 = hits(X13)

👤: return total / len(path)
💻: 16 / len(['X12', 'X13', 'X14', 'X15'])
🏁 Example2 Answer: 4.0 (expected 7)
```

A 👤 line always has a 💻 line with it. On the left of its equals sign stands the new value of the variable. On the right stands the line with every part that can be shown as a value; a part that calls something, or that the line might skip, stays as code. A `return` that is all calls, such as `return best(routes)`, shows what it gives back: `💻: return 12`.

The last line comes from the level cell itself. Setup writes the example so that it prints what your function returns next to the answer the case gives for it, which it reads from the Answer column of the example's row into `expected`. The flag is not a tick: the line shows your answer whether it is right or not. In the cell the flag is written as `\U0001F3C1`, which Python prints as 🏁.

Inside a `for` loop, each turn starts with two more lines: the `for` line, then the same line with the value of each loop variable.

```
🔁: for player_i in range(packs_ex.shape[0])
💻: for 2 in range(8)
```

What the loop runs over stays as code, because it is the same on every turn and often long. Only what stands inside `range( )` is shown as numbers. In a level cell, a loop outside a function gets no prints, like every other line outside a function.

In a level cell, the copy runs the example only: everything under the heading `#Other Games` is turned into comments, so the 20 games do not print their steps too.

A bonus cell has no function around its code, so there every line gets its prints, as if the whole cell were the body of a level function. The last line of a bonus is its answer, and the copy prints it with the bonus's name:

```
👤: total += step_i * 2
💻: total = 2 + (2 * 2)
💻: total = 6

👤: total + 1
💻: 6 + 1
🏁 Bonus A Answer: 7
```

The copy knows a bonus by its first line, the comment with its name that Setup writes (`#Bonus A`), so keep that line. Nothing is turned into comments in a bonus, because its answer may need every game of a level function you pasted in. Such a function goes quiet after 100 prints, and the lines of the bonus itself still show.

`XPRINTS` is how many prints a debug copy shows before it stops (500). A helper function goes quiet after a fifth of that, until the level function prints again. Set `XPRINTS = 2000` in the debug copy to see more.

In the copy's code the prints read `print.t('...')` for a 👤 line, `print.v(f'...')` for a 💻 line and `print.f('...')` for a 🔁 line. `xdebug` gives the copy's `print` these three forms, and each adds its symbol.

## Number words and primes: the _nums sheet

This one is not in the kit. The template carries a hidden sheet named `_nums`, and every workbook Setup makes has it too. It holds plain values, written when the template is built, so nothing is looked up online.

| Column | Heading | Holds | 101 | 1234 |
|---|---|---|---|---|
| A | `n` | 1 to 10000 | 101 | 1234 |
| B | `american` | The cardinal number, American style | one hundred one | one thousand two hundred thirty-four |
| C | `british` | The cardinal number, British style, with "and" | one hundred and one | one thousand two hundred and thirty-four |
| D | `ordinal` | The ordinal number, American style | one hundred first | one thousand two hundred thirty-fourth |
| E | `prime` | `P` for a prime, `C` for a composite, empty for 1 | P | C |

Row 1 holds the headings, so the number n is in row n + 1. The words are in lower case, with a hyphen in twenty-one to ninety-nine and no commas.

Setup ends the yellow cell with a line that loads the sheet, as a comment. Take away the first `#` when a case needs it:

```python excel
nums = xl("_nums!$A$1:$E$10001", headers=True).set_index("n")

nums.american[21]                               # 'twenty-one'
nums.british[342]                               # 'three hundred and forty-two'
nums.ordinal[12]                                # 'twelfth'
nums.prime[97] == "P"                           # True
nums.index[nums.prime == "P"][:5].tolist()      # [2, 3, 5, 7, 11]
words = pd.Series(nums.index, nums.american)    # the other way round
words["forty-two"]                              # 42
nums.american.str.len().idxmax()                # the number with the longest name
```

Good to know:

- It is 50,000 cells, so Setup leaves it out until you ask for it. In a test, a cell that loaded it took about 4 seconds.
- From a formula the sheet works like any other: `=XLOOKUP(21,_nums!A:A,_nums!B:B)`. To see it, right-click a sheet tab and choose Unhide.
- A case may spell numbers another way ("one thousand, two hundred"). Check the case's own example before you trust either column.
- `nums.prime[1]` is `None`, not `"C"`: 1 is neither.
