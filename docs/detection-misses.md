# Tables and maps the detection gets wrong

Measured on Dec 17, 2026 with `tools/score_blocks.py` against the 270 Tables and Grids rows of Case Data Types v03: 242 agree in type and range, and 262 are usable as loaded. In v0.1 these were 239 and 259. Below are the other 28, and the blocks Setup loads that the key does not list.

## The detection is wrong, or differs in a way that matters (8)

| Case | The key says | Setup gives | Why |
|---|---|---|---|
| 24 Hours of Le MEWC | Cross-tab `Case!C207:H213` | `E208:H213` | The loaded lines are the ones in the hand-built sample. Only the range on `_blocks` is smaller: it leaves out the title row and the columns of hours at the left |
| I Do My Sudokus | Map collection, one 9x9 grid per sheet | Whole pages | Each sheet is a newspaper page with one grid among the articles, in a different place each time |
| Kiwi Holiday | List `Distances!N5:N7`, `N22:N26` | One row more | The title touches the list. It is read as the header, so the values are right |
| Mama Africa's Kitchen | Text `F21:F29` on 12 sheets | `F20:F27`, each sheet at its own length | All 12 are in one Series, with the title as the header |
| Number 1 Fan 2025 Part 1 | Map `S3 Maze!B3:N15` | `C4:N15` | The key's range includes the row numbers and column letters. Setup leaves them out |
| Stubborn Snails | Table collection `D8:E45` on 4 sheets | Each sheet's own length | The key has one range for all four. The detected ranges are the better ones |
| V-Stack | Map `Maze!E8:AH40` | `B2:AK51` | The frame around the maze is filled too |

## The range or the type differs, and the result is still usable (20)

| Case | The key says | Setup gives |
|---|---|---|
| 24 Hours of Le MEWC | Cross-tab `Case!E154:I157` | Without the title row |
| Cyclus Fractus | Map collection `A6:BN291` | One map, with the rows above it |
| Bounce | Map `C11:Y48` | Without the row of letters |
| Grand Sumo | Lookup `M193:N216` | To row 218. The key misses two rows |
| Haunted Mansion, 2 maps | `B1:O32`, `A1:DC54` | Without a blank edge |
| Ironman | Map `B5:AQ18` | Without two blank columns |
| Kiwi Holiday | List `N10:N19` | With its title |
| Mahjong | Map collection on two sheets | The same maps, loaded one by one |
| Mama Africa's Kitchen, Mzansi Hotel | Lookup of one cell on each sheet | A Value collection: one Series with a value per sheet |
| Number 1 Fan 2026 Part 1 | Map `B4:AH23` | Without the three columns at the left |
| Powerlifting | Record table `I77:J85` | Lookup: two columns, no repeats in the first |
| Stubborn Snails | `Case!N57:Q65` | Without two rows of notes |
| The Humble MVP, 4 blocks | Lookup, Text, Record table, Map | One row less; a table with its titles; a map; three title rows more |
| The Year in a Calendar | Map collection `Year!B17:Y48` | With the row of weekday letters |
| Tower | Map `B5:AH24` | Without the three columns at the left |

## Loaded but not in the key (30)

Sixteen are in the four cases the key does not cover (Point of View, More than One, Lake Constance, Temple). The other 14 are worked examples that no title or sheet name announces, such as the definitions in I Do My Sudokus, or parts of blocks the key lists whole. Each costs one group of lines in the yellow cell.

## Compared with the hand-built files

The yellow cell of every practice case was also run outside Excel, and what it loads was compared with what the hand-built "ready to solve" file loads. Of the 330 tables and maps in those files:

| | v0.1 | Now |
|---|---|---|
| The same | 266 | 277 |
| The same data with other labels | 2 | 4 |
| Different | 60 | 49 |
| Not loaded | 2 | 0 |

Most of the 49 are maps cut a row or a column wider or narrower, or collections keyed by other names. A few are better than the hand-built file: Lake Constance, where the row of units under the header is no longer part of the data, and the two rows the key misses in Grand Sumo.

## Cases the rules were not made on

- 23 other case files, all from outside the practice set. All 23 run and all their loading code works. The new rules changed what is loaded in five of them, each time for the better.
- Made-up cases from `tools/made_up_case.py`: 13 kinds of layout, with the places, sizes and words changed by a seed. The rules were finished on seeds 1 to 6. On seeds 7 to 16, run for the first time after that, all 13 are right as well.
