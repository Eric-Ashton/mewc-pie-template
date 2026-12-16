# Tables and maps the detection gets wrong

Measured on Dec 15, 2026 with `tools/score_blocks.py` against the 270 Tables and Grids rows of Case Data Types v03: 239 agree in type and range, and 259 are usable as loaded. These are the other 31, and the blocks Setup loads that the key does not list.

## The detection is wrong, or differs in a way that matters (11)

| Case | The key says | Setup gives | Why |
|---|---|---|---|
| 24 Hours of Le MEWC | Cross-tab `Case!C207:H213` | `E208:H213` | The loaded lines are the ones in the hand-built sample. Only the range on `_blocks` is smaller: it leaves out the title row and the columns of hours at the left |
| Kings Gambit | Map collection `Board!B5:AI12` | Three maps | The third board is cut two rows too high, so the three are not the same size |
| I Do My Sudokus | Map collection, one 9x9 grid per sheet | Whole pages | Each sheet is a newspaper page with one grid among the articles, in a different place each time |
| Kiwi Holiday | List `Distances!N5:N7`, `N22:N26` | One row more | The title touches the list and looks like its first value |
| Kitchen | Text `F21:F29` on 12 sheets | `F20:F27` on 11 | On Malva Pudding the text touches the table beside it |
| Kitchen, Mzansi Hotel | Lookup of one cell | Ignored | One cell is not recognised as a table |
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
| Lost Instructions | Table collection `B13:E240` | From the header in row 15 |
| Mahjong | Map collection on two sheets | The same maps, loaded one by one |
| Number 1 Fan 2026 Part 1 | Map `B4:AH23` | Without the three columns at the left |
| Powerlifting | Record table `I77:J85` | Lookup: two columns, no repeats in the first |
| Stubborn Snails | `Case!N57:Q65`, `Display!B4:D14` | Without two rows of notes; with a note underneath |
| The Humble MVP, 4 blocks | Lookup, Text, Record table, Map | One row less; a table with its titles; a map; three title rows more |
| The Year in a Calendar | Map collection `Year!B17:Y48` | With the row of weekday letters |
| Tower | Map `B5:AH24` | Without the three columns at the left |

## Loaded but not in the key (33)

Fourteen are in the four cases the key does not cover (Point of View, More than One, Lake Constance, Temple). Ten the key calls Example, but no title or sheet name says so. The other nine are parts of blocks the key lists whole, such as the second and third board of Kings Gambit, or small blocks it leaves out. Each costs one group of lines in the yellow cell.
