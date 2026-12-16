# Guess-and-Check

The rules of `create_gc_sheet` and `create_gc_sheet_alt`, in `vba/guess_and_check.bas`
and `vba/gc_buttons.bas`. The search is the one of the EFL template. What is new is
where a level is read: from the Case sheet, at the selected cell (§4). Requirement
MAC-3 in [REQUIREMENTS.md](../REQUIREMENTS.md) is the short version.

---

## 1. Purpose and when to use it

In the MEWC live web platform (`play.excel-esports.com`) the scoreboard reports
**points per level almost instantly** after you submit. A level is a set of games
(e.g. Level 3 = games 31–50), each worth the same fixed number of points, and the
platform tells you your **total points for that level** — i.e. how many of your
current answers are correct — but **not which ones**. Where it does show which ones,
use the per-game variant (§11).

When a level's answers are **integers with few significant digits**, it can be
faster to *guess and check* against that point feedback than to actually solve the
case. This tool automates that search: you enter a whole column of guesses (one per
game), submit them on the platform, read back how many were right, click the
button with that score, and the tool produces the next column of guesses. Repeat
until every game is solved.

> This is a fallback/opportunistic strategy. Genuinely solving the case is still
> preferred; guess-and-check only pays off when answers are small integers and the
> platform gives fast per-level feedback.

---

## 2. The information model (why it works)

- One **level** contains `G` games; each correct answer is worth `P` points, so a
  level is worth `G × P`.
- After a submission the platform reveals **`points`**, hence
  **`correct = points / P`** — the *count* of correct guesses in the batch, with no
  attribution to specific games.
- The tool therefore runs **two nested searches at once**, both driven only by that
  count:
  1. **Value search (per game).** Each unsolved game tries its next candidate. Order:
     values already **confirmed elsewhere on the level** (most frequent first) — since
     a level's answers often repeat, testing a known value across all games is the
     fastest route — then an outward scan from a centre that re-derives from solved
     answers (mode/median). Hinted games are walled to their
     hint; un-hinted games are floored at `0` (unless negatives are allowed) and
     otherwise **unbounded**, so the search never declares a value impossible.
  2. **Attribution search (which game).** When a batch scores `0 < k < (games
     submitted)`, the tool bisects the submitted set — but it **carries the exact
     count through the split**: a parent group of known count `k` splits into a tested
     half (count `a`) and a sibling whose count is `k − a` *for free*. A sheet-persisted
     stack of `(group, known-count)` means all-right and all-wrong sub-sets are settled
     **inside Excel** with no re-test; only genuinely mixed sub-sets cost a round.

The operator reports each round by the **absolute points** the platform shows. Because
confirmed answers stay in the submitted column, points bank on the leaderboard as you
go, and the `0…7` buttons are captioned with the exact platform total each round (plus
a typed `8+` fallback and an `Undo`).

---

## 3. Starting it

1. On the Case sheet, select **one cell inside the level**: its title, its text, its
   table or a game. Any column will do.
2. Run **`create_gc_sheet`** from Alt+F8, or **`create_gc_sheet_alt`** when the platform
   shows a tick or a cross for every game (§11).
3. A new sheet, **`_GCn`** for level n, opens after the Case sheet with the setup filled
   in and the first guesses ready. The `Submit` column is already on the clipboard.

An existing sheet is never overwritten: a second run on level 6 makes `_GC6(2)`. Nothing
on the Case sheet changes, and no level tab is needed.

---

## 4. What is read from the Case sheet

**Which level.** The level of a row is the first one whose last game is not above the row.
A row between two levels therefore belongs to the next one. Above the first level and
below the last game there is no level, and a message asks for a cell inside one. If the
levels have no `Level n` titles, the text above the first table does not count as level 1.

| What | Where |
|---|---|
| The table | The header row with `Game #`, `Question #`, `Game` or `Question` in column B, up to the next header or title |
| Level number | The title `Level n` above the table. Without a title, column C of the first game |
| Games | Every row with a number in column B and in column D |
| Points per game | Column D of the first game |
| Example answers | Column E of every row that starts with `Example` in column B. Empty ones are skipped |
| Hints | Any text with `Hint` in columns B to H, between the title and the header |

**The answers must be single numbers.** If an example answer is a text, a list such as
`20, 10, 20`, or a code of more than 15 digits, no sheet is made and the message is
**"Guess and Check only works on numeric answers"**.

**A hint counts** if it names a game of this level and gives two numbers: `Game #91 Hint:
The correct answer is between 90 and 100.` Thousands separators are understood
(`between 1,400 and 1,450`), and so is a missing space (`45 and50`). Every other hint is
ignored, such as `is odd`, `ends with a 5` or `is either 66, 93 or 110`: correct those
guesses yourself. So is a range with the larger number first, because one of its numbers
is a typing error (a practice case says `between 480 and 200`, and the answer is 482). The
first three usable hints are kept, and each goes to its own game, wherever that game is in
the level.

**Significance, guess centre and negatives** are worked out from the example answers and
the hints (§5). To correct one, change `B6`, `B10` or `B11`: the guesses after the next
button press use the new value.

---

## 5. Setup block (rows 2–11)

`A` holds the label; `B` (and `C` for ranges) holds the value.

| Cell | Label | Value |
|---|---|---|
| `B2` | Level N | The level number |
| `B3` | Points Per Game | What each correct answer is worth, `P` |
| `B4` / `C4` | Game Ns Range | The first and the last game |
| `B5` | Example Answer | The mean of the example answers |
| `B6` | Level Significance | `sig`, the step between two guesses: `1` for whole numbers, `0.01` for cents |
| `B7:C9` | Hint 1/2/3 Range | The lowest and highest value of each usable hint, with its game in `D` |
| `B10` | Guess Center | Half the mean of the examples plus half the mean of all hint bounds, rounded up to `sig`. Without hints, the mean of the examples |
| `B11` | Negative Allowed | `1` if an example answer or a hint is below zero, else `0` |

**Significance rule (`B6`) — the FINEST step the samples justify, never coarser than
`1`.** Take, per sample, the smallest power of ten `≤ 1` that divides it exactly
(`1` for any integer, `0.1`/`0.01`/… for decimals), and use the **finest** (smallest)
across all samples:

- all-integer samples → **`sig = 1`** — e.g. `20`, `439`, `90` all give `1`.
- any decimal sample → the smallest decimal unit — `0.05 → 0.01`.

> **Important (was a bug):** never infer a step *coarser* than `1` just because a
> sample happens to divide by 10 (e.g. `20`). An earlier version returned the
> *largest* dividing power of ten, so a level whose example and hints were all round
> numbers (say example `20`, hint "between `90` and `100`") got `sig = 10` and the
> search stepped `90, 100, 110…`, never testing `91–99` — an unsolvable level. Getting
> `sig` too *large* silently loses answers; too *small* only costs rounds, so we bias
> to `1`. Only override to a coarser step when the case explicitly says answers are
> multiples of 10/100/…

**Row 12** is a diagnostics row: `A12/B12/C12/K12` are `=COUNT(…14:…1000)` — the live
count of games, solved answers, active guesses, and parked attribution candidates.

**`C5`** shows the **last button press** and its time (e.g. *"Last: Scored 120 pts
(5 new correct) @ 12:34:56 PM"*) — so if the operator gets distracted they can tell
whether the current round was already reported. Each handler writes it (with `Undo` /
`Re-evaluate` logged too); `C5` is a formula reading the hidden log cell `T5`.

---

## 6. Feedback buttons — captioned with the platform's ABSOLUTE score

Confirmed answers stay in the submitted column (§7, `Submit`), so the platform score
always includes them: **`points = (confirmed + active-hits) × P`**, where *active
hits* = how many of the guesses still being tested this round are right. The buttons
report **active hits** but are **captioned with the absolute score** the platform will
show, so the operator just clicks the number that matches the screen.

Under *"Points on the platform…"* (`E6`) is a **4×2 grid of eight buttons for `0…7`
more correct**, plus an **`8+ pts`** fallback and an **`Undo`** button:

| Button | Reports active hits | Caption (dynamic) | Placement | Macro |
|---|---|---|---|---|
| 0…7 | `0…7` | `(confirmed + j) × P` | `E8…L11` (4×2) | `gc_fb0…gc_fb7` |
| `8+ pts` | typed | — | `O8:P9` | `gc_fbN` |
| `Undo` | — | — | `O10:P11` | `gc_undo` |
| `Re-evaluate` | typed | — | `Q8:R11` | `gc_reeval` (§8.7) |

- **Captions are recomputed after every round** (via `gc_recaption`), because
  `confirmed` grows as games are solved — a button for "`j` more" always shows the
  exact platform total `(confirmed + j) × P`. (Named form-control buttons `gc_btn0…7`
  hold the captions; they can't hold formulas, hence the refresh.)
- **`8+ pts`** — for 8 or more more-correct (common on the first scan): type the
  **absolute points** into cell **`N8`** and click. `gc_fbN` computes
  `active-hits = points/P − confirmed`, rejecting a points value that isn't a whole
  multiple of `P`.
- **`Undo`** reverts the last feedback (§8.6).

All buttons live in the `gc_buttons` module (`Option Private Module`, so they stay out
of Alt+F8) and forward the **active-hit count** to the one public handler
`gc_feedback(activeHits)` in `guess_and_check` (its required argument also keeps it out
of Alt+F8).

---

## 7. Working table (header at "Game Numbers" row; data below)

Columns are found by role, not by fixed row — the code locates the header row by
searching column A for the text **"Game Numbers"**, then works from the next row
down to the last populated game.

| Col | Header | Written by | Meaning |
|---|---|---|---|
| **A** | Game Numbers | literal | One row per game, numbered `B4…C4`. |
| **B** | Correct Answers | macros | The confirmed answer for a solved game. **Blank = unsolved.** Numeric (incl. `0`) = solved. |
| **C** | Guess | macros | The candidate value being **tested** this round, per unsolved game. Blank for solved games and for held/idle games. |
| **D** | Submit  *(copy this)* | **formula** | `=IF(ISNUMBER(B),B,IF(C="","",C))` — confirmed answer if solved, else the active guess, else **blank** (a bare `C` reference would coerce a blank to `0`, and `0` is a valid answer we must not submit for a held game). **This is the column the operator copies**, so confirmed answers are always resubmitted and the leaderboard banks points continuously. |
| **E** | Elim Min | macros | Low edge of the contiguous block of values already proven wrong for this game. |
| **F** | Elim Max | macros | High edge of that block. |
| **G** | Tried Extras | macros | Comma-list of **non-contiguous** values already tried (e.g. a priority-value probe of `12` while `9–11` are still untested). Needed because `[Elim Min, Elim Max]` alone can't represent gaps. |
| **H** | Hint Lo | build | **Hard** lower bound — a hint's min. Blank = no hard lower wall. Never changes. |
| **I** | Hint Hi | build | **Hard** upper bound — a hint's max. Blank = no hard upper wall. Never changes. |
| **J** | Initial Guess | formula | The seed centre for each game before any solved data. |
| **K** | Attribution | macros | Parked candidate value during attribution. **Non-empty anywhere ⇒ mid-attribution** (else scanning). |
| **L** | Grp | macros | Attribution group tag: a positive id = member of that pending group on the stack; `-1` = the half submitted now; `-2` = its held sibling; blank = not a candidate. |

A value is **"tried"** for a game iff it is inside `[Elim Min, Elim Max]` **or** listed
in `Tried Extras`. The answer is whichever untried value the search reaches.

**Initial guess (`J`)** is for your information; the search does not read it. A hinted game
shows the middle of its hint, any other game the guess centre.

**Hard bounds (`H`,`I`) at build** — a hinted game gets its hint's `[min,max]`; these are **walls the search never crosses**.
Un-hinted games leave `H`/`I` blank: they are **unbounded above** and floored at `0`
(unless *Negative Allowed*), and the "learned" cluster only affects search *order*, so
they **never declare a value permanently impossible** and never "run out of range".

**Resolver state** lives off-screen (hidden columns `T:BB`): scalars in `T1:T4` (stack
depth, next group id, parent count, round) and the LIFO group stack in `U:V`; `AN:BB`
hold the one-level undo snapshot.

`B`, `C`, `E`, `F`, `G`, `K`, `L` carry **no formulas** — pure state written by the
handler. `D` and `J` are formulas; `A`, `H`, `I` are set once at build.

---

## 8. Feedback handler — exact rules

The buttons (§6) call one public handler `gc_feedback(activeHits)` with the **exact
number of the currently-tested guesses that were right** (confirmed answers excluded).

**Shared preamble.**

- `ws = ActiveSheet`; read `sig = B6`, `neg = (B11 ≠ 0)`; locate the header by finding
  `"Game Numbers"` in column A; `firstRow = header+1`, `lastRow =` last game in A.
- Column map: A=Game, B=Correct, C=Guess, D=Submit, E=ElimMin, F=ElimMax, G=Tried,
  H=HintLo, I=HintHi, J=Init, K=Attribution, L=Grp.
- **`0` is always a valid answer** — "solved" means *numeric and non-empty*.
- **Validate first (no state change on a bad number).** Let `sub =` count of active
  guesses (`C` non-empty). Reject unless `0 ≤ activeHits ≤ sub`; in attribution also
  reject if `activeHits > parentK` or `parentK − activeHits > (sibling size)`. A
  mis-read score is refused rather than corrupting state.
- **Snapshot then act.** Copy the mutable state to the hidden backup (one-level undo,
  §8.6) *before* changing anything.
- After acting, refresh `D` (a formula, automatic), **re-caption** the buttons, and
  **copy the `Submit` column** to the clipboard.

**Mode.** **Attribution** iff any `Attribution` (`K`) cell is non-empty, else
**Scanning**. The submitted set is *the games with a non-empty `Guess`*.

### 8.1 Scanning step

Let `m =` games submitted. With `k = activeHits`:

- **`k = 0`** — fold every guess into its tried state (§8.3), clear guesses,
  **regenerate** the scan (§8.4).
- **`k = m`** — copy every guess into `Correct Answers`, clear, **regenerate**.
- **`0 < k < m`** — **park the whole submitted set as one attribution group** of known
  count `k`: write each guess into its `Attribution`, tag all rows with a fresh group
  id, push `(id, k)` on the stack, clear the guesses. Then **pump** (§8.2).

### 8.2 Attribution step — carrying the known count (no re-gather)

Attribution resolves a **stack of groups, each with a KNOWN correct-count**, so a
sub-set that is all-right or all-wrong is settled *inside Excel* with no extra
submission. Only a genuinely mixed group costs a website round.

**On feedback** (the submitted half — the rows tagged `Grp = -1` — scored `a`):

1. The held sibling (`Grp = -2`) then contains `parentK − a` correct **for free**
   (`parentK` is the split's parent count, kept in state).
2. **Absorb** each of the two halves by its now-known count (§ below).
3. **Pump** the stack.

**Absorb a set of rows whose known count is `c`:**

- `c = 0` → all wrong: eliminate each (§8.3), free them.
- `c = size` → all right: copy each into `Correct Answers`.
- `0 < c < size` → still mixed: give it a fresh group id and **push `(id, c)`**.

**Pump** — repeat until a group must be tested or the stack is empty:

- **Stack empty** → attribution done; **regenerate** the scan (§8.4).
- **Pop** the top `(id, c)`. Its members are the rows tagged `id`. (`c = 0` / `c =
  size` are settled immediately as above — but only mixed groups are ever pushed.)
- **Mixed** → split the members into an active half (`Grp = -1`, `Guess =
  Attribution`, i.e. submitted) and a sibling (`Grp = -2`, guess blank); record
  `parentK = c` and **stop** for the operator to submit and report `a`. The split is:
  - **hinted/un-hinted boundary** if the group mixes both — the (few) hinted games
    become the active half. They have tight ranges and tend to resolve together, so
    isolating them settles them in a round or two and, when they account for the whole
    count, frees the entire un-hinted bulk at once — instead of dragging all the
    un-hinted games through the bisection.
  - otherwise **first `⌈n/2⌉` by row order** (a homogeneous group).

So a scan of `M` games scoring `k` parks once and thereafter each **mixed** group
takes exactly one submission to split; all-right/all-wrong halves are free. This is
the "carry the count" method — roughly half the website rounds of the old re-gather.

> **Worked step.** Scan of 20 scores `k = 2`. Park all 20 as `(g1, 2)`. Pump splits
> `g1` → submit rows 1–10. They score `a = 1` ⇒ rows 11–20 hold `2 − 1 = 1` (free).
> Absorb: rows 1–10 → `(g2, 1)` pushed; rows 11–20 → `(g3, 1)` pushed. Pump pops `g3`,
> splits it, submits rows 11–15… and so on, never re-testing a settled subset.

### 8.3 Eliminating a value (contiguous block + tried-extras)

**Eliminate `v` for game `r`:**

- No block yet → `Elim Min = Elim Max = v`.
- `v` adjacent to an edge (`= ElimMin − sig` or `= ElimMax + sig`) → extend that edge,
  **then swallow any `Tried Extras` value now adjacent** (so a run tried out of order —
  e.g. a priority probe of `20` before the block scanned up to it — collapses back into
  one block rather than leaving `9–19` + extras `20–26`).
- `v` already inside `[ElimMin, ElimMax]` → nothing.
- otherwise (a non-contiguous probe, e.g. a priority value away from the block) →
  append `v` to **`Tried Extras`**.

A value counts as **tried** if it's in the block **or** the extras list — both the
outward scan and the priority check consult both. So `Tried Extras` values are just as
eliminated as the block; they're only listed separately when they aren't (yet)
contiguous with it.

### 8.4 "Regenerate the scan" subroutine

Clear every `Guess`, `Attribution`, and `Grp`; compute the **centre** and **priority
values** from the solved answers (§8.5). Then for each unsolved game, set its `Guess`
to the first candidate that is **untried and in-bounds**, tried in this order:

1. **Priority values** — values already confirmed elsewhere on the level (most
   frequent first, ties low). *This is the big lever on clustered levels: once `12` is
   a known answer, every unsolved game tests `12` next, and §8.2 attributes the whole
   cluster cheaply.*
2. **Outward scan** from the (grid-snapped) centre — nearest value to the centre,
   ties low — skipping tried values. If the centre is outside a game's hint, the scan for
   that game starts at the nearest end of the hint.

**Bounds.** Hinted games are walled to `[Hint Lo, Hint Hi]`. Un-hinted games are
floored at `0` (unless `neg`) and **unbounded above** — the outward scan simply keeps
going, so an un-hinted game never "exhausts". Only a **hinted** game can run out (its
whole hint range tried) — then its guess is blank and a message flags it (bad hint or
wrong `sig`). The learned cluster changes *order*, never possibility.

### 8.5 Centre and priority values (from solved answers)

Recomputed every regeneration from the confirmed answers (`B`):

- **Centre** = the **mode** of solved answers if any value repeats, else their
  **median**; with nothing solved yet, the build centre `B10` (the example/hint blend
  — a useful level-wide prior for round 1). Solved data supersedes the seed as soon as
  it exists.
- **Priority values** = the **distinct** solved values, most-frequent first (ties
  low). (The example answer is *not* a priority value — it feeds the centre only, so
  round 1 probes the centre rather than a single other game's answer.)

### 8.6 Undo and recovery

Every `gc_feedback` **snapshots the mutable state first** (values of `B,C,E:L` and the
resolver scalars/stack) into hidden backup columns — one level deep. The **`Undo`**
button (`gc_undo` → `gc_apply_undo`) restores that snapshot, so a single mis-clicked
or mis-read score is fully reversible. Combined with the up-front validation (§8
preamble), one stale leaderboard reading can't silently corrupt a long solve.

### 8.7 Re-evaluate (recover from a deeper error)

`Undo` only steps back one round. If a mis-click happened several rounds ago and left
a **wrongly-confirmed answer**, the honest platform score drops below what the sheet
expects and *no button matches*. **`Re-evaluate`** (`gc_reeval` → `gc_do_reeval`)
recovers from a single fact: type the **current platform points** into `N8` and click.
It then:

1. Reads the whole **current `Submit` column** (confirmed answers + active guesses) and
   its true count `truePoints / P`.
2. **Forgets the confirmed/guessed distinction** — un-confirms everything, abandons the
   attribution stack — but **keeps** each game's `Elim`/`Tried` history (so no known-
   wrong value is re-tried).
3. Re-parks the entire submission as **one attribution group of that known count** and
   resolves it by the normal carry-count bisection (§8.2).

Because the count is ground truth, a wrongly-confirmed answer lands in a sub-set that
scores short and is dropped (its value folded into `Tried`); the genuinely-correct
answers are re-confirmed. It "starts from the knowledge of that one score" rather than
restarting the level. (The platform total dips while the confirmed set is re-verified,
then climbs back as answers re-confirm — the price of certainty after an error.)

---

## 9. Operator workflow (the loop)

1. Confirm the setup block (level, points, significance, hints). The build already
   put the first submission on the clipboard.
2. **Copy the `Submit` column (`D`) and paste it into the platform; submit.** `Submit`
   always carries your confirmed answers plus the current guesses, so the leaderboard
   banks every solved game as you go.
3. Read the level's **points** off the scoreboard.
4. **Click the button whose caption equals that number** (buttons `0…7` more correct,
   re-captioned to the absolute total each round). If the score is higher than any
   button shows, type the **points** into `N8` and click **`8+ pts`**. The handler
   updates state and puts the next `Submit` column on the clipboard. Mis-clicked?
   **`Undo`** reverts it.
5. Paste, submit, repeat. Games flow into `Correct Answers`; when all are solved the
   `Submit` column is exactly your answer key and the leaderboard already has them.

> When a round leaves some games ambiguous, the tool enters an **attribution** pass:
> the `Submit` column carries your banked answers plus a shrinking subset of test
> guesses. Keep pasting-and-reporting exactly as before — `Submit` always holds
> precisely what to send next, and the button captions always match the platform total.

---

## 10. Conventions and edge cases (must preserve on rebuild)

- **`0` is a valid answer.** Every "is this solved / is this a real value" test must
  be *numeric-and-present*, not *non-zero*. This is the single most common way a
  reimplementation breaks.
- **Significance `sig` is the step unit.** All probing moves by `± sig`, and initial
  guesses are rounded with `CEILING.MATH(…, sig)`. Non-integer answers work if `sig`
  is set correctly (e.g. `0.01`).
- **"Tried" = block ∪ extras.** A value is ruled out for a game if it is inside
  `[Elim Min, Elim Max]` or listed in `Tried Extras`. The contiguous block compresses
  the swept-from-centre region; the extras list holds one-off priority-value probes.
  The search returns the nearest untried in-bounds value.
- **Hard bounds vs. order.** `Hint Lo`/`Hint Hi` (`H`,`I`) are the only *walls* — set
  once from a hint. Everything else (the learned centre, priority values, the
  unbounded un-hinted scan) shapes the *order* of guesses, never forbids a value. So
  an un-hinted game can't "exhaust"; only a hinted game can (its hint range fully
  tried), which flags a bad hint / wrong `sig`.
- **`Attribution` (`K`) is the mode flag; `Grp` (`L`) is the stack tag.** Non-empty
  `Attribution` ⇒ mid-attribution. Resolution is a proper LIFO stack of
  `(group, known-count)` (state in hidden `T:V`): the exact count is *carried* into
  each split, so all-right / all-wrong sub-sets never cost a re-test. `⌈n/2⌉` stays
  active on every split.
- **Confirmed answers are always submitted** (`Submit = IF(ISNUMBER(B),B,C)`), so the
  platform total is `(confirmed + active-hits) × P`; the handler and buttons work in
  that absolute frame, and the leaderboard banks continuously.
- **Every feedback is validated and snapshotted** — an impossible count is refused
  (§8 preamble) and `Undo` reverts the last applied round.
- **`0` is a valid answer**; **`sig` is the step unit** (all probing moves by `± sig`);
  **header is found by text** so the table can start on any row.
- **Formatting is cosmetic only.** Fills, borders, widths carry no state; the logic
  reads values, never colours.

---

## 11. Per-game feedback variant — `create_gc_sheet_alt`

Some MEWC set-ups show a **tick / cross against every game** instead of only the
level total. Then no attribution search is needed — the platform already says
*which* — and the loop collapses to "mark what was right, get the next guesses".
`create_gc_sheet_alt` (same module, also Alt+F8-visible) builds that sheet.

**Same as the count version:** the selected cell, what is read (§4), the setup block
(§5), the working table (§7, columns `A:L`), the value search (§8.4–8.5: priority
values, outward scan, hint walls, `Elim`/`Tried` state), the `Submit` column, the `C5`
last-action indicator, and one-level **Undo** (§8.6).

**Different:**

| | count version | per-game version |
|---|---|---|
| sheet name | `_GCN` | `_GCNalt` |
| per-game input | — | column **M `Right?`**: one form-control tick box per game, linked to its `M` cell (`TRUE`/`FALSE`, hidden behind the box with `;;;`). The state columns **`E:L` are hidden** on this sheet so `M` sits right beside `Submit` (unhide them to inspect `Elim`/`Tried`/hints; nothing there is hand-edited) |
| buttons | `0…7`, `8+ pts`, `Undo`, `Re-evaluate` | **`Next guess`**, `Undo`, `Tick all`, `Clear ticks` (in `N:R`, the first visible columns after the tick column) |
| attribution | §8.2 stack | none (`K:L` unused) |

**`Next guess`** (`gc_alt_next` → `gc_alt_feedback`), per game row:

- guess out **and ticked** → confirmed: the guess moves to `Correct Answers`.
- guess out **and not ticked** → wrong: the guess is eliminated (§8.3), exactly as a
  `k = 0` scan would do for it.
- **confirmed but un-ticked** → *revoke*, after a Yes/No prompt: the confirmed value
  is eliminated and the game is searched again (the way to fix a mis-tick from an
  earlier round without an `Undo` chain; **No** keeps it confirmed).

Then every unsolved game gets its next candidate (§8.4) and the ticks are re-synced
so that **ticked = confirmed** — the operator only ticks what is *newly* right each
round. The `Submit` column is copied to the clipboard as before.

Guards: nothing out and nothing revoked → "Nothing to score" (no state change); the
handlers refuse a sheet without the `Right?` header, so they can't be pointed at a
count-feedback sheet (where every guess would read as un-ticked = wrong). Every
`Next guess` snapshots first (the snapshot now covers `B:M`, so `Undo` restores the
ticks too); the snapshot columns are unchanged for the count version.

**Operator loop:** paste `Submit` → read the per-game ticks on the platform → tick
the matching rows (or `Tick all` then un-tick the crosses) → `Next guess` → repeat.
