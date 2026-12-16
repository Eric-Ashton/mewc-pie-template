Attribute VB_Name = "guess_and_check"
'==============================================================================
' guess_and_check  -  build and drive a guess-and-check sheet for a level.
'
' The live MEWC platform scores a whole level at once (points = correct x P),
' telling you HOW MANY answers are right, not WHICH. For levels whose answers are
' small numbers it can be faster to guess and check against that feedback than to
' solve the case. See docs/guess-and-check.md for the full spec.
'
' Select one cell inside a level on the Case sheet and run create_gc_sheet (Alt+F8).
' It builds a "_GCn" sheet wired to feedback buttons (in module gc_buttons) and
' drives two interleaved searches, both from the per-round count:
'
'   Value search  - each unsolved game tries its next candidate. Order: values
'                   already CONFIRMED elsewhere on the level (most frequent first),
'                   then an outward scan from a centre
'                   that re-derives from solved answers (mode/median). Hinted games
'                   are walled to their hint; un-hinted games are unbounded (only
'                   floored at 0 unless negatives are allowed) - the search never
'                   declares a value permanently impossible.
'
'   Attribution   - when a submission scores 0 < k < (active games), the exact
'                   count is CARRIED through a bisection: a parent group of known
'                   count k is split, one half tested, and the sibling's count is
'                   inferred as k - (tested count) for free. A sheet-persisted
'                   stack of (group, known-count) means all-right / all-wrong
'                   subsets resolve entirely inside Excel with no re-test.
'
' Confirmed answers stay in the submitted column, so the leaderboard banks points
' continuously; the buttons show the ABSOLUTE score the platform will display.
' Every feedback snapshots state first, so one bad click can be undone.
'
' create_gc_sheet_alt is the PER-GAME-FEEDBACK variant, for the set-ups where the
' platform shows a tick / cross against every game instead of only a level total.
' It builds the same sheet ("_GCnalt") from the same level, but instead of the
' count buttons it has one tick box per game and a single "Next guess" button:
' ticked guesses are confirmed, un-ticked guesses are eliminated, every unsolved
' game moves to its next candidate (same value search as above). No attribution
' search is needed because the platform already says which. Undo works the same.
'
' Only reading the level (gc_read_level) knows the Case sheet. The search works on
' the _GC sheet alone and is the one of the EFL template.
'==============================================================================
Option Explicit

' ---- working-table columns ----
Private Const COL_GAME As Long = 1        'A  game numbers
Private Const COL_CORRECT As Long = 2     'B  confirmed answers (blank = unsolved)
Private Const COL_GUESS As Long = 3       'C  active candidate this round (unsolved only)
Private Const COL_SUBMIT As Long = 4      'D  =IF(ISNUMBER(B),B,C) - THE column to copy
Private Const COL_EMIN As Long = 5        'E  low edge of the contiguous eliminated block
Private Const COL_EMAX As Long = 6        'F  high edge of that block
Private Const COL_TRIED As Long = 7       'G  extra (non-contiguous) tried values, comma list
Private Const COL_HLO As Long = 8         'H  hard lower bound (hint) - blank if none
Private Const COL_HHI As Long = 9         'I  hard upper bound (hint) - blank if none
Private Const COL_INIT As Long = 10       'J  seed guess per game
Private Const COL_ATTR As Long = 11       'K  parked candidate value during attribution
Private Const COL_GRP As Long = 12        'L  attribution group tag (see below)
Private Const LAST_COL As Long = 12
Private Const COL_CHK As Long = 13        'M  per-game variant only: TRUE = platform marked this game right (tick box linked cell)
Private Const SNAP_LAST_COL As Long = 13  ' undo snapshot covers B..M (M is simply blank on a count-feedback sheet)
Private Const ALT_HEADER_TEXT As String = "Right?"

' Group tags in COL_GRP: blank = not a candidate; >0 = pending stacked group id;
' GRP_ACTIVE = the half submitted now; GRP_SIB = its held sibling.
Private Const GRP_ACTIVE As Long = -1
Private Const GRP_SIB As Long = -2

' ---- setup-block / feedback cells ----
Private Const PTS_CELL As String = "B3"
Private Const GLO_CELL As String = "B4"
Private Const GHI_CELL As String = "C4"
Private Const EX_CELL As String = "B5"
Private Const SIG_CELL As String = "B6"
Private Const CENTER_CELL As String = "B10"
Private Const NEG_CELL As String = "B11"
Public Const FB_CELL As String = "N8"     ' operator types the platform POINTS here for the "8+" fallback

' ---- resolver state (scalars + LIFO stack), kept out to the right ----
Private Const ST_DEPTH As String = "T1"   ' stack depth
Private Const ST_SEQ As String = "T2"     ' next group id
Private Const ST_PARENTK As String = "T3" ' known count of the parent of the current split
Private Const ST_ROUND As String = "T4"   ' round counter
Private Const ST_LAST As String = "T5"    ' last button press (surfaced via the C5 formula)
Private Const STK_ID_COL As Long = 21     'U  stack: group id per level
Private Const STK_CNT_COL As Long = 22    'V  stack: known count per level

' ---- undo backup (values only; laid out to the far right) ----
Private Const BAK_DATA_COL As Long = 40   ' backup of B..L starts here (col 40 = B, 41 = C, ...)
Private Const BAK_STATE_COL As Long = 52  ' backup of T..V starts here

Private Const HEADER_TEXT As String = "Game Numbers"

' ---- a level as it stands on the Case sheet ----
Private Type GcLevel
    number As Long
    points As Double
    game_count As Long
    games() As Long
    ex_count As Long
    ex() As Double
    hint_count As Long
    hint_row(1 To 3) As Long                ' which game of the level it is for: 1, 2, ...
    hint_lo(1 To 3) As Double
    hint_hi(1 To 3) As Double
End Type


'==============================================================================
' PUBLIC entry point
'==============================================================================
' Count-feedback version: the platform shows only the level's points.
Public Sub create_gc_sheet()
    gc_start False
End Sub

' Per-game-feedback version: the platform shows a tick / cross for every game.
' Builds "_GCnalt" with one tick box per game and a "Next guess" button.
Public Sub create_gc_sheet_alt()
    gc_start True
End Sub

Private Sub gc_start(ByVal alt As Boolean)
    Dim problem As String
    problem = gc_build_sheet(ActiveSheet, ActiveCell.Row, alt)
    If Len(problem) > 0 Then gc_say problem
End Sub

' Reads the level that the given row of the Case sheet belongs to, creates the sheet,
' lays down the setup block + working table, first guesses, formatting and the controls
' for either variant (alt = per-game tick boxes; otherwise the count buttons).
' Gives back what is wrong, or "" when the sheet is there.
Public Function gc_build_sheet(ByVal src As Worksheet, ByVal at_row As Long, ByVal alt As Boolean) As String
    Dim level As GcLevel, i As Long
    gc_build_sheet = gc_read_level(src, at_row, level)
    If Len(gc_build_sheet) > 0 Then Exit Function
    On Error GoTo failed

    ' ---- inferences ----
    Dim samples() As Double, sN As Long
    ReDim samples(1 To level.ex_count + 6): sN = 0
    For i = 1 To level.ex_count
        sN = sN + 1: samples(sN) = level.ex(i)
    Next i
    For i = 1 To level.hint_count
        sN = sN + 1: samples(sN) = level.hint_lo(i)
        sN = sN + 1: samples(sN) = level.hint_hi(i)
    Next i

    Dim sig As Double: sig = gc_significance(samples, sN)
    Dim exMean As Double: exMean = gc_mean(level.ex, level.ex_count)
    Dim negAllowed As Long: negAllowed = 0
    For i = 1 To sN
        If samples(i) < 0 Then negAllowed = 1: Exit For
    Next i

    ' ==========================================================================
    Application.ScreenUpdating = False
    Dim gc As Worksheet
    Set gc = src.Parent.Worksheets.Add(After:=src)
    gc.Name = gc_unique_name(src.Parent, IIf(alt, "_GC" & level.number & "alt", "_GC" & level.number))

    ' ---- setup block ----
    gc.Range("A2").Value = "Level N":            gc.Range("B2").Value = level.number
    gc.Range("A3").Value = "Points Per Game":    gc.Range("B3").Value = level.points
    gc.Range("A4").Value = "Game Ns Range":      gc.Range("B4").Value = level.games(1): gc.Range("C4").Value = level.games(level.game_count)
    gc.Range("A5").Value = "Example Answer":     gc.Range("B5").Value = exMean
    gc.Range("A6").Value = "Level Significance": gc.Range("B6").Value = sig
    gc.Range("A7").Value = "Hint 1 Range"
    gc.Range("A8").Value = "Hint 2 Range"
    gc.Range("A9").Value = "Hint 3 Range"
    For i = 1 To level.hint_count
        gc.Cells(6 + i, 2).Value = level.hint_lo(i)
        gc.Cells(6 + i, 3).Value = level.hint_hi(i)
        gc.Cells(6 + i, 4).Value = "game " & level.games(level.hint_row(i))
    Next i
    gc.Range("A10").Value = "Guess Center"
    gc.Range("B10").Formula = "=CEILING.MATH(IF(COUNT(B7:C9)=0,B5,0.5*B5+0.5*AVERAGE(B7:C9)),B6)"
    gc.Range("A11").Value = "Negative Allowed":  gc.Range("B11").Value = negAllowed
    ' last-button-press indicator (helps the operator see if they already reported a round)
    gc.Range("C5").Formula = "=IF(T5="""",""(no button pressed yet)"",""Last: ""&T5)"

    ' ---- feedback labels ----
    If alt Then
        gc.Range("N6").Value = "Tick each game the platform marked RIGHT, then click Next guess."
        gc.Range("N7").Value = "Ticked = confirmed (stays in Submit). Un-tick a confirmed game to revoke it."
    Else
        gc.Range("E6").Value = "Points on the platform (banked answers included):"
        gc.Range("N6").Value = "platform points"
        gc.Range("N7").Value = "(8+ / re-eval):"
    End If

    ' ---- diagnostics ----
    gc.Range("A12").Formula = "=COUNT(A14:A1000)"
    gc.Range("B12").Formula = "=COUNT(B14:B1000)"
    gc.Range("C12").Formula = "=COUNT(C14:C1000)"
    gc.Range("K12").Formula = "=COUNT(K14:K1000)"

    ' ---- table header ----
    gc.Range("A13").Value = HEADER_TEXT
    gc.Range("B13").Value = "Correct Answers"
    gc.Range("C13").Value = "Guess"
    gc.Range("D13").Value = "Submit  (copy this)"
    gc.Range("E13").Value = "Elim Min"
    gc.Range("F13").Value = "Elim Max"
    gc.Range("G13").Value = "Tried Extras"
    gc.Range("H13").Value = "Hint Lo"
    gc.Range("I13").Value = "Hint Hi"
    gc.Range("J13").Value = "Initial Guess"
    gc.Range("K13").Value = "Attribution"
    gc.Range("L13").Value = "Grp"
    If alt Then gc.Range("M13").Value = ALT_HEADER_TEXT

    ' ---- one row per game ----
    Dim rr As Long
    For i = 1 To level.game_count
        rr = 13 + i
        gc.Cells(rr, COL_GAME).Value = level.games(i)
        ' solved -> banked answer; else the active guess; else BLANK (not 0 - blank C
        ' coerces to 0, and 0 is a valid answer we must not submit for a held game)
        gc.Cells(rr, COL_SUBMIT).Formula = _
            "=IF(ISNUMBER(B" & rr & "),B" & rr & ",IF(C" & rr & "="""","""",C" & rr & "))"
        gc.Cells(rr, COL_INIT).Formula = "=$B$10"
    Next i
    For i = 1 To level.hint_count
        rr = 13 + level.hint_row(i)
        gc.Cells(rr, COL_INIT).Formula = "=CEILING.MATH(AVERAGE(B" & 6 + i & ":C" & 6 + i & "),$B$6)"
        gc.Cells(rr, COL_HLO).Value = level.hint_lo(i)
        gc.Cells(rr, COL_HHI).Value = level.hint_hi(i)
    Next i

    ' ---- resolver state = empty ----
    gc.Range(ST_DEPTH).Value = 0
    gc.Range(ST_SEQ).Value = 1
    gc.Range(ST_PARENTK).Value = 0
    gc.Range(ST_ROUND).Value = 0
    gc.Range(ST_LAST).Value = ""

    gc.Columns("A:L").AutoFit
    gc.Calculate

    Dim firstRow As Long, lastRow As Long
    If gc_locate(gc, firstRow, lastRow) Then
        gc_scan_regenerate gc, firstRow, lastRow, sig, (negAllowed <> 0)
        gc_format_sheet gc, firstRow, lastRow
        If alt Then
            gc_alt_format gc, firstRow, lastRow            ' hides E:L first, so the controls are placed on final positions
            gc_alt_place_controls gc, firstRow, lastRow
            gc_alt_sync_ticks gc, firstRow, lastRow
        Else
            gc_place_buttons gc
            gc_recaption gc
        End If
        gc_copy_submit gc, firstRow, lastRow
    End If

    Application.ScreenUpdating = True
    gc.Activate
    On Error Resume Next
    ActiveWindow.Zoom = 130
    On Error GoTo 0
    Exit Function
failed:
    gc_build_sheet = "The guess-and-check sheet could not be made. " & Err.Description
    Application.ScreenUpdating = True
End Function

' Every message goes through here. A script that runs Excel hidden gets it in the Immediate
' window, because nobody can close a message box there.
Public Sub gc_say(ByVal text As String, Optional ByVal icon As VbMsgBoxStyle = vbExclamation)
    If Application.Visible Then MsgBox text, icon, "Guess and Check" Else Debug.Print text
End Sub

Public Function gc_ask(ByVal text As String) As Boolean
    If Application.Visible Then gc_ask = (MsgBox(text, vbQuestion + vbYesNo, "Guess and Check") = vbYes)
End Function


'==============================================================================
' PUBLIC feedback handler (called by gc_buttons; the required argument keeps it
' out of Alt+F8). activeHits = number of the currently-SUBMITTED active guesses
' that were correct (confirmed answers are excluded - the caller already did
' points/P - confirmed, or a fixed 0..7 button).
'==============================================================================
Public Sub gc_feedback(ByVal activeHits As Long)
    Dim ws As Worksheet, firstRow As Long, lastRow As Long, sig As Double, neg As Boolean
    If Not gc_prep(ws, firstRow, lastRow, sig, neg) Then Exit Sub

    Dim attrib As Boolean: attrib = (gc_count(ws, firstRow, lastRow, COL_ATTR) > 0)
    Dim subCount As Long: subCount = gc_count(ws, firstRow, lastRow, COL_GUESS)

    ' ---- validation (protect state from a mis-read) ----
    If subCount = 0 Then
        gc_say "There is nothing submitted to score right now."
        Exit Sub
    End If
    If activeHits < 0 Or activeHits > subCount Then
        gc_say "That score implies " & activeHits & " correct among " & subCount & _
               " submitted guesses, which is impossible. Nothing was changed."
        Exit Sub
    End If
    If attrib Then
        Dim aSize As Long, bSize As Long, parentK As Long
        aSize = gc_count_tag(ws, firstRow, lastRow, GRP_ACTIVE)
        bSize = gc_count_tag(ws, firstRow, lastRow, GRP_SIB)
        parentK = CLng(ws.Range(ST_PARENTK).Value)
        If activeHits > parentK Or (parentK - activeHits) > bSize Then
            gc_say "That count is inconsistent with the group being resolved " & _
                   "(parent had " & parentK & " correct). Nothing was changed."
            Exit Sub
        End If
    End If

    ' the platform score the operator just clicked = (already-confirmed + activeHits) x P
    Dim confBefore As Long: confBefore = Application.WorksheetFunction.Count(ws.Range("B14:B100000"))
    Dim p As Double
    If IsNumeric(ws.Range(PTS_CELL).Value) Then p = CDbl(ws.Range(PTS_CELL).Value)

    Application.ScreenUpdating = False
    gc_snapshot ws, firstRow, lastRow                 ' undo point BEFORE any change

    If attrib Then
        gc_attrib_step ws, firstRow, lastRow, sig, neg, activeHits
    Else
        gc_scan_step ws, firstRow, lastRow, sig, neg, activeHits
    End If

    ws.Range(ST_ROUND).Value = CLng(ws.Range(ST_ROUND).Value) + 1
    If p > 0 Then
        gc_log ws, "Scored " & (confBefore + activeHits) * p & " pts  (" & activeHits & " new correct)"
    Else
        gc_log ws, activeHits & " new correct"
    End If
    gc_recaption ws
    gc_copy_submit ws, firstRow, lastRow
    Application.ScreenUpdating = True
End Sub

' PUBLIC undo (arg keeps it out of Alt+F8) - restore the pre-feedback snapshot.
Public Sub gc_apply_undo(ByVal ws As Worksheet)
    Dim firstRow As Long, lastRow As Long
    If Not gc_locate(ws, firstRow, lastRow) Then
        gc_say "This doesn't look like a guess-and-check sheet."
        Exit Sub
    End If
    If Trim$(CStr(ws.Cells(13, BAK_DATA_COL).Value)) = "" And _
       Trim$(CStr(ws.Cells(14, BAK_DATA_COL).Value)) = "" Then
        gc_say "There is no snapshot to undo yet.", vbInformation
        Exit Sub
    End If
    Application.ScreenUpdating = False

    ' restore B,C (cols 2,3) and E..M (cols 5..13; M = the alt variant's ticks); D is a formula, leave it
    ws.Range(ws.Cells(13, 2), ws.Cells(lastRow, 3)).Value = _
        ws.Range(ws.Cells(13, BAK_DATA_COL), ws.Cells(lastRow, BAK_DATA_COL + 1)).Value
    ws.Range(ws.Cells(13, 5), ws.Cells(lastRow, SNAP_LAST_COL)).Value = _
        ws.Range(ws.Cells(13, BAK_DATA_COL + 3), ws.Cells(lastRow, BAK_DATA_COL + SNAP_LAST_COL - 2)).Value
    ' restore scalars + stack (T..V)
    ws.Range(ws.Cells(1, 20), ws.Cells(60, 22)).Value = _
        ws.Range(ws.Cells(1, BAK_STATE_COL), ws.Cells(60, BAK_STATE_COL + 2)).Value

    gc_log ws, "Undo"
    gc_recaption ws
    gc_copy_submit ws, firstRow, lastRow
    Application.ScreenUpdating = True
    gc_say "Reverted to before the last feedback.", vbInformation
End Sub

' PUBLIC recovery from operator error (arg keeps it out of Alt+F8). Forgets which
' submitted answers were "confirmed" vs merely guessed, and re-derives purely from
' the fact that the CURRENT Submit column scored `truePoints`. It re-parks the whole
' current submission as one attribution group of known count truePoints/P, so a
' wrongly-confirmed answer is found and dropped. Solved-value / elimination history
' is kept, so the re-derivation is cheap.
Public Sub gc_do_reeval(ByVal ws As Worksheet, ByVal truePoints As Double)
    Dim fr As Long, lr As Long, sig As Double
    If Not gc_locate(ws, fr, lr) Then
        gc_say "This doesn't look like a guess-and-check sheet."
        Exit Sub
    End If
    sig = CDbl(ws.Range(SIG_CELL).Value)
    Dim nv As Variant: nv = ws.Range(NEG_CELL).Value
    Dim neg As Boolean: neg = (IsNumeric(nv) And Val(CStr(nv)) <> 0)
    Dim p As Double
    If IsNumeric(ws.Range(PTS_CELL).Value) Then p = CDbl(ws.Range(PTS_CELL).Value)
    If p <= 0 Then
        gc_say "Points Per Game (B3) is not set."
        Exit Sub
    End If
    Dim tc As Double: tc = truePoints / p
    If Abs(tc - CLng(tc)) > 0.000001 Then
        gc_say truePoints & " points is not a whole multiple of " & p & "."
        Exit Sub
    End If
    Dim trueCorrect As Long: trueCorrect = CLng(tc)

    ' count the current submission (non-blank Submit) before touching anything
    Dim r As Long, subN As Long
    For r = fr To lr
        If gc_num(ws, r, COL_SUBMIT) Then subN = subN + 1
    Next r
    If subN = 0 Then
        gc_say "Nothing is currently in the Submit column to re-evaluate."
        Exit Sub
    End If
    If trueCorrect < 0 Or trueCorrect > subN Then
        gc_say trueCorrect & " correct is impossible for the " & subN & " values now submitted."
        Exit Sub
    End If

    Application.ScreenUpdating = False
    gc_snapshot ws, fr, lr                       ' undo point

    ' abandon any in-flight attribution stack, then re-park the whole submission
    Dim gid As Long: gid = gc_new_gid(ws)
    ws.Range(ws.Cells(1, STK_ID_COL), ws.Cells(1000, STK_CNT_COL)).ClearContents
    ws.Range(ST_DEPTH).Value = 0
    ws.Range(ST_PARENTK).Value = 0
    Dim dv As Variant
    For r = fr To lr
        dv = ws.Cells(r, COL_SUBMIT).Value       ' read D BEFORE clearing B/C
        ws.Cells(r, COL_CORRECT).ClearContents   ' un-confirm
        ws.Cells(r, COL_GUESS).ClearContents
        If IsNumeric(dv) And Trim$(CStr(dv)) <> "" Then
            ws.Cells(r, COL_ATTR).Value = CDbl(dv)
            ws.Cells(r, COL_GRP).Value = gid
        Else
            ws.Cells(r, COL_ATTR).ClearContents
            ws.Cells(r, COL_GRP).ClearContents
        End If
    Next r

    gc_push ws, gid, trueCorrect
    gc_pump ws, fr, lr, sig, neg                 ' handles all/none/mixed

    ws.Range(ST_ROUND).Value = CLng(ws.Range(ST_ROUND).Value) + 1
    gc_log ws, "Re-evaluate from " & truePoints & " pts"
    gc_recaption ws
    gc_copy_submit ws, fr, lr
    Application.ScreenUpdating = True
    gc_say "Re-evaluated from " & truePoints & " points (" & trueCorrect & " of " & subN & _
           " correct). Paste the Submit column and carry on.", vbInformation
End Sub


'==============================================================================
' Scan step / attribution step (Private)
'==============================================================================
Private Sub gc_scan_step(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long, _
                         ByVal sig As Double, ByVal neg As Boolean, ByVal k As Long)
    Dim m As Long: m = gc_count(ws, fr, lr, COL_GUESS)
    Dim r As Long
    If k = 0 Then
        For r = fr To lr
            If gc_has(ws, r, COL_GUESS) Then
                gc_eliminate ws, r, CDbl(ws.Cells(r, COL_GUESS).Value), sig
                ws.Cells(r, COL_GUESS).ClearContents
            End If
        Next r
        gc_scan_regenerate ws, fr, lr, sig, neg
    ElseIf k = m Then
        For r = fr To lr
            If gc_has(ws, r, COL_GUESS) Then
                ws.Cells(r, COL_CORRECT).Value = ws.Cells(r, COL_GUESS).Value
                ws.Cells(r, COL_GUESS).ClearContents
            End If
        Next r
        gc_scan_regenerate ws, fr, lr, sig, neg
    Else
        ' park the whole submitted set as one group of known count k, then resolve
        Dim gid As Long: gid = gc_new_gid(ws)
        For r = fr To lr
            If gc_has(ws, r, COL_GUESS) Then
                ws.Cells(r, COL_ATTR).Value = ws.Cells(r, COL_GUESS).Value
                ws.Cells(r, COL_GRP).Value = gid
                ws.Cells(r, COL_GUESS).ClearContents
            End If
        Next r
        gc_push ws, gid, k
        gc_pump ws, fr, lr, sig, neg
    End If
End Sub

Private Sub gc_attrib_step(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long, _
                           ByVal sig As Double, ByVal neg As Boolean, ByVal a As Long)
    Dim parentK As Long: parentK = CLng(ws.Range(ST_PARENTK).Value)
    gc_absorb ws, fr, lr, GRP_ACTIVE, a, sig          ' tested half
    gc_absorb ws, fr, lr, GRP_SIB, parentK - a, sig   ' sibling, count carried for free
    gc_pump ws, fr, lr, sig, neg
End Sub

' Resolve every row tagged `tag`, whose known correct-count is `cnt`:
'   0        -> all wrong  (eliminate, free)
'   size     -> all right  (solve)
'   mixed    -> becomes a fresh pending group on the stack
Private Sub gc_absorb(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long, _
                      ByVal tag As Long, ByVal cnt As Long, ByVal sig As Double)
    Dim rows() As Long, n As Long
    gc_collect_tag ws, fr, lr, tag, rows, n
    If n = 0 Then Exit Sub
    Dim i As Long, r As Long
    If cnt <= 0 Then
        For i = 1 To n
            r = rows(i)
            gc_eliminate ws, r, CDbl(ws.Cells(r, COL_ATTR).Value), sig
            ws.Cells(r, COL_ATTR).ClearContents
            ws.Cells(r, COL_GRP).ClearContents
            ws.Cells(r, COL_GUESS).ClearContents
        Next i
    ElseIf cnt >= n Then
        For i = 1 To n
            r = rows(i)
            ws.Cells(r, COL_CORRECT).Value = ws.Cells(r, COL_ATTR).Value
            ws.Cells(r, COL_ATTR).ClearContents
            ws.Cells(r, COL_GRP).ClearContents
            ws.Cells(r, COL_GUESS).ClearContents
        Next i
    Else
        Dim gid As Long: gid = gc_new_gid(ws)
        For i = 1 To n
            r = rows(i)
            ws.Cells(r, COL_GRP).Value = gid
            ws.Cells(r, COL_GUESS).ClearContents
        Next i
        gc_push ws, gid, cnt
    End If
End Sub

' Process the stack until a group must be tested (submission set) or it is empty
' (attribution done -> back to scanning).
Private Sub gc_pump(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long, _
                    ByVal sig As Double, ByVal neg As Boolean)
    Do
        If gc_depth(ws) = 0 Then
            gc_scan_regenerate ws, fr, lr, sig, neg
            Exit Sub
        End If
        Dim gid As Long, cnt As Long
        gc_pop ws, gid, cnt
        Dim rows() As Long, n As Long
        gc_collect_tag ws, fr, lr, gid, rows, n
        Dim i As Long, r As Long
        If cnt <= 0 Or n = 0 Then
            For i = 1 To n
                r = rows(i)
                gc_eliminate ws, r, CDbl(ws.Cells(r, COL_ATTR).Value), sig
                ws.Cells(r, COL_ATTR).ClearContents: ws.Cells(r, COL_GRP).ClearContents
            Next i
        ElseIf cnt >= n Then
            For i = 1 To n
                r = rows(i)
                ws.Cells(r, COL_CORRECT).Value = ws.Cells(r, COL_ATTR).Value
                ws.Cells(r, COL_ATTR).ClearContents: ws.Cells(r, COL_GRP).ClearContents
            Next i
        Else
            ' Split into an active half (submitted) and a held sibling. If the group
            ' mixes hinted and un-hinted games, split along THAT boundary - the hinted
            ' games are few and have tight ranges, so isolating them resolves them (and
            ' frees the whole un-hinted bulk when they account for the count) without
            ' dragging every un-hinted game through the bisection. Otherwise split in
            ' half by row order.
            Dim nHinted As Long
            For i = 1 To n
                If gc_is_hinted_row(ws, rows(i)) Then nHinted = nHinted + 1
            Next i
            Dim byHint As Boolean: byHint = (nHinted > 0 And nHinted < n)
            Dim keep As Long: keep = (n + 1) \ 2
            Dim goActive As Boolean
            For i = 1 To n
                r = rows(i)
                If byHint Then goActive = gc_is_hinted_row(ws, r) Else goActive = (i <= keep)
                If goActive Then
                    ws.Cells(r, COL_GRP).Value = GRP_ACTIVE
                    ws.Cells(r, COL_GUESS).Value = ws.Cells(r, COL_ATTR).Value
                Else
                    ws.Cells(r, COL_GRP).Value = GRP_SIB
                    ws.Cells(r, COL_GUESS).ClearContents
                End If
            Next i
            ws.Range(ST_PARENTK).Value = cnt
            Exit Sub                                   ' wait for the operator to report A's count
        End If
    Loop
End Sub


'==============================================================================
' Value scan (Private)
'==============================================================================

' Rebuild the Guess column for a fresh scanning round. Solved games stay blank;
' every unsolved game gets its next candidate (priority values, then outward
' scan). Also clears any attribution scratch (we are back in scan mode).
Private Sub gc_scan_regenerate(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long, _
                               ByVal sig As Double, ByVal neg As Boolean)
    Dim r As Long
    For r = fr To lr
        ws.Cells(r, COL_GUESS).ClearContents
        ws.Cells(r, COL_ATTR).ClearContents
        ws.Cells(r, COL_GRP).ClearContents
    Next r

    ' solved values -> centre + priority list
    Dim sv() As Double, ns As Long
    gc_gather_solved ws, fr, lr, sv, ns
    Dim baseCenter As Double: baseCenter = CDbl(ws.Range(CENTER_CELL).Value)
    Dim center As Double: center = gc_center(sv, ns, baseCenter)
    Dim prio() As Double, np As Long
    gc_priority_values sv, ns, sig, prio, np

    Dim nUnsolved As Long, nGuess As Long, g As Variant
    For r = fr To lr
        If Not gc_is_solved(ws, r) Then
            nUnsolved = nUnsolved + 1
            g = gc_next_guess(ws, r, sig, neg, center, prio, np)
            If Not IsEmpty(g) Then ws.Cells(r, COL_GUESS).Value = CDbl(g): nGuess = nGuess + 1
        End If
    Next r

    If nUnsolved > 0 And nGuess = 0 Then
        gc_say "Every remaining game is a hinted game whose hint range is fully " & _
               "eliminated. Check the hints / significance (" & SIG_CELL & ")."
    End If
End Sub

' Next value to try for game r. Priority values first (confirmed elsewhere, then
' example) if untried & in-bounds, else the nearest-to-centre untried value.
' Returns Empty only when a HINTED game's hard range is exhausted.
Private Function gc_next_guess(ByVal ws As Worksheet, ByVal r As Long, ByVal sig As Double, _
                               ByVal neg As Boolean, ByVal center As Double, _
                               ByRef prio() As Double, ByVal np As Long) As Variant
    Dim hardLo As Boolean, hardHi As Boolean, lo As Double, hi As Double
    hardLo = gc_num(ws, r, COL_HLO): If hardLo Then lo = CDbl(ws.Cells(r, COL_HLO).Value)
    hardHi = gc_num(ws, r, COL_HHI): If hardHi Then hi = CDbl(ws.Cells(r, COL_HHI).Value)
    Dim eps As Double: eps = sig * 0.000001

    Dim i As Long, v As Double
    For i = 1 To np
        v = prio(i)
        If gc_in_bounds(v, hardLo, lo, hardHi, hi, neg, eps) Then
            If Not gc_tried(ws, r, v, sig) Then gc_next_guess = v: Exit Function
        End If
    Next i

    ' outward scan from the (grid-snapped) centre. A candidate is only returned if
    ' it is inside BOTH bounds (gc_in_bounds); the single-sided loPast/hiPast tests
    ' are only for deciding a hinted range is exhausted (never fires when unbounded).
    Dim c As Double: c = gc_snap(center, sig)
    If hardLo And c < lo Then c = gc_snap(lo, sig)          ' start at the wall: a far centre would never reach it
    If hardHi And c > hi Then c = gc_snap(hi, sig)
    Dim k As Long, vlo As Double, vhi As Double, loPast As Boolean, hiPast As Boolean
    For k = 0 To 200000
        vlo = c - k * sig: vhi = c + k * sig
        If gc_in_bounds(vlo, hardLo, lo, hardHi, hi, neg, eps) Then
            If Not gc_tried(ws, r, vlo, sig) Then gc_next_guess = vlo: Exit Function
        End If
        If k > 0 Then
            If gc_in_bounds(vhi, hardLo, lo, hardHi, hi, neg, eps) Then
                If Not gc_tried(ws, r, vhi, sig) Then gc_next_guess = vhi: Exit Function
            End If
        End If
        loPast = (hardLo And vlo < lo - eps) Or ((Not neg) And vlo < -eps)
        hiPast = (hardHi And vhi > hi + eps)
        If loPast And hiPast Then Exit For         ' hinted game: whole range tried -> exhausted
    Next k
    gc_next_guess = Empty
End Function

' Fold a proven-wrong value into game r's tried state: extend the contiguous block
' when adjacent (then swallow any extras it now touches), otherwise record it in the
' Tried Extras list.
Private Sub gc_eliminate(ByVal ws As Worksheet, ByVal r As Long, ByVal v As Double, ByVal sig As Double)
    Dim eps As Double: eps = sig * 0.000001
    If Not gc_num(ws, r, COL_EMIN) Then
        ws.Cells(r, COL_EMIN).Value = v: ws.Cells(r, COL_EMAX).Value = v
        Exit Sub
    End If
    Dim emin As Double, emax As Double
    emin = CDbl(ws.Cells(r, COL_EMIN).Value): emax = CDbl(ws.Cells(r, COL_EMAX).Value)
    If v >= emin - eps And v <= emax + eps Then Exit Sub          ' already in block
    If Abs(v - (emin - sig)) < eps Then
        ws.Cells(r, COL_EMIN).Value = v: gc_absorb_extras ws, r, sig
    ElseIf Abs(v - (emax + sig)) < eps Then
        ws.Cells(r, COL_EMAX).Value = v: gc_absorb_extras ws, r, sig
    Else
        gc_tried_add ws, r, v, sig                                ' non-adjacent -> extras
    End If
End Sub

' Pull any Tried-Extras value now adjacent to the block's edges into the block, so
' block + extras never leave a contiguous run split (cosmetic + keeps extras short).
Private Sub gc_absorb_extras(ByVal ws As Worksheet, ByVal r As Long, ByVal sig As Double)
    If Not gc_num(ws, r, COL_EMIN) Then Exit Sub
    Dim emin As Double, emax As Double, changed As Boolean
    emin = CDbl(ws.Cells(r, COL_EMIN).Value): emax = CDbl(ws.Cells(r, COL_EMAX).Value)
    Do
        changed = False
        If gc_extra_remove(ws, r, emax + sig, sig) Then emax = emax + sig: changed = True
        If gc_extra_remove(ws, r, emin - sig, sig) Then emin = emin - sig: changed = True
    Loop While changed
    ws.Cells(r, COL_EMIN).Value = emin: ws.Cells(r, COL_EMAX).Value = emax
End Sub

' Remove value v from game r's Tried Extras list; True if it was there.
Private Function gc_extra_remove(ByVal ws As Worksheet, ByVal r As Long, ByVal v As Double, ByVal sig As Double) As Boolean
    Dim s As String: s = CStr(ws.Cells(r, COL_TRIED).Value)
    If Len(s) = 0 Then Exit Function
    Dim eps As Double: eps = sig * 0.000001
    Dim parts() As String, i As Long, out As String, found As Boolean
    parts = Split(s, ",")
    For i = LBound(parts) To UBound(parts)
        If Len(Trim$(parts(i))) > 0 Then
            If (Not found) And Abs(CDbl(parts(i)) - v) < eps Then
                found = True
            Else
                If Len(out) = 0 Then out = Trim$(parts(i)) Else out = out & "," & Trim$(parts(i))
            End If
        End If
    Next i
    If found Then ws.Cells(r, COL_TRIED).Value = out
    gc_extra_remove = found
End Function

' Has game r already tried value v? (contiguous block OR the extras list)
Private Function gc_tried(ByVal ws As Worksheet, ByVal r As Long, ByVal v As Double, ByVal sig As Double) As Boolean
    Dim eps As Double: eps = sig * 0.000001
    If gc_num(ws, r, COL_EMIN) Then
        If v >= CDbl(ws.Cells(r, COL_EMIN).Value) - eps And _
           v <= CDbl(ws.Cells(r, COL_EMAX).Value) + eps Then gc_tried = True: Exit Function
    End If
    Dim s As String: s = CStr(ws.Cells(r, COL_TRIED).Value)
    If Len(s) = 0 Then Exit Function
    Dim parts() As String, i As Long
    parts = Split(s, ",")
    For i = LBound(parts) To UBound(parts)
        If Len(Trim$(parts(i))) > 0 Then
            If Abs(CDbl(parts(i)) - v) < eps Then gc_tried = True: Exit Function
        End If
    Next i
End Function

Private Sub gc_tried_add(ByVal ws As Worksheet, ByVal r As Long, ByVal v As Double, ByVal sig As Double)
    If gc_tried(ws, r, v, sig) Then Exit Sub
    Dim s As String: s = CStr(ws.Cells(r, COL_TRIED).Value)
    If Len(s) = 0 Then s = CStr(v) Else s = s & "," & CStr(v)
    ws.Cells(r, COL_TRIED).Value = s
End Sub

Private Function gc_in_bounds(ByVal v As Double, ByVal hardLo As Boolean, ByVal lo As Double, _
                              ByVal hardHi As Boolean, ByVal hi As Double, _
                              ByVal neg As Boolean, ByVal eps As Double) As Boolean
    If hardLo And v < lo - eps Then Exit Function
    If hardHi And v > hi + eps Then Exit Function
    If (Not neg) And v < -eps Then Exit Function
    gc_in_bounds = True
End Function

Private Function gc_snap(ByVal x As Double, ByVal sig As Double) As Double
    gc_snap = Round(x / sig, 0) * sig             ' CLng would overflow above 2 billion
End Function


'==============================================================================
' Centre + priority values (Private)
'==============================================================================
Private Sub gc_gather_solved(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long, _
                             ByRef sv() As Double, ByRef n As Long)
    ReDim sv(1 To (lr - fr + 1)): n = 0
    Dim r As Long, v As Variant
    For r = fr To lr
        v = ws.Cells(r, COL_CORRECT).Value
        If IsNumeric(v) And Trim$(CStr(v)) <> "" Then n = n + 1: sv(n) = CDbl(v)
    Next r
End Sub

' Search centre: mode of solved answers if one repeats, else their median, else
' the (example/hint-blended) build centre. Solved data beats the seed once it exists.
Private Function gc_center(ByRef sv() As Double, ByVal n As Long, ByVal fallback As Double) As Double
    If n = 0 Then gc_center = fallback: Exit Function
    Dim a() As Double: a = gc_sorted(sv, n)
    Dim bestV As Double, bestF As Long, curV As Double, curF As Long, i As Long
    bestF = 0: curF = 0
    For i = 1 To n
        If i = 1 Or a(i) <> curV Then curV = a(i): curF = 1 Else curF = curF + 1
        If curF > bestF Then bestF = curF: bestV = curV
    Next i
    If bestF > 1 Then gc_center = bestV Else gc_center = a((n + 1) \ 2)   ' mode, else median
End Function

' Priority list: the distinct CONFIRMED values on this level, most frequent first
' (ties low). These are the values worth re-testing across the other games first,
' because a level's answers tend to repeat. The example answer is deliberately NOT
' here - it is a different game's answer and already feeds the centre (B10); round 1
' (nothing solved) therefore probes the centre, not the example.
Private Sub gc_priority_values(ByRef sv() As Double, ByVal n As Long, _
                               ByVal sig As Double, ByRef prio() As Double, ByRef np As Long)
    np = 0
    If n = 0 Then ReDim prio(1 To 1): Exit Sub
    ReDim prio(1 To n)
    Dim eps As Double: eps = sig * 0.000001
    Dim a() As Double: a = gc_sorted(sv, n)
    ' distinct values + frequency
    Dim vals() As Double, fq() As Long, d As Long, i As Long, isNew As Boolean
    ReDim vals(1 To n): ReDim fq(1 To n): d = 0
    For i = 1 To n
        If d = 0 Then                          ' VBA has no short-circuit: guard vals(d) separately
            isNew = True
        Else
            isNew = (Abs(a(i) - vals(d)) > eps)
        End If
        If isNew Then
            d = d + 1: vals(d) = a(i): fq(d) = 1
        Else
            fq(d) = fq(d) + 1
        End If
    Next i
    ' selection-sort distinct by freq desc (ties keep ascending value)
    Dim j As Long, bi As Long
    For i = 1 To d
        bi = i
        For j = i + 1 To d
            If fq(j) > fq(bi) Then bi = j
        Next j
        If bi <> i Then
            Dim tv As Double, tf As Long
            tv = vals(i): vals(i) = vals(bi): vals(bi) = tv
            tf = fq(i): fq(i) = fq(bi): fq(bi) = tf
        End If
        np = np + 1: prio(np) = vals(i)
    Next i
End Sub

Private Function gc_sorted(ByRef src() As Double, ByVal n As Long) As Double()
    Dim a() As Double: ReDim a(1 To n)
    Dim i As Long: For i = 1 To n: a(i) = src(i): Next i
    Dim j As Long, key As Double
    For i = 2 To n
        key = a(i): j = i - 1
        Do While j >= 1
            If a(j) <= key Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = key
    Next i
    gc_sorted = a
End Function


'==============================================================================
' Resolver stack + small utilities (Private)
'==============================================================================
Private Function gc_depth(ByVal ws As Worksheet) As Long
    gc_depth = CLng(ws.Range(ST_DEPTH).Value)
End Function
Private Function gc_new_gid(ByVal ws As Worksheet) As Long
    gc_new_gid = CLng(ws.Range(ST_SEQ).Value)
    ws.Range(ST_SEQ).Value = gc_new_gid + 1
End Function
Private Sub gc_push(ByVal ws As Worksheet, ByVal gid As Long, ByVal cnt As Long)
    Dim d As Long: d = gc_depth(ws) + 1
    ws.Cells(d, STK_ID_COL).Value = gid
    ws.Cells(d, STK_CNT_COL).Value = cnt
    ws.Range(ST_DEPTH).Value = d
End Sub
Private Sub gc_pop(ByVal ws As Worksheet, ByRef gid As Long, ByRef cnt As Long)
    Dim d As Long: d = gc_depth(ws)
    gid = CLng(ws.Cells(d, STK_ID_COL).Value)
    cnt = CLng(ws.Cells(d, STK_CNT_COL).Value)
    ws.Cells(d, STK_ID_COL).ClearContents: ws.Cells(d, STK_CNT_COL).ClearContents
    ws.Range(ST_DEPTH).Value = d - 1
End Sub

Private Function gc_prep(ByRef ws As Worksheet, ByRef fr As Long, ByRef lr As Long, _
                         ByRef sig As Double, ByRef neg As Boolean) As Boolean
    Set ws = ActiveSheet
    If Not gc_locate(ws, fr, lr) Then
        gc_say "This doesn't look like a guess-and-check sheet."
        Exit Function
    End If
    sig = CDbl(ws.Range(SIG_CELL).Value)
    Dim nv As Variant: nv = ws.Range(NEG_CELL).Value
    neg = (IsNumeric(nv) And Val(CStr(nv)) <> 0)
    gc_prep = True
End Function

Private Function gc_locate(ByVal ws As Worksheet, ByRef fr As Long, ByRef lr As Long) As Boolean
    fr = 0
    Dim r As Long
    For r = 1 To 100
        If LCase$(Trim$(CStr(ws.Cells(r, COL_GAME).Value))) = LCase$(HEADER_TEXT) Then fr = r + 1: Exit For
    Next r
    If fr = 0 Then Exit Function
    lr = ws.Cells(ws.Rows.Count, COL_GAME).End(xlUp).Row
    gc_locate = (lr >= fr)
End Function

Private Function gc_has(ByVal ws As Worksheet, ByVal r As Long, ByVal col As Long) As Boolean
    gc_has = (Trim$(CStr(ws.Cells(r, col).Value)) <> "")
End Function
Private Function gc_num(ByVal ws As Worksheet, ByVal r As Long, ByVal col As Long) As Boolean
    Dim v As Variant: v = ws.Cells(r, col).Value
    gc_num = (IsNumeric(v) And Trim$(CStr(v)) <> "")
End Function
Private Function gc_is_solved(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    gc_is_solved = gc_num(ws, r, COL_CORRECT)
End Function
' A game with a hard hint bound (small, walled search space).
Private Function gc_is_hinted_row(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    gc_is_hinted_row = (gc_num(ws, r, COL_HLO) Or gc_num(ws, r, COL_HHI))
End Function
Private Function gc_count(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long, ByVal col As Long) As Long
    Dim r As Long
    For r = fr To lr
        If gc_has(ws, r, col) Then gc_count = gc_count + 1
    Next r
End Function
Private Function gc_count_tag(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long, ByVal tag As Long) As Long
    Dim r As Long
    For r = fr To lr
        If gc_num(ws, r, COL_GRP) Then If CLng(ws.Cells(r, COL_GRP).Value) = tag Then gc_count_tag = gc_count_tag + 1
    Next r
End Function
Private Sub gc_collect_tag(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long, _
                           ByVal tag As Long, ByRef rows() As Long, ByRef n As Long)
    ReDim rows(1 To (lr - fr + 1)): n = 0
    Dim r As Long
    For r = fr To lr
        If gc_num(ws, r, COL_GRP) Then If CLng(ws.Cells(r, COL_GRP).Value) = tag Then n = n + 1: rows(n) = r
    Next r
End Sub

' Copy the Submit column (confirmed answers + active guesses) for the operator.
Private Sub gc_copy_submit(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long)
    If Not Application.Visible Then Exit Sub                 ' a test must not touch the clipboard
    ws.Range(ws.Cells(fr, COL_SUBMIT), ws.Cells(lr, COL_SUBMIT)).Copy
End Sub

' Record the last button press (with a timestamp) for the C5 indicator.
Private Sub gc_log(ByVal ws As Worksheet, ByVal msg As String)
    ws.Range(ST_LAST).Value = msg & "   @ " & Format$(Now, "h:mm:ss AM/PM")
End Sub

' Snapshot mutable state (values only, no clipboard) for one-level undo.
' Covers B..M so the alt variant's tick column is restored with everything else.
Private Sub gc_snapshot(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long)
    ws.Range(ws.Cells(13, BAK_DATA_COL), ws.Cells(lr, BAK_DATA_COL + SNAP_LAST_COL - 2)).Value = _
        ws.Range(ws.Cells(13, 2), ws.Cells(lr, SNAP_LAST_COL)).Value
    ws.Range(ws.Cells(1, BAK_STATE_COL), ws.Cells(60, BAK_STATE_COL + 2)).Value = _
        ws.Range(ws.Cells(1, 20), ws.Cells(60, 22)).Value
End Sub


'==============================================================================
' Per-game feedback variant (create_gc_sheet_alt)
'==============================================================================

' PUBLIC "Next guess" handler for the per-game variant (called by gc_buttons; the
' argument keeps it out of Alt+F8). Reads the tick column:
'   guess out + ticked      -> confirmed (copied to Correct Answers)
'   guess out + not ticked  -> wrong (eliminated: block / Tried Extras)
'   confirmed + un-ticked   -> revoked (after a confirm prompt): its answer is
'                              eliminated and the game is searched again
' then every unsolved game gets its next candidate (same value search as the
' count version) and the ticks are re-synced so ticked = confirmed.
Public Sub gc_alt_feedback(ByVal ws As Worksheet)
    Dim fr As Long, lr As Long
    If Not gc_locate(ws, fr, lr) Then
        gc_say "This doesn't look like a guess-and-check sheet."
        Exit Sub
    End If
    If Not gc_alt_is_alt_sheet(ws, fr) Then
        gc_say "This sheet has no '" & ALT_HEADER_TEXT & "' tick column - use its own feedback buttons."
        Exit Sub
    End If
    Dim sig As Double: sig = CDbl(ws.Range(SIG_CELL).Value)
    Dim nv As Variant: nv = ws.Range(NEG_CELL).Value
    Dim neg As Boolean: neg = (IsNumeric(nv) And Val(CStr(nv)) <> 0)

    ' ---- tally first (no state change until we know there is something to do) ----
    Dim r As Long, nRight As Long, nWrong As Long, nRevoked As Long
    For r = fr To lr
        If gc_has(ws, r, COL_GUESS) Then
            If gc_alt_ticked(ws, r) Then nRight = nRight + 1 Else nWrong = nWrong + 1
        ElseIf gc_is_solved(ws, r) Then
            If Not gc_alt_ticked(ws, r) Then nRevoked = nRevoked + 1
        End If
    Next r
    If nRight + nWrong + nRevoked = 0 Then
        gc_say "Nothing to score: no guesses are out and no confirmed game has been un-ticked."
        Exit Sub
    End If
    If nRevoked > 0 Then
        If Not gc_ask(nRevoked & " confirmed game(s) have been un-ticked." & vbLf & vbLf & _
                      "Treat their answers as WRONG and search them again?" & vbLf & _
                      "(No = keep them confirmed and score only the current guesses.)") Then nRevoked = 0
    End If

    Application.ScreenUpdating = False
    gc_snapshot ws, fr, lr                                   ' undo point BEFORE any change
    For r = fr To lr
        If gc_has(ws, r, COL_GUESS) Then
            If gc_alt_ticked(ws, r) Then
                ws.Cells(r, COL_CORRECT).Value = ws.Cells(r, COL_GUESS).Value
            Else
                gc_eliminate ws, r, CDbl(ws.Cells(r, COL_GUESS).Value), sig
            End If
            ws.Cells(r, COL_GUESS).ClearContents
        ElseIf nRevoked > 0 And gc_is_solved(ws, r) Then
            If Not gc_alt_ticked(ws, r) Then
                gc_eliminate ws, r, CDbl(ws.Cells(r, COL_CORRECT).Value), sig
                ws.Cells(r, COL_CORRECT).ClearContents
            End If
        End If
    Next r
    gc_scan_regenerate ws, fr, lr, sig, neg
    gc_alt_sync_ticks ws, fr, lr

    ws.Range(ST_ROUND).Value = CLng(ws.Range(ST_ROUND).Value) + 1
    Dim msg As String: msg = nRight & " right, " & nWrong & " wrong"
    If nRevoked > 0 Then msg = msg & ", " & nRevoked & " revoked"
    gc_log ws, msg
    gc_copy_submit ws, fr, lr
    Application.ScreenUpdating = True
End Sub

' PUBLIC "Tick all" / "Clear ticks" (arg keeps it out of Alt+F8): sets the tick on
' every game that currently has a guess out. Confirmed games keep their tick.
Public Sub gc_alt_set_ticks(ByVal ws As Worksheet, ByVal tick As Boolean)
    Dim fr As Long, lr As Long
    If Not gc_locate(ws, fr, lr) Then
        gc_say "This doesn't look like a guess-and-check sheet."
        Exit Sub
    End If
    If Not gc_alt_is_alt_sheet(ws, fr) Then Exit Sub
    Dim r As Long
    For r = fr To lr
        If gc_has(ws, r, COL_GUESS) Then ws.Cells(r, COL_CHK).Value = tick
    Next r
End Sub

' The per-game sheet is recognised by its "Right?" header over the tick column;
' guards the alt handlers against a count-feedback sheet, where every guess
' would otherwise read as un-ticked = wrong.
Private Function gc_alt_is_alt_sheet(ByVal ws As Worksheet, ByVal fr As Long) As Boolean
    gc_alt_is_alt_sheet = (LCase$(Trim$(CStr(ws.Cells(fr - 1, COL_CHK).Value))) = LCase$(ALT_HEADER_TEXT))
End Function

' Tick state of game r: the box's linked cell holds TRUE/FALSE (anything else = no tick).
Private Function gc_alt_ticked(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim v As Variant: v = ws.Cells(r, COL_CHK).Value
    If VarType(v) = vbBoolean Then gc_alt_ticked = v
End Function

' After a round: ticked = confirmed, so the operator only ticks what is newly right.
Private Sub gc_alt_sync_ticks(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long)
    Dim r As Long
    For r = fr To lr
        ws.Cells(r, COL_CHK).Value = gc_is_solved(ws, r)
    Next r
End Sub

' One form-control tick box per game row, centred on its column-M cell and linked
' to it (so VBA reads the state from the cell, and writing the cell moves the box),
' plus the variant's buttons: Next guess, Undo (shared with the count version),
' Tick all, Clear ticks. With E:L hidden (gc_alt_format) column M sits right next
' to Submit, so the box is beside the guess it refers to; the buttons go in N:R,
' the first visible columns after it.
Private Sub gc_alt_place_controls(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long)
    Dim r As Long, cell As Range, cb As Object
    For r = fr To lr
        Set cell = ws.Cells(r, COL_CHK)
        Set cb = ws.CheckBoxes.Add(cell.Left + (cell.Width - 14) / 2, cell.Top, 14, cell.Height)
        cb.Name = "gc_chk_" & r
        cb.Caption = ""
        cb.LinkedCell = cell.Address(False, False)
        cb.Placement = xlMoveAndSize
        cb.Value = xlOff
    Next r
    gc_add_button ws, ws.Range("N8:P9"), "gc_alt_next", "gc_btnNext"
    gc_add_button ws, ws.Range("Q8:R9"), "gc_undo", "gc_btnUndo"
    gc_add_button ws, ws.Range("N10:O11"), "gc_alt_all", "gc_btnTickAll"
    gc_add_button ws, ws.Range("P10:Q11"), "gc_alt_none", "gc_btnTickNone"
    On Error Resume Next
    ws.Buttons("gc_btnNext").Caption = "Next guess"
    ws.Buttons("gc_btnNext").Font.Bold = True
    ws.Buttons("gc_btnUndo").Caption = "Undo"
    ws.Buttons("gc_btnTickAll").Caption = "Tick all"
    ws.Buttons("gc_btnTickNone").Caption = "Clear ticks"
    On Error GoTo 0
End Sub

' Cosmetic tweaks on top of gc_format_sheet for the per-game variant.
Private Sub gc_alt_format(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long)
    Dim hdr As Long: hdr = fr - 1
    With ws
        .Range("A1").Value = "Guess & Check (per-game feedback)  -  Level " & .Range("B2").Value
        With .Cells(hdr, COL_CHK)
            .Interior.Color = RGB(47, 117, 181): .Font.Color = RGB(255, 255, 255): .Font.Bold = True
            .HorizontalAlignment = xlCenter: .WrapText = True
        End With
        With .Range(.Cells(fr, COL_CHK), .Cells(lr, COL_CHK))
            .NumberFormat = ";;;"                    ' TRUE/FALSE stays readable to VBA, invisible behind the box
            .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(200, 200, 200)
            .HorizontalAlignment = xlCenter
        End With
        .Columns(COL_CHK).ColumnWidth = 8
        ' Hide the search's internal state (Elim Min/Max, Tried Extras, hint walls,
        ' initial guess, attribution scratch) so the tick column lands right beside
        ' Submit: the operator reads Game | Correct | Guess | Submit | Right?. Unhide
        ' E:L to inspect the state; nothing there is edited by hand.
        .Columns("E:L").Hidden = True
        .Columns("N:R").ColumnWidth = 10
        With .Range(FB_CELL)                        ' no "8+ points" entry cell on this variant
            .Interior.ColorIndex = xlNone: .Borders.LineStyle = xlNone
        End With
        .Range("N6").Font.Bold = True: .Range("N7").Font.Size = 9
    End With
End Sub


'==============================================================================
' Buttons + formatting (Private)
'==============================================================================
Private Sub gc_place_buttons(ByVal ws As Worksheet)
    gc_add_button ws, ws.Range("E8:F9"), "gc_fb0", "gc_btn0"
    gc_add_button ws, ws.Range("G8:H9"), "gc_fb1", "gc_btn1"
    gc_add_button ws, ws.Range("I8:J9"), "gc_fb2", "gc_btn2"
    gc_add_button ws, ws.Range("K8:L9"), "gc_fb3", "gc_btn3"
    gc_add_button ws, ws.Range("E10:F11"), "gc_fb4", "gc_btn4"
    gc_add_button ws, ws.Range("G10:H11"), "gc_fb5", "gc_btn5"
    gc_add_button ws, ws.Range("I10:J11"), "gc_fb6", "gc_btn6"
    gc_add_button ws, ws.Range("K10:L11"), "gc_fb7", "gc_btn7"
    gc_add_button ws, ws.Range("O8:P9"), "gc_fbN", "gc_btnN"
    gc_add_button ws, ws.Range("O10:P11"), "gc_undo", "gc_btnUndo"
    gc_add_button ws, ws.Range("Q8:R11"), "gc_reeval", "gc_btnReeval"
End Sub

Private Sub gc_add_button(ByVal ws As Worksheet, ByVal rng As Range, ByVal macro As String, ByVal nm As String)
    Dim b As Object
    Set b = ws.Buttons.Add(rng.Left, rng.Top, rng.Width, rng.Height)
    b.Name = nm
    b.OnAction = macro
End Sub

' Re-label the buttons to the ABSOLUTE score the platform will show: a button for
' "j more correct" reads (confirmed + j) * P. Refreshed after every feedback.
Private Sub gc_recaption(ByVal ws As Worksheet)
    Dim p As Double, confirmed As Long
    If IsNumeric(ws.Range(PTS_CELL).Value) Then p = CDbl(ws.Range(PTS_CELL).Value)
    confirmed = Application.WorksheetFunction.Count(ws.Range("B14:B100000"))
    Dim j As Long
    On Error Resume Next
    For j = 0 To 7
        ws.Buttons("gc_btn" & j).Caption = gc_pts_caption(confirmed + j, p)
    Next j
    ws.Buttons("gc_btnN").Caption = "8+ pts"
    ws.Buttons("gc_btnUndo").Caption = "Undo"
    ws.Buttons("gc_btnReeval").Caption = "Re-evaluate" & vbLf & "(from N8 points)"
    On Error GoTo 0
End Sub

Private Function gc_pts_caption(ByVal correctTotal As Long, ByVal p As Double) As String
    If p > 0 Then gc_pts_caption = CStr(correctTotal * p) Else gc_pts_caption = CStr(correctTotal)
End Function

Private Sub gc_format_sheet(ByVal ws As Worksheet, ByVal fr As Long, ByVal lr As Long)
    Dim hdr As Long: hdr = fr - 1
    Dim cNavy As Long, cLabel As Long, cGreen As Long, cSubmitH As Long, cSubmit As Long, cHead As Long, cInput As Long, cGrid As Long
    cNavy = RGB(31, 78, 120): cLabel = RGB(221, 235, 247): cGreen = RGB(226, 239, 218)
    cSubmitH = RGB(191, 143, 0): cSubmit = RGB(255, 242, 204): cHead = RGB(47, 117, 181)
    cInput = RGB(255, 255, 204): cGrid = RGB(200, 200, 200)
    With ws
        .Range("A1").Value = "Guess & Check  -  Level " & .Range("B2").Value
        .Range("A1").Font.Bold = True: .Range("A1").Font.Size = 14: .Range("A1").Font.Color = cNavy
        .Range("A2:A11").Font.Bold = True: .Range("A2:A11").Interior.Color = cLabel
        With .Range("B2:C11")
            .Interior.Color = RGB(255, 255, 255): .Borders.LineStyle = xlContinuous: .Borders.Color = cGrid
        End With
        .Range("E6").Font.Bold = True: .Range("N6").Font.Bold = True: .Range("N7").Font.Size = 9
        With .Range(FB_CELL)
            .Interior.Color = cInput: .Borders.LineStyle = xlContinuous: .Borders.Weight = xlMedium: .HorizontalAlignment = xlCenter
        End With
        With .Range(.Cells(hdr, COL_GAME), .Cells(hdr, LAST_COL))
            .Interior.Color = cHead: .Font.Color = RGB(255, 255, 255): .Font.Bold = True
            .HorizontalAlignment = xlCenter: .WrapText = True
        End With
        .Cells(hdr, COL_SUBMIT).Interior.Color = cSubmitH
        If lr >= fr Then
            With .Range(.Cells(fr, COL_GAME), .Cells(lr, LAST_COL)).Borders
                .LineStyle = xlContinuous: .Color = cGrid
            End With
            .Range(.Cells(fr, COL_GAME), .Cells(lr, LAST_COL)).HorizontalAlignment = xlCenter
            .Range(.Cells(fr, COL_CORRECT), .Cells(lr, COL_CORRECT)).Interior.Color = cGreen
            .Range(.Cells(fr, COL_SUBMIT), .Cells(lr, COL_SUBMIT)).Interior.Color = cSubmit
        End If
        .Columns("A:L").ColumnWidth = 11
        .Columns("A").ColumnWidth = 19
        .Rows(hdr).RowHeight = 28
        .Columns("T:BB").Hidden = True                ' resolver state + undo backup
    End With
End Sub


'==============================================================================
' Parsing / inference helpers (Private)
'==============================================================================
' The level that a row of the Case sheet belongs to: from its "Level n" title, or the
' table before it, to its last game. Gives back what is wrong, or "".
Private Function gc_read_level(ByVal src As Worksheet, ByVal at_row As Long, ByRef level As GcLevel) As String
    Dim v As Variant, last_row As Long, first_row As Long, header As Long, r As Long, c As Long, i As Long
    Dim ans As Variant, lo As Double, hi As Double, game As Long

    gc_read_level = "Select one cell inside a level on the Case sheet first."
    last_row = src.Cells(src.Rows.Count, 2).End(xlUp).Row
    If at_row > last_row Then Exit Function
    v = src.Range("A1:H" & last_row + 1).Value2

    ' the table: the one around the row, or the first one after it
    For r = at_row To 1 Step -1
        If gc_is_game(v, r) Then header = -1                                ' in or under a table
        If gc_is_header(v, r) Then header = r: Exit For
        If gc_title(v, r) > 0 Then header = 0: Exit For                     ' in a level's own text
    Next r
    If header > 0 Then
        For i = header + 1 To at_row                                        ' under the last game?
            If gc_is_game(v, i) Then game = i
        Next i
        If game > 0 And game < at_row Then
            For i = game + 1 To last_row
                If gc_is_game(v, i) Or gc_is_header(v, i) Or gc_title(v, i) > 0 Then Exit For
            Next i
            If i > last_row Then Exit Function
            If Not gc_is_game(v, i) Then header = 0
        End If
    End If
    If header <= 0 Then
        If r < 1 And header = 0 Then Exit Function                          ' above the first level
        For header = at_row To last_row
            If gc_is_header(v, header) Then Exit For
        Next header
        If header > last_row Then Exit Function
    End If

    For r = header + 1 To last_row
        If gc_is_header(v, r) Or gc_title(v, r) > 0 Then Exit For
        If gc_is_game(v, r) Then
            level.game_count = level.game_count + 1
            ReDim Preserve level.games(1 To level.game_count)
            level.games(level.game_count) = CLng(v(r, 2))
            If level.game_count = 1 Then
                level.points = CDbl(v(r, 4))
                If IsNumeric(v(r, 3)) Then level.number = CLng(v(r, 3))
            End If
        ElseIf level.game_count = 0 And UCase$(Left$(Trim$(gc_text(v(r, 2))), 7)) = "EXAMPLE" Then
            ans = v(r, 5)
            If Trim$(gc_text(ans)) <> "" Or IsError(ans) Then
                If Not gc_is_plain_number(ans) Then
                    gc_read_level = "Guess and Check only works on numeric answers."
                    Exit Function
                End If
                level.ex_count = level.ex_count + 1
                ReDim Preserve level.ex(1 To level.ex_count)
                level.ex(level.ex_count) = CDbl(ans)
            End If
        End If
    Next r
    If level.game_count = 0 Then Exit Function

    ' the title counts before the Level column, which can have a typing error
    For first_row = header - 1 To 1 Step -1
        If gc_title(v, first_row) > 0 Then level.number = gc_title(v, first_row): Exit For
        If gc_is_game(v, first_row) Then Exit For                           ' the level before
    Next first_row
    If level.ex_count = 0 Then
        gc_read_level = "Could not read a numeric example answer for level " & level.number & "."
        Exit Function
    End If

    ' hints: "Game #g Hint: ... between X and Y", for games of this level
    For r = Application.WorksheetFunction.Max(first_row, 1) To header - 1
        For c = 2 To 8
            If InStr(1, gc_text(v(r, c)), "Hint", vbTextCompare) > 0 Then
                game = gc_parse_gamenum(gc_text(v(r, c)))
                If game > 0 And level.hint_count < 3 Then
                    If gc_parse_between(gc_text(v(r, c)), lo, hi) And lo <= hi Then     ' lo > hi: a typing error
                        For i = 1 To level.game_count
                            If level.games(i) = game Then
                                level.hint_count = level.hint_count + 1
                                level.hint_row(level.hint_count) = i
                                level.hint_lo(level.hint_count) = lo
                                level.hint_hi(level.hint_count) = hi
                            End If
                        Next i
                    End If
                End If
            End If
        Next c
    Next r
    gc_read_level = ""
End Function

Private Function gc_text(ByVal value As Variant) As String
    If Not IsError(value) Then gc_text = CStr(value)
End Function

' A row of the level table with a game: a game number and its points
Private Function gc_is_game(ByRef v As Variant, ByVal r As Long) As Boolean
    If VarType(v(r, 2)) = vbDouble And VarType(v(r, 4)) = vbDouble Then gc_is_game = (v(r, 2) >= 1 And v(r, 2) < 100000)
End Function

Private Function gc_is_header(ByRef v As Variant, ByVal r As Long) As Boolean
    Select Case LCase$(Trim$(gc_text(v(r, 2))))
        Case "game #", "question #", "game", "question": gc_is_header = True
    End Select
End Function

' 3 for a row with the title "Level 3", else 0
Private Function gc_title(ByRef v As Variant, ByVal r As Long) As Long
    Dim text As String
    text = LCase$(Trim$(gc_text(v(r, 2))))
    If Right$(text, 1) = ":" Then text = Trim$(Left$(text, Len(text) - 1))
    If text Like "level #" Or text Like "level ##" Then gc_title = CLng(Mid$(text, 7))
End Function

Private Function gc_parse_gamenum(ByVal s As String) As Long
    Static re As Object
    If re Is Nothing Then
        Set re = CreateObject("VBScript.RegExp"): re.IgnoreCase = True: re.Pattern = "(?:Game|Question)\s*#?\s*(\d{1,6})"
    End If
    If re.Test(s) Then gc_parse_gamenum = CLng(re.Execute(s)(0).SubMatches(0))
End Function

Private Function gc_parse_between(ByVal s As String, ByRef mn As Double, ByRef mx As Double) As Boolean
    Static re As Object
    If re Is Nothing Then
        Set re = CreateObject("VBScript.RegExp"): re.IgnoreCase = True
        re.Pattern = "between\s+(-?\d[\d,]*(?:\.\d+)?)\s*and\s*(-?\d[\d,]*(?:\.\d+)?)"
    End If
    If re.Test(s) Then
        Dim mch As Object: Set mch = re.Execute(s)(0)
        mn = Val(Replace(mch.SubMatches(0), ",", "")): mx = Val(Replace(mch.SubMatches(1), ",", "")): gc_parse_between = True
    End If
End Function

Private Function gc_is_plain_number(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then
        Dim s As String: s = Trim$(CStr(v))
        If InStr(s, ",") > 0 Or InStr(s, ";") > 0 Or InStr(s, " ") > 0 Then Exit Function
        If VarType(v) = vbString And Len(s) > 15 Then Exit Function        ' a code, too long for a number
        gc_is_plain_number = True
    End If
End Function

Private Function gc_mean(ByRef vals() As Double, ByVal n As Long) As Double
    Dim i As Long, t As Double
    For i = 1 To n: t = t + vals(i): Next i
    If n > 0 Then gc_mean = t / n
End Function

' Significance = the FINEST step the samples justify, never coarser than 1.
' All-integer samples -> 1 (do NOT infer a coarse step just because 20 divides by
' 10). Decimal samples -> the smallest decimal unit that divides them exactly.
Private Function gc_significance(ByRef vals() As Double, ByVal n As Long) As Double
    Dim i As Long, s As Double, best As Double: best = 1
    For i = 1 To n
        s = gc_decimal_sig(vals(i))
        If s < best Then best = s
    Next i
    gc_significance = best
End Function

Private Function gc_decimal_sig(ByVal x As Double) As Double
    Dim ax As Double: ax = Abs(x)
    If ax = 0 Then gc_decimal_sig = 1: Exit Function
    Dim k As Long, s As Double, q As Double
    For k = 0 To -6 Step -1                    ' 1, 0.1, 0.01, ... (never > 1)
        s = 10 ^ k: q = ax / s
        If Abs(q - Round(q, 0)) < 0.0000001 Then gc_decimal_sig = s: Exit Function
    Next k
    gc_decimal_sig = 0.000001
End Function

Private Function gc_sheet_exists(ByVal wb As Workbook, ByVal nm As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(nm)
    On Error GoTo 0
    gc_sheet_exists = Not ws Is Nothing
End Function

Private Function gc_unique_name(ByVal wb As Workbook, ByVal base As String) As String
    If Not gc_sheet_exists(wb, base) Then gc_unique_name = base: Exit Function
    Dim k As Long
    For k = 2 To 999
        If Not gc_sheet_exists(wb, base & "(" & k & ")") Then gc_unique_name = base & "(" & k & ")": Exit Function
    Next k
    gc_unique_name = base & "(x)"
End Function
