Attribute VB_Name = "level_cells"
'==============================================================================
' level_cells  -  writes the Python on the sheets with the questions, from the row
' labels that classify_rows put in column A of each sheet's "case copy".
'
'   record_levels       Where each level's header, examples, games and inputs are.
'   write_missing_checks  The usual check formulas for a case that has answers but no checks.
'   write_setup_cell    The yellow cell above Level 1.
'   write_level_cells   One skeleton per level, in column E on its first game row, and
'                       the positions 0, 1, 2 above the headers of a level read as rows.
'   write_bonus_block   The bonuses again below the last level, each with its own cell.
'   cut_score_ranges    Stops the Current Score counting the bonuses twice.
'   argument_name       A Python name from a column header.
'
' The levels are on the Case sheet, or each on a sheet of its own (split_case). Every
' level knows its sheet, so the rest reads the same for both layouts.
'==============================================================================
Option Explicit
Option Private Module

Private Type LevelRows
    sheet As Worksheet      ' where the level is
    labels As Worksheet     ' the copy of that sheet with the row labels
    last_col As Long        ' the last column in use on that sheet
    header_row As Long
    first_example As Long
    last_example As Long
    first_game As Long
    last_game As Long
    cols() As Long          ' input columns that hold something, left to right
    col_count As Long
    whole_block As Boolean  ' the inputs are read as one range starting in column G
    left_out As String      ' what stands beside the inputs and is not read, for the _blocks sheet
    fill_col As Long        ' the first column of the inputs' fills as words, 0 when there are none
    fills_from As String    ' the colour key that named them
End Type

Private levels() As LevelRows

Private Const FIRST_INPUT_COL As Long = 7       ' G
Private Const WIDEST_GAP As Long = 2            ' a wider gap means notes or hidden answers
Private Const MOST_NAMED_INPUTS As Long = 3     ' more inputs than this arrive as one row
Private Const ROW_NAME As String = "ldata"      ' the name of that row in the level cell: "level data"
Private Const FILL_ROW As String = "lfill"     ' the fills of that row as words: "level fills"
Private Const LONGEST_NAME As Long = 15
Private Const LONGEST_INPUT As Long = 20        ' an argument may be longer than a table's name, to keep its last word
Private Const SETUP_HEADING As String = "#Setup"
Private Const SOLVE_HEADING As String = "#Solve"
Private Const NOT_ROUNDED As String = " (unrounded)"   ' the example shows what the function returns
Private Const ANSWER_COLUMN As String = "E"
Private Const EXPECTED_NAME As String = "expected"     ' the case's own answer to an example
Private Const INDEX_FILL As Long = 5296274      ' light green, RGB(146, 208, 80): the row indexes

' Header words that cannot be a Python name as they stand, or read badly as one.
Private Const SWAPS As String = "|from=source|to=target|time=clock|row=row_n|column=col_n|range=area|type=kind|" & _
    "map=grid|set=group|list=items|id=ident|input=given|sum=total|min=least|max=most|1=first|2=second|3=third|"
Private Const ORDINALS As String = "|1st=first|2nd=second|3rd=third|4th=fourth|5th=fifth|"
Private Const NOT_NAMES As String = "|and|as|assert|async|await|break|class|continue|def|del|elif|else|except|false|" & _
    "finally|for|from|global|if|import|in|is|lambda|none|nonlocal|not|or|pass|raise|return|true|try|while|with|yield|" & _
    "abs|all|any|ascii|bin|bool|bytes|callable|chr|compile|complex|dict|dir|divmod|enumerate|eval|exec|filter|float|" & _
    "format|hash|help|hex|id|input|int|iter|len|list|map|max|min|next|object|oct|open|ord|pow|print|range|repr|" & _
    "reversed|round|set|slice|sorted|str|sum|super|tuple|type|vars|zip|np|pd|plt|sns|sm|excel|" & _
    "xad|xcosts|xmap|xrng|xl|xalt|xarrows|xbudget|xhex|xknight|xseen|xwords|xapprox|xarrow|xblank|xchars|xcol|xdir|" & _
    "xdie|xdist|xflat|xgrid|xhit|xmoves|xnums|xpath|xroman|xround|xrun|xtour|x4|x8|xbegan|xdepth|xdebug|xprints|xstop|xcounts|"
Private Const SMALL_WORDS As String = "|the|a|an|of|in|on|at|by|for|from|to|per|with|and|or|is|are|"

' === Where everything is ======================================================

Public Sub record_levels()
    Dim labels As Variant, r As Long, n As Long, label As String, q As Long, last_row As Long, copy As Worksheet
    On Error GoTo ErrorHandler
    If number_of_levels = 0 Then Err.Raise vbObjectError + 530, , "classify_rows found no levels."
    ReDim levels(1 To number_of_levels)

    For q = 1 To label_sheets.Count
        Set copy = label_sheets(q)
        last_row = GetLastUsedRow(copy)
        labels = copy.Range("A1:A" & last_row + 1).Value
        For r = 1 To last_row
            label = CStr(labels(r, 1))
            n = 0
            If Left$(label, 6) = "Level " And label <> "Level Code" Then n = Val(Mid$(label, 7))
            If n >= 1 And n <= number_of_levels Then
                If levels(n).sheet Is Nothing Then
                    Set levels(n).sheet = level_sheets(q)
                    Set levels(n).labels = copy
                    levels(n).last_col = GetLastUsedCol(copy)
                End If
                With levels(n)
                    If Right$(label, 7) = " Header" Then
                        If .header_row = 0 Then .header_row = r
                    ElseIf Right$(label, 16) = "Example Question" Then
                        If .first_example = 0 Then .first_example = r
                        .last_example = r
                    ElseIf Right$(label, 14) = "Level Question" Then
                        If .first_game = 0 Then .first_game = r
                        .last_game = r
                    End If
                End With
            End If
        Next r
    Next q

    For n = 1 To number_of_levels
        If levels(n).first_game > 0 Then Call find_input_columns(levels(n))
    Next n
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "record_levels")
End Sub

' Input columns run from G across the level's game rows. A gap wider than two columns
' ends them, unless the next column in use has a header of its own. What stands beside
' the table is not an input: anything from a cell merged over several rows on (a picture
' or a box), and a remark that one or two games have in a column without a header.
Private Sub find_input_columns(ByRef lvl As LevelRows)
    Dim games As Variant, c As Long, r As Long, used As Long, last_col As Long, own_header As Boolean
    ReDim lvl.cols(1 To lvl.last_col + 1)
    last_col = lvl.last_col
    If last_col > FIRST_INPUT_COL Then
        c = first_drawn_col(lvl)
        If c > 0 Then
            last_col = c - 1
            lvl.left_out = "columns from " & column_letter(c) & " on are not read: a cell there is merged over several rows"
        End If
    End If
    If last_col >= FIRST_INPUT_COL Then
        games = lvl.labels.Range(lvl.labels.Cells(lvl.first_game, 1), lvl.labels.Cells(lvl.last_game, lvl.last_col + 1)).Value
        For c = FIRST_INPUT_COL To last_col
            used = 0
            For r = 1 To UBound(games, 1)
                If IsError(games(r, c)) Then
                    used = used + 1
                ElseIf Len(Trim$(CStr(games(r, c)))) > 0 Then
                    used = used + 1
                End If
            Next r
            own_header = Len(Trim$(lvl.labels.Cells(lvl.header_row, c).Text)) > 0
            If used > 0 And Not own_header Then
                If is_remark(lvl, games, c, used) Then
                    used = 0
                    lvl.left_out = "column " & column_letter(c) & " is not read: it has no header and holds a remark"
                End If
            End If
            If used > 0 Then
                If lvl.col_count > 0 Then
                    If c - lvl.cols(lvl.col_count) > WIDEST_GAP + 1 And Not own_header Then Exit For
                End If
                lvl.col_count = lvl.col_count + 1
                lvl.cols(lvl.col_count) = c
            End If
        Next c
    End If
    If lvl.col_count = 0 Then       ' no inputs: the game number is all there is to go on
        lvl.col_count = 1
        lvl.cols(1) = 2
    End If
    lvl.whole_block = (lvl.cols(1) = FIRST_INPUT_COL)
End Sub

' The first column right of G with a cell merged over several rows among the level's
' example and game rows, 0 when there is none.
Private Function first_drawn_col(ByRef lvl As LevelRows) As Long
    Dim area As Range, merged As Variant, top As Long, c As Long, r As Long
    top = IIf(lvl.first_example > 0, lvl.first_example, lvl.first_game)
    Set area = lvl.sheet.Range(lvl.sheet.Cells(top, FIRST_INPUT_COL + 1), lvl.sheet.Cells(lvl.last_game, lvl.last_col))
    merged = area.MergeCells                    ' Null when some cells are merged and some are not
    If Not IsNull(merged) Then If Not merged Then Exit Function
    For c = FIRST_INPUT_COL + 1 To lvl.last_col
        For r = top To lvl.last_game
            With lvl.sheet.Cells(r, c)                  ' the copy with the labels has no merged cells
                If .MergeCells Then
                    If .MergeArea.Rows.Count > 1 Then first_drawn_col = c: Exit Function
                End If
            End With
        Next r
    Next c
End Function

' A sentence in a column without a header, in one or two of the games and in no example.
Private Function is_remark(ByRef lvl As LevelRows, ByRef games As Variant, ByVal c As Long, ByVal used As Long) As Boolean
    Dim r As Long
    If used > 2 Or used * 4 >= UBound(games, 1) Then Exit Function
    If lvl.sheet.Cells(lvl.header_row, c).MergeCells Then Exit Function
    For r = 1 To UBound(games, 1)
        If IsError(games(r, c)) Then Exit Function
        If Len(Trim$(CStr(games(r, c)))) > 0 Then
            If VarType(games(r, c)) <> vbString Or InStr(Trim$(CStr(games(r, c))), " ") = 0 Then Exit Function
        End If
    Next r
    If lvl.first_example > 0 Then
        For r = lvl.first_example To lvl.last_example
            If Len(Trim$(lvl.labels.Cells(r, c).Text)) > 0 Then Exit Function
        Next r
    End If
    is_remark = True
End Function

' The game number is passed to the function as well when a table away from the questions
' has a column with the same header as the level table's first column, "Game #": the
' game is then a key into that table. "" when it is not passed.
Private Function game_name(ByRef lvl As LevelRows) As String
    Dim header As String
    If split_case Or lvl.cols(1) < FIRST_INPUT_COL Then Exit Function
    header = Trim$(lvl.labels.Cells(lvl.header_row, 2).Text)
    If Not is_header_elsewhere(header) Then Exit Function
    game_name = argument_name(header)
    If Len(game_name) = 0 Then game_name = "game"
End Function

Private Function last_game_row() As Long
    Dim n As Long
    For n = 1 To number_of_levels
        If levels(n).last_game > last_game_row Then last_game_row = levels(n).last_game
    Next n
End Function

' The sheet with Level 1, and its copy with the row labels. The yellow cell goes there.
Private Function first_sheet() As Worksheet
    Set first_sheet = levels(1).sheet
End Function

Private Function first_labels() As Worksheet
    Set first_labels = levels(1).labels
End Function

Private Function first_header_row() As Long
    first_header_row = levels(1).header_row
End Function

' === The yellow setup cell ====================================================

' It goes in the blank row under the "Questions" heading, just above Level 1. The
' heading is the last short text between the bonuses and Level 1 that starts with "Quest"
' and has no number. Without one it is the first text under the bonuses, and without
' bonuses the text above the blank row over Level 1's title. block_code writes what goes
' in the cell. With the levels on sheets of their own it is on Level 1's sheet, which is
' the first of them to run.
Public Sub write_setup_cell()
    Dim heading As Long, r As Long
    On Error GoTo ErrorHandler
    Call clear_jump_names
    Call name_sheet_jumps
    heading = questions_heading()
    For r = heading + 1 To first_header_row() - 1
        If is_free_row(r) Then Exit For
    Next r
    If r >= first_header_row() Then                 ' anything above the Level 1 cell will do
        For r = first_header_row() - 1 To 1 Step -1
            If is_free_row(r) Then Exit For
        Next r
    End If
    If r = 0 Then Err.Raise vbObjectError + 531, , "No blank row above Level 1 for the yellow cell."
    If r <> heading + 1 Then Call LogError(0, "The yellow cell is in B" & r & ": there is no blank row under a Questions heading.", "write_setup_cell")
    Call write_setup_code(first_sheet().Cells(r, 2))
    Call name_jump("S", first_sheet().Cells(r, 2))
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "write_setup_cell")
End Sub

' === Names for the buttons of the MEWC PiE tab =================================

' Each cell a button of the tab goes to gets a workbook name: jump_S, jump_L3, jump_B2.
' The buttons look the name up (jump_buttons), so a cell is still found after rows are
' added above it and after the workbook is saved and opened again.
Private Sub name_jump(ByVal place As String, ByVal cell As Range)
    On Error Resume Next                    ' a button that goes nowhere is no reason to stop
    ThisWorkbook.Names.Add Name:="jump_" & place, RefersTo:="='" & Replace(cell.Worksheet.Name, "'", "''") & "'!" & cell.Address
End Sub

' The names behind the buttons P, AG and H: cell A1 of the template's own three sheets,
' under whatever name each has in this workbook (own_name).
Private Sub name_sheet_jumps()
    Dim k As Long, places As Variant, sheets As Variant
    places = Array("P", "AG", "H")
    sheets = Array("Prep", "AG", "Hints")
    For k = 0 To 2
        If SheetExists(attempt_workbook, own_name(CStr(sheets(k)))) Then
            Call name_jump(CStr(places(k)), attempt_workbook.Worksheets(own_name(CStr(sheets(k)))).Range("A1"))
        End If
    Next k
End Sub

Private Sub clear_jump_names()
    Dim k As Long
    On Error Resume Next
    For k = ThisWorkbook.Names.Count To 1 Step -1
        If LCase$(Left$(ThisWorkbook.Names(k).Name, 5)) = "jump_" Then ThisWorkbook.Names(k).Delete
    Next k
End Sub

Private Function questions_heading() As Long
    Dim r As Long, bonus_end As Long, labels As Worksheet
    Set labels = first_labels()
    For r = first_header_row() - 1 To 1 Step -1
        If labels.Cells(r, 1).Value = "Bonus Question" Then bonus_end = r: Exit For
    Next r
    For r = first_header_row() - 1 To bonus_end + 1 Step -1
        If FoldText(Trim$(labels.Cells(r, 2).Text)) Like "quest*" And Len(Trim$(labels.Cells(r, 2).Text)) <= 12 And _
            Not Trim$(labels.Cells(r, 2).Text) Like "*#*" Then questions_heading = r: Exit Function
    Next r
    If bonus_end > 0 Then
        For r = bonus_end + 1 To first_header_row() - 1
            If Len(Trim$(labels.Cells(r, 2).Text)) > 0 Then questions_heading = r: Exit For
        Next r
        Exit Function
    End If
    For r = first_header_row() - 1 To 3 Step -1     ' "Level 1", "Mission 1"
        If Trim$(labels.Cells(r, 2).Text) Like "* 1" And Len(Trim$(labels.Cells(r, 2).Text)) <= 20 And is_free_row(r - 1) Then questions_heading = r - 2: Exit Function
    Next r
    For r = first_header_row() - 1 To 2 Step -1
        If is_free_row(r) Then questions_heading = r - 1: Exit Function
    Next r
End Function

Private Function is_free_row(ByVal r As Long) As Boolean
    is_free_row = Len(Trim$(first_labels().Cells(r, 2).Text)) = 0 And Not first_sheet().Cells(r, 2).MergeCells
End Function

' === What find_blocks and block_code ask about the levels ======================

' The level's table: its header down to its last game, from column B to its last input.
Public Function level_box(ByVal n As Long) As Box
    With levels(n)
        level_box.r0 = .header_row: level_box.c0 = 2: level_box.r1 = .last_game
        If .col_count > 0 Then level_box.c1 = .cols(.col_count)
    End With
End Function

' Whose instructions a row of a sheet with questions belongs to: n for Level n, -1 above
' the Questions heading, 0 below the last level. With the levels on sheets of their own,
' the Case sheet is all introduction and a level's sheet is the level's down to its last game.
Public Function level_at(ByVal sheet_name As String, ByVal r As Long) As Long
    Dim n As Long
    If split_case Then
        If sheet_name = case_worksheet.Name Then level_at = -1: Exit Function
    ElseIf r <= questions_heading() Then
        level_at = -1: Exit Function
    End If
    For n = 1 To number_of_levels
        If level_sheet_name(n) = sheet_name And r <= levels(n).last_game Then level_at = n: Exit Function
    Next n
End Function

Public Function level_cell(ByVal n As Long) As String
    If levels(n).first_game > 0 Then level_cell = "E" & levels(n).first_game
End Function

Public Function level_sheet_name(ByVal n As Long) As String
    If Not levels(n).sheet Is Nothing Then level_sheet_name = levels(n).sheet.Name
End Function

' Every argument name in use, as "|driver|team|". A level cell sets these as variables,
' so a table must not have one of them as its name.
Public Function input_names() As String
    Dim n As Long, i As Long, names() As String, width As Long
    input_names = "|" & ROW_NAME & "|" & FILL_ROW & "|"
    For n = 1 To number_of_levels
        If levels(n).first_game > 0 Then
            If Len(game_name(levels(n))) > 0 Then input_names = input_names & game_name(levels(n)) & "|"
            width = IIf(levels(n).whole_block, levels(n).cols(levels(n).col_count) - levels(n).cols(1) + 1, levels(n).col_count)
            If name_inputs(levels(n), width, names) Then
                For i = 1 To width: input_names = input_names & names(i) & "|": Next i
            End If
        End If
    Next n
End Function

' What the _blocks sheet says about a level.
Public Function level_note(ByVal n As Long) As String
    With levels(n)
        If .first_game = 0 Then level_note = "no game rows found": Exit Function
        level_note = .last_game - .first_game + 1 & " games in rows " & .first_game & " to " & .last_game & _
            IIf(.first_example > 0, "; example row " & .first_example, "; no example row") & _
            "; inputs " & input_range(levels(n), .first_game, .last_game) & "; function l" & n & ", inputs kept in games" & n
        If Len(game_name(levels(n))) > 0 Then level_note = level_note & "; the game number is passed as " & game_name(levels(n)) & _
            ", because a table on another sheet has that column"
        If .fill_col > 0 Then level_note = level_note & "; the fills of the inputs are written from " & column_letter(.fill_col) & _
            " on, named by " & .fills_from & ", and passed as " & FILL_ROW
        If Len(.left_out) > 0 Then level_note = level_note & "; " & .left_out
    End With
End Function

' === Level cells ==============================================================

Public Sub write_level_cells()
    Dim n As Long, answers As Range
    On Error GoTo ErrorHandler
    For n = 1 To number_of_levels
        If levels(n).first_game = 0 Then
            Call LogError(0, "Level " & n & " has no game rows, so it has no Python cell.", "write_level_cells")
        Else
            ' The answers spill down the column, and anything in the way blocks them
            Set answers = levels(n).sheet.Range("E" & levels(n).first_game & ":E" & levels(n).last_game)
            If Application.WorksheetFunction.CountA(answers) > 0 Then
                Call LogError(0, "Cleared what was in " & IIf(split_case, levels(n).sheet.Name & "!", "") & answers.Address(False, False) & _
                              " to make room for Level " & n & ".", "write_level_cells")
                answers.ClearContents
            End If
            Call write_input_fills(levels(n))
            write_python_cell answers.Cells(1, 1), level_code(n)
            Call name_jump("L" & n, answers.Cells(1, 1))
            If takes_row(levels(n)) Then Call write_row_indexes(levels(n))
        End If
    Next n
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, "Level " & n & ": " & Err.Description, "write_level_cells")
    If n >= 1 And n <= number_of_levels Then Resume Next
End Sub

Private Function level_code(ByVal n As Long) As String
    Dim lvl As LevelRows, names() As String, i As Long, k As Long, width As Long, named As Boolean
    Dim fn As String, code As String, args As String, letters As String, each_game As String
    Dim shown() As Long, count As Long, r As Long, label As String, known As Boolean
    Dim game As String, games As String, source As String, target As String

    lvl = levels(n)
    fn = "l" & n
    width = IIf(lvl.whole_block, lvl.cols(lvl.col_count) - lvl.cols(1) + 1, lvl.col_count)
    named = is_named(lvl, width, names)
    If named Then
        For i = 1 To width
            args = args & IIf(i > 1, ", ", "") & names(i)
            letters = letters & IIf(i > 1, ",", "") & Mid$("xyz", i, 1)
        Next i
    Else
        args = ROW_NAME
        letters = "x"
        width = 0           ' one argument, but read as rows
    End If
    games = inputs_read(lvl, width, lvl.first_game, lvl.last_game)
    source = "games" & n
    target = letters

    ' The game number goes in front and the fills of the inputs behind. Both are read
    ' beside the inputs, game by game.
    game = game_name(lvl)
    If Len(game) > 0 Then
        For i = 1 To width
            If names(i) = game Then game = game & "_n"
        Next i
        args = game & ", " & args
        games = "list(zip(" & column_read(2, lvl.first_game, lvl.last_game) & ", " & zip_parts(lvl, width, lvl.first_game, lvl.last_game) & "))"
        letters = "g," & letters
        target = letters
    End If
    If lvl.fill_col > 0 Then
        args = args & ", " & FILL_ROW
        source = "zip(games" & n & ", games" & n & "_fill)"
        target = IIf(Len(game) > 0, "(" & letters & ")", letters) & ", f"
        letters = letters & ", f"
    End If
    each_game = "xround(" & fn & "(" & letters & ")) for " & target & " in "

    ' Any tables of the level's own, the function, one section for each example and then
    ' the games. A debug copy leaves out everything under OTHER_GAMES, so that heading
    ' must stay as it is. An example prints what the function returns next to the answer
    ' the case gives for it, which stands in the Answer column of the example's row.
    code = "#Level " & n & vbLf & SETUP_HEADING & vbLf & inline_code(n) & vbLf & _
           SOLVE_HEADING & vbLf & "@xrun" & vbLf & "def " & fn & "(" & args & "):" & vbLf & "    return " & vbLf & vbLf

    count = example_rows(lvl, shown)
    For k = 1 To count
        r = shown(k)
        If lvl.first_example = 0 Then
            label = "Game" & game_number(lvl, r)             ' no example row: the first game stands in
        Else
            label = "Example" & n & IIf(count > 1, example_letter(k), "")
        End If
        code = code & "#" & label & NOT_ROUNDED & vbLf
        If Len(game) > 0 Then code = code & game & " = xl(""" & absolute_ref("B" & r) & """)" & vbLf
        If named Then
            For i = 1 To width
                code = code & names(i) & " = xl(""" & absolute_ref(column_letter(lvl.cols(i)) & r) & """)" & vbLf
            Next i
        Else
            code = code & ROW_NAME & " = xl(""" & absolute_ref(input_range(lvl, r, r)) & """).values[0]" & vbLf
        End If
        If lvl.fill_col > 0 Then code = code & FILL_ROW & " = xl(""" & absolute_ref(fill_range(lvl, r, r)) & """).values[0]" & vbLf
        known = False
        If lvl.first_example > 0 Then known = Len(lvl.sheet.Range(ANSWER_COLUMN & r).Formula) > 0
        If known Then code = code & EXPECTED_NAME & " = xl(""" & absolute_ref(ANSWER_COLUMN & r) & """)" & vbLf
        code = code & "print(f""" & ANSWER_FLAG & " " & label & " Answer: {" & fn & "(" & args & ")}" & _
               IIf(known, " (expected {" & EXPECTED_NAME & "})", "") & """)" & vbLf & vbLf
    Next k

    level_code = code & OTHER_GAMES & vbLf & "games" & n & " = " & games & vbLf
    If lvl.fill_col > 0 Then
        level_code = level_code & "games" & n & "_fill = xl(""" & absolute_ref(fill_range(lvl, lvl.first_game, lvl.last_game)) & """).values" & vbLf
    End If
    level_code = level_code & "ans" & n & " = [" & each_game & source & "]" & vbLf & "ans" & n
End Function

' One name for each input, or one row. A level whose inputs have fills that mean
' something takes rows, so that the fills can be a row beside it.
Private Function is_named(ByRef lvl As LevelRows, ByVal width As Long, ByRef names() As String) As Boolean
    If lvl.fill_col = 0 Then is_named = name_inputs(lvl, width, names)
End Function

' The inputs of each game as items for zip(): one read for each named column, or the rows.
Private Function zip_parts(ByRef lvl As LevelRows, ByVal width As Long, ByVal first_row As Long, ByVal last_row As Long) As String
    Dim i As Long
    If width = 0 Then
        zip_parts = "xl(""" & absolute_ref(input_range(lvl, first_row, last_row)) & """).values"
    Else
        For i = 1 To width
            zip_parts = zip_parts & IIf(i > 1, ", ", "") & column_read(lvl.cols(i), first_row, last_row)
        Next i
    End If
End Function

Private Function column_read(ByVal col As Long, ByVal first_row As Long, ByVal last_row As Long) As String
    column_read = "xl(""" & absolute_ref(column_range(col, first_row, last_row)) & """)[0]"
End Function

' === The fills of the inputs ==================================================

' xl() reads values and never fills. Where the fills of a level's inputs say more than
' the values and a colour key names them, the words go two columns right of everything in
' the level's rows, in the shape of the inputs: lfill[2] is then the fill of ldata[2].
Private Sub write_input_fills(ByRef lvl As LevelRows)
    Dim words() As Variant, cells As Variant, from As String, top As Long, r As Long, c As Long, far As Long, c0 As Long, c1 As Long
    On Error GoTo ErrorHandler
    If lvl.cols(1) < FIRST_INPUT_COL Then Exit Sub
    top = IIf(lvl.first_example > 0, lvl.first_example, lvl.first_game)
    c0 = lvl.cols(1): c1 = lvl.cols(lvl.col_count)
    If Not input_fills(lvl.sheet.Name, top, c0, lvl.last_game, c1, words, from) Then Exit Sub
    If UBound(words, 1) <> lvl.last_game - top + 1 Or UBound(words, 2) <> c1 - c0 + 1 Then Exit Sub
    cells = lvl.labels.Range(lvl.labels.Cells(lvl.header_row, 1), lvl.labels.Cells(lvl.last_game, lvl.last_col + 1)).Value
    far = c1
    For r = 1 To UBound(cells, 1)
        For c = UBound(cells, 2) To far + 1 Step -1
            If IsError(cells(r, c)) Then
                far = c
            ElseIf Len(CStr(cells(r, c))) > 0 Then
                far = c
            End If
            If far = c Then Exit For
        Next c
    Next r
    With lvl.sheet
        .Cells(top, far + 2).Resize(UBound(words, 1), UBound(words, 2)).Value = words
        .Cells(lvl.header_row, far + 2).Value = "Fills of " & column_letter(c0) & ":" & column_letter(c1) & ", named by " & from
        .Cells(lvl.header_row, far + 2).Font.Bold = True
    End With
    lvl.fill_col = far + 2
    lvl.fills_from = from
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "write_input_fills")
End Sub

Private Function fill_range(ByRef lvl As LevelRows, ByVal first_row As Long, ByVal last_row As Long) As String
    fill_range = column_letter(lvl.fill_col) & first_row & ":" & column_letter(lvl.fill_col + lvl.cols(lvl.col_count) - lvl.cols(1)) & last_row
End Function

' The rows shown as examples: the level's example rows, or its first game row when it has none.
Private Function example_rows(ByRef lvl As LevelRows, ByRef rows() As Long) As Long
    Dim r As Long, n As Long
    ReDim rows(1 To lvl.last_example - lvl.first_example + 1)
    If lvl.first_example = 0 Then
        rows(1) = lvl.first_game
        example_rows = 1
        Exit Function
    End If
    For r = lvl.first_example To lvl.last_example
        If Right$(CStr(lvl.labels.Cells(r, 1).Value), 16) = "Example Question" Then n = n + 1: rows(n) = r
    Next r
    example_rows = n
End Function

' === Row indexes ==============================================================

' True when the level's function takes one row, and not a name for each input.
Private Function takes_row(ByRef lvl As LevelRows) As Boolean
    Dim names() As String, width As Long
    width = IIf(lvl.whole_block, lvl.cols(lvl.col_count) - lvl.cols(1) + 1, lvl.col_count)
    takes_row = Not is_named(lvl, width, names)
End Function

' Such a level is solved with ldata[0], ldata[2] and so on, so the positions go in the row
' above the headers: 0 over the first column that is read, counting every column up to
' the last one, blank columns too. Light green with black text marks them as the
' template's. No row is added and nothing is written over: a cell that holds something,
' is merged or lies in a spill is skipped, and so is a row that belongs to a table.
Private Sub write_row_indexes(ByRef lvl As LevelRows)
    Dim r As Long, c As Long, label As String, side As Variant
    r = lvl.header_row - 1
    If r < 1 Then Exit Sub
    label = CStr(lvl.labels.Cells(r, 1).Value)
    If label Like "* Question" Or label Like "* Header" Or label = "Level Code" Or label = "Level Total" Then Exit Sub
    For c = lvl.cols(1) To lvl.cols(lvl.col_count)
        With lvl.sheet.Cells(r, c)
            If is_free_cell(lvl.sheet.Cells(r, c)) Then
                .NumberFormat = "0"
                .Value = c - lvl.cols(1)
                .Interior.Color = INDEX_FILL
                .Font.Color = vbBlack
                .Font.Bold = True
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
                For Each side In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight)
                    .Borders(side).LineStyle = xlContinuous
                    .Borders(side).Weight = xlThin
                    .Borders(side).Color = vbBlack
                Next side
            End If
        End With
    Next c
End Sub

Private Function is_free_cell(ByVal cell As Range) As Boolean
    Dim spilled As Boolean
    If cell.MergeCells Then Exit Function
    If Len(cell.Formula) > 0 Then Exit Function
    On Error Resume Next            ' an Excel without dynamic arrays has no HasSpill
    spilled = cell.HasSpill
    On Error GoTo 0
    is_free_cell = Not spilled
End Function

' a, b, c for the examples of one level; past z they are numbered.
Private Function example_letter(ByVal k As Long) As String
    If k <= 26 Then example_letter = Chr$(96 + k) Else example_letter = "_" & k
End Function

' The game's own number from column B, or 1 when that is not a short number.
Private Function game_number(ByRef lvl As LevelRows, ByVal r As Long) As String
    game_number = Trim$(lvl.labels.Cells(r, 2).Text)
    If Len(game_number) = 0 Or Len(game_number) > 4 Or game_number Like "*[!0-9]*" Then game_number = "1"
End Function

' One name per input column. False when the level takes a single row argument
' instead: more than three inputs, or a column with no usable header.
Private Function name_inputs(ByRef lvl As LevelRows, ByVal width As Long, ByRef names() As String) As Boolean
    Dim i As Long, j As Long, copies As Long
    If width > MOST_NAMED_INPUTS Or width <> lvl.col_count Then Exit Function
    ReDim names(1 To width)
    For i = 1 To width
        names(i) = argument_name(lvl.labels.Cells(lvl.header_row, lvl.cols(i)).Text, True)
        If Len(names(i)) = 0 Then Exit Function
    Next i
    For i = 1 To width                      ' City, City becomes city, city2
        copies = 1
        For j = i + 1 To width
            If names(j) = names(i) Then copies = copies + 1: names(j) = names(j) & copies
        Next j
    Next i
    name_inputs = True
End Function

' The xl() read that gives one item per game. width 0 means whole rows.
Private Function inputs_read(ByRef lvl As LevelRows, ByVal width As Long, _
                             ByVal first_row As Long, ByVal last_row As Long) As String
    Dim i As Long
    If width = 1 Then
        inputs_read = "xl(""" & absolute_ref(column_range(lvl.cols(1), first_row, last_row)) & """)[0]"
    ElseIf width = 0 Or lvl.whole_block Then
        inputs_read = "xl(""" & absolute_ref(input_range(lvl, first_row, last_row)) & """).values"
    Else
        For i = 1 To width
            inputs_read = inputs_read & IIf(i > 1, ", ", "") & "xl(""" & absolute_ref(column_range(lvl.cols(i), first_row, last_row)) & """)[0]"
        Next i
        inputs_read = "list(zip(" & inputs_read & "))"
    End If
End Function

Private Function input_range(ByRef lvl As LevelRows, ByVal first_row As Long, ByVal last_row As Long) As String
    input_range = column_letter(lvl.cols(1)) & first_row & ":" & column_letter(lvl.cols(lvl.col_count)) & last_row
End Function

Private Function column_range(ByVal col As Long, ByVal first_row As Long, ByVal last_row As Long) As String
    column_range = column_letter(col) & first_row & ":" & column_letter(col) & last_row
End Function

Private Function column_letter(ByVal col As Long) As String
    column_letter = Split(case_worksheet.Cells(1, col).Address(True, False), "$")(0)
End Function

' === Names ====================================================================

' Whole words from the header, as many as fit in 15 characters: "Track Phase" gives
' track_phase and "Input Resources and Quantities" input_resources. One word alone is
' swapped when Python needs it for something else, so "Time" gives clock.
' "" when the header has nothing to make a name from.
' For an argument (whole) the last word counts most, because it says what the thing is:
' all the words when they fit in 20 characters, otherwise the leading words that leave
' room for the last. "Player Number List" gives player_number_list, and "Training Dummy
' Move List" training_dummy_list.
Public Function argument_name(ByVal header As String, Optional ByVal whole As Boolean = False) As String
    Dim words() As String, count As Long, i As Long, name As String, used As Long
    count = header_words(header, words)
    If whole Then name = long_name(words, count)
    If Len(name) > 0 Then used = 2: count = 0
    For i = 1 To count
        If Not in_list(words(i), SMALL_WORDS) Then
            words(i) = swap_word(words(i), ORDINALS)
            If used = 0 Then
                name = Left$(words(i), LONGEST_NAME)
            ElseIf Len(name) + 1 + Len(words(i)) > LONGEST_NAME Then
                Exit For
            ElseIf words(i) Like "#" Or words(i) Like "##" Then
                name = name & words(i)                  ' City 1 gives city1
            Else
                name = name & "_" & words(i)
            End If
            used = used + 1
        End If
    Next i
    If used = 0 And count > 0 Then name = words(count)  ' "From" and "To" on their own
    If used <= 1 Then name = swap_word(name, SWAPS)
    If name Like "#*" Then Exit Function                ' 365 or 4x4
    If in_list(name, NOT_NAMES) Or name Like "l#" Or name Like "games#" Or name Like "ans#" Then name = name & "_in"
    argument_name = name
End Function

Private Function long_name(ByRef words() As String, ByVal count As Long) As String
    Dim kept() As String, n As Long, i As Long, k As Long, name As String
    ReDim kept(1 To count + 1)
    For i = 1 To count
        If Not in_list(words(i), SMALL_WORDS) Then n = n + 1: kept(n) = swap_word(words(i), ORDINALS)
    Next i
    For k = n - 1 To 1 Step -1
        name = ""
        For i = 1 To k
            name = with_word(name, kept(i))
        Next i
        name = with_word(name, kept(n))
        If Len(name) <= LONGEST_INPUT Then long_name = name: Exit Function
    Next k
End Function

Private Function with_word(ByVal name As String, ByVal word As String) As String
    If Len(name) = 0 Then
        with_word = word
    ElseIf word Like "#" Or word Like "##" Then
        with_word = name & word                     ' City 1 gives city1
    Else
        with_word = name & "_" & word
    End If
End Function

' Lower-case words of letters and digits. Text in brackets is dropped, accents are
' folded, and a hyphen joins its two halves (make-up gives makeup).
Private Function header_words(ByVal header As String, ByRef words() As String) As Long
    Dim s As String, ch As String, word As String, k As Long, depth As Long, n As Long
    s = Replace(Replace(FoldText(header), "'s", ""), ChrW$(8217) & "s", "") & " "
    ReDim words(1 To Len(s))
    For k = 1 To Len(s)
        ch = Mid$(s, k, 1)
        If ch = "(" Then
            depth = depth + 1
        ElseIf ch = ")" Then
            If depth > 0 Then depth = depth - 1
        End If
        If depth = 0 And ch Like "[a-z0-9]" Then
            word = word & ch
        ElseIf ch <> "-" And Len(word) > 0 Then
            n = n + 1: words(n) = word: word = ""
        End If
    Next k
    header_words = n
End Function

Private Function in_list(ByVal word As String, ByVal words As String) As Boolean
    in_list = InStr(words, "|" & word & "|") > 0
End Function

Private Function swap_word(ByVal word As String, ByVal swap_list As String) As String
    Dim at As Long
    swap_word = word
    at = InStr(swap_list, "|" & word & "=")
    If at > 0 Then
        at = at + Len(word) + 2
        swap_word = Mid$(swap_list, at, InStr(at, swap_list, "|") - at)
    End If
End Function

' === Bonuses ==================================================================

' Python cells run top to bottom, so a bonus coded above Level 1 could not use
' anything the levels define. The bonus table is copied below the last level, each
' answer up there becomes a link to the copy, and the copy shows the checks.
' With the levels on sheets of their own nothing is copied: the bonuses get their cells
' where they stand, and order_worksheets puts their sheet after the last level's.
Public Sub write_bonus_block()
    Dim r As Long, first_row As Long, last_row As Long, header As Long, title As Long
    Dim last_col As Long, below As Long, shift As Long, shp As Shape, ws As Worksheet, n As Long
    On Error GoTo ErrorHandler
    If split_case Then
        Call write_bonus_cells
        Exit Sub
    End If
    Set ws = case_worksheet
    For r = 1 To first_header_row() - 1
        If is_bonus_row(case_copy, r) Then
            If first_row = 0 Then first_row = r
            last_row = r
        End If
    Next r
    If first_row = 0 Then
        Call LogError(0, "No Bonus or Trivia rows above Level 1.", "write_bonus_block")
        Exit Sub
    End If

    For r = first_row - 1 To 1 Step -1      ' the table's header, then the title above it
        If case_copy.Cells(r, 1).Value = "Bonus Header" Then header = r: Exit For
    Next r
    If header = 0 Then header = first_row
    For r = header - 1 To 1 Step -1
        If has_bonus_word(case_copy.Cells(r, 2).Text) And Len(case_copy.Cells(r, 2).Text) <= 30 Then title = r: Exit For
    Next r

    below = Application.WorksheetFunction.Max(last_row_case, last_game_row())
    For Each shp In ws.Shapes
        If shp.Type <> msoComment Then
            If shp.BottomRightCell.Row > below Then below = shp.BottomRightCell.Row
        End If
    Next shp
    last_col = last_col_case
    With ws.Cells(first_row, 7).MergeArea
        If .Column + .Columns.Count - 1 > last_col Then last_col = .Column + .Columns.Count - 1
    End With

    If title > 0 Then Call copy_rows(title, title, below + 2, last_col)
    shift = below + 4 - header
    Call copy_rows(header, last_row, below + 4, last_col)

    For r = first_row To last_row
        If is_bonus_row(case_copy, r) Then
            ws.Cells(r + shift, 5).ClearContents
            write_python_cell ws.Cells(r + shift, 5), bonus_code(ws.Cells(r, 2).Text)
            ws.Cells(r, 5).Formula = "=E" & (r + shift)
            n = n + 1
            Call name_jump("B" & n, ws.Cells(r + shift, 5))
        End If
    Next r
    If Application.WorksheetFunction.CountA(ws.Range("F" & first_row & ":F" & last_row)) > 0 Then
        ws.Range("F" & first_row + shift & ":F" & last_row + shift).ClearContents
        ws.Range("F" & first_row + shift).Formula2 = "=F" & first_row & ":F" & last_row
    End If
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "write_bonus_block")
End Sub

' One cell for each bonus on the bonus sheet, in its answer cell.
Private Sub write_bonus_cells()
    Dim r As Long, n As Long
    If bonus_worksheet Is Nothing Then
        Call LogError(0, "No sheet with Bonus or Trivia rows.", "write_bonus_block")
        Exit Sub
    End If
    For r = 1 To GetLastUsedRow(bonus_labels)
        If is_bonus_row(bonus_labels, r) Then
            bonus_worksheet.Cells(r, 5).ClearContents
            write_python_cell bonus_worksheet.Cells(r, 5), bonus_code(bonus_labels.Cells(r, 2).Text)
            n = n + 1
            Call name_jump("B" & n, bonus_worksheet.Cells(r, 5))
        End If
    Next r
    If n = 0 Then Call LogError(0, "No Bonus or Trivia rows on " & bonus_worksheet.Name & ".", "write_bonus_block")
End Sub

' A bonus cell starts with its name as a comment and prints that name. Excel keeps what
' a cell printed last until a run prints something that shows, so without this line an
' old message would stay in the editor after the code has changed.
Private Function bonus_code(ByVal label As String) As String
    label = Trim$(Replace(Replace(label, vbCr, " "), vbLf, " "))
    bonus_code = "#" & label & vbLf & "print(""" & Replace(Replace(label, "\", "\\"), """", "\""") & """)"
End Function

Private Sub copy_rows(ByVal first_row As Long, ByVal last_row As Long, ByVal to_row As Long, ByVal last_col As Long)
    Dim r As Long
    With case_worksheet
        .Range(.Cells(first_row, 2), .Cells(last_row, last_col)).Copy Destination:=.Cells(to_row, 2)
        For r = first_row To last_row
            .Rows(to_row + r - first_row).RowHeight = .Rows(r).RowHeight
        Next r
    End With
End Sub

' "Bonus A", "Bonus 1" or "Trivia 3", with points in D, or a bonus with a name of its own.
Private Function is_bonus_row(ByVal labels As Worksheet, ByVal r As Long) As Boolean
    Dim label As String
    If labels.Cells(r, 1).Value <> "Bonus Question" Then Exit Function
    label = Trim$(labels.Cells(r, 2).Text)
    If has_bonus_word(label) Then
        is_bonus_row = Len(label) <= 20 And label Like "* *"
    Else
        is_bonus_row = IsNamedBonusRow(labels, r)
    End If
End Function

Private Function has_bonus_word(ByVal text As String) As Boolean
    text = FoldText(text)
    has_bonus_word = InStr(text, "bon") > 0 Or InStr(text, "trivia") > 0
End Function

' === Checks ===================================================================

' A case can come with an Answers sheet and no check beside its questions, so that nothing
' scores. Its games and bonuses then get the usual check in column F. The example's own
' check is the pattern when it has one, so that answers are compared the way the author
' meant; otherwise it is the check most cases use. A row gets one only when the Answers
' sheet has the same game in the same row, with an answer.
Public Sub write_missing_checks()
    Dim key As Worksheet, ws As Worksheet, n As Long, r As Long, pattern As String, usual As String, done As Long
    On Error GoTo ErrorHandler
    If split_case Then Exit Sub
    For Each ws In attempt_workbook.Worksheets
        If LCase$(ws.Name) Like "answer*" And key Is Nothing Then Set key = ws
    Next ws
    If key Is Nothing Then Exit Sub
    Set ws = case_worksheet
    usual = "=IF(ISBLANK(RC[-1]),0,IF(RC[-1]='" & Replace(key.Name, "'", "''") & "'!RC[-1],1,-1))"
    For n = 1 To number_of_levels
        With levels(n)
            pattern = ""
            If .first_game > 0 Then
                If Application.WorksheetFunction.CountA(ws.Range("F" & .first_game & ":F" & .last_game)) = 0 Then pattern = usual
            End If
            If Len(pattern) > 0 And .first_example > 0 Then
                If ws.Cells(.first_example, 6).HasFormula Then
                    If InStr(1, ws.Cells(.first_example, 6).Formula, key.Name & "!", vbTextCompare) > 0 Then pattern = ws.Cells(.first_example, 6).FormulaR1C1
                End If
            End If
            If Len(pattern) > 0 Then
                For r = .first_game To .last_game
                    If has_same_game(ws, key, r) Then ws.Cells(r, 6).FormulaR1C1 = pattern: done = done + 1
                Next r
            End If
        End With
    Next n
    If done = 0 Then Exit Sub               ' the levels have their checks, so the bonuses are as the author left them
    For r = 1 To first_header_row() - 1
        If is_bonus_row(case_copy, r) And Len(ws.Cells(r, 6).Formula) = 0 Then
            If has_same_game(ws, key, r) Then ws.Cells(r, 6).FormulaR1C1 = usual: done = done + 1
        End If
    Next r
    Call LogError(0, "The case has no checks in column F, so " & done & " were written against " & key.Name & ".", "write_missing_checks")
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "write_missing_checks")
End Sub

Private Function has_same_game(ByVal ws As Worksheet, ByVal key As Worksheet, ByVal r As Long) As Boolean
    If IsError(key.Cells(r, 2).Value) Or IsError(ws.Cells(r, 2).Value) Then Exit Function
    If Len(CStr(ws.Cells(r, 2).Value)) = 0 Or Len(key.Cells(r, 5).Formula) = 0 Then Exit Function
    has_same_game = (CStr(key.Cells(r, 2).Value) = CStr(ws.Cells(r, 2).Value))
End Function

' === Current Score ============================================================

' The score adds the points in D where the check in F is 1. A range that names whole
' columns, or runs past the last game, would count the bonus copy a second time.
' With the levels on sheets of their own there is no copy, and nothing to cut.
Public Sub cut_score_ranges()
    Dim cell As Range, formulas As Range, finder As Object, found As Object, k As Long
    Dim old_text As String, new_text As String, last_row As Long
    On Error GoTo ErrorHandler
    If split_case Then Exit Sub
    last_row = last_game_row()
    Set finder = CreateObject("VBScript.RegExp")
    finder.Global = True
    finder.IgnoreCase = True
    finder.Pattern = "(\$?[DF])(\$?)(\d*):(\$?[DF])(\$?)(\d*)(?![A-Z0-9(])"

    On Error Resume Next
    Set formulas = case_worksheet.Range(case_worksheet.Cells(1, FIRST_INPUT_COL), _
                   case_worksheet.Cells(last_row, last_col_case + 1)).SpecialCells(xlCellTypeFormulas)
    On Error GoTo ErrorHandler
    If formulas Is Nothing Then Exit Sub
    For Each cell In formulas
        old_text = cell.Formula2
        If InStr(1, old_text, "PY(", vbTextCompare) = 0 And InStr(1, old_text, "F", vbTextCompare) > 0 Then
            new_text = old_text
            Set found = finder.Execute(old_text)
            For k = found.Count - 1 To 0 Step -1
                With found(k)
                    If Len(.SubMatches(5)) = 0 Or Val(.SubMatches(5)) > last_row Then
                        new_text = Left$(new_text, .FirstIndex) & .SubMatches(0) & "$" & IIf(Len(.SubMatches(2)) > 0, .SubMatches(2), "1") & _
                                   ":" & .SubMatches(3) & "$" & last_row & Mid$(new_text, .FirstIndex + .Length + 1)
                    End If
                End With
            Next k
            If new_text <> old_text Then cell.Formula2 = new_text
        End If
    Next cell
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "cut_score_ranges")
End Sub
