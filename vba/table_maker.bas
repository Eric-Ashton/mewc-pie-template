Attribute VB_Name = "table_maker"
Option Explicit

'==============================================================================
' table_maker  -  table/data-table authoring helpers.
'
' create_data_table
'   Turns the selection into an Excel table (ListObject). Select any single cell
'   inside the block (or the whole block); it is expanded like Ctrl+Shift+8
'   (CurrentRegion), converted to a table styled "Blue, Table Style Light 9"
'   with the header row and filter buttons on and everything else off (no banded
'   rows/columns, no total row, no first/last-column emphasis), named "d" (or the
'   next free d_1, d_2, ...), and all its cells centre-aligned.
'
' create_MEWC_level_table
'   Scaffolds a "what-if data table" style sheet for a level's game data.
'   Workflow:
'     1. On the case sheet, select the input array for a level (header row plus
'        the data rows underneath, leftmost column = game number).
'     2. Alt+F8 -> create_MEWC_level_table (or bind to a button).
'     3. Sheet _T1 (or next free _Tn) is added to the workbook and populated:
'          A1..    header row from the input (values + formatting)
'          A2      first game number (as value)
'          B2      =XLOOKUP(A2, <game# column on case>, <input on case>)
'                  so it spills the matching row's data horizontally
'          The Answer column and the check beside it are left out. With them, the
'          sheet depends on the level's Python cell, and then every game of the
'          what-if table turns into #CALC! when that cell runs again.
'          B4      empty, yellow fill - drop your target formula here
'          A5..    every game number from the leftmost column (blanks skipped)
'     4. Fill B4 with your target formula (referring back to B2#), select
'        A4:B<last> (or wider), Data > What-If Analysis > Data Table, use A2
'        as the Column input cell.
'        Use an Excel formula in B4, not Python. Excel runs Python right in only one
'        what-if table per workbook: in a second one every game gets the same answer.
'==============================================================================

' -----------------------------------------------------------------------------
' create_data_table - selection -> a styled, named Excel table.
' -----------------------------------------------------------------------------
Public Sub create_data_table()
    Dim rng As Range
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim prev_screen As Boolean
    Dim prev_events As Boolean

    On Error GoTo CleanFail

    ' --- Validate the selection ---------------------------------------------
    If TypeName(Selection) <> "Range" Then
        tell "create_data_table: please select a cell inside the data " & _
               "(or the whole block) first."
        Exit Sub
    End If

    ' Expand like Ctrl+Shift+8: the contiguous block around the selection.
    Set rng = Selection.CurrentRegion
    Set ws = rng.Worksheet

    ' Suppress events/redraw while building the table so any Worksheet event
    ' handlers don't fire mid-operation (matches create_MEWC_level_table).
    prev_screen = Application.ScreenUpdating
    prev_events = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' --- Create the table (top row treated as the header) -------------------
    Set lo = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)

    ' Style: "Blue, Table Style Light 9".
    lo.TableStyle = "TableStyleLight9"

    ' Options: header row + filter buttons ON, everything else OFF (banded rows
    ' are on by default, so turning them off is the point of this).
    lo.ShowHeaders = True
    lo.ShowAutoFilterDropDown = True
    lo.ShowTotals = False
    lo.ShowTableStyleRowStripes = False
    lo.ShowTableStyleColumnStripes = False
    lo.ShowTableStyleFirstColumn = False
    lo.ShowTableStyleLastColumn = False

    ' Name it "d", or the next free d_1, d_2, ...
    lo.Name = next_table_name(ws.Parent)

    ' Centre-align every cell in the table.
    lo.Range.HorizontalAlignment = xlCenter

CleanExit:
    Application.EnableEvents = prev_events
    Application.ScreenUpdating = prev_screen
    Exit Sub

CleanFail:
    tell "create_data_table stopped because of this error:" & vbCrLf & vbCrLf & _
           Err.Number & " - " & Err.Description
    Resume CleanExit
End Sub

' Returns "d" if that table name is free anywhere in wb, otherwise the first
' free "d_1", "d_2", ... Table names are unique workbook-wide, so every sheet's
' ListObjects are checked.
Private Function next_table_name(ByVal wb As Workbook) As String
    If table_name_free(wb, "d") Then
        next_table_name = "d"
        Exit Function
    End If
    Dim i As Long
    i = 1
    Do While Not table_name_free(wb, "d_" & i)
        i = i + 1
    Loop
    next_table_name = "d_" & i
End Function

Private Function table_name_free(ByVal wb As Workbook, ByVal nm As String) As Boolean
    Dim sh As Worksheet, lo As ListObject
    For Each sh In wb.Worksheets
        For Each lo In sh.ListObjects
            If StrComp(lo.Name, nm, vbTextCompare) = 0 Then
                table_name_free = False
                Exit Function
            End If
        Next lo
    Next sh
    table_name_free = True
End Function

' -----------------------------------------------------------------------------
' create_MEWC_level_table - what-if data-table scaffold for a level.
' -----------------------------------------------------------------------------
Public Sub create_MEWC_level_table()
    Dim case_sheet As Worksheet
    Dim table_sheet As Worksheet
    Dim input_range As Range
    Dim input_data_range As Range          ' input_range minus the header row
    Dim first_game As Variant
    Dim have_first As Boolean
    Dim src_val As Variant
    Dim dest_row As Long
    Dim r As Long
    Dim answer_col As Long
    Dim check_col As Long
    Dim kept As Long
    Dim in_run As Boolean
    Dim runs As Long
    Dim next_num As Long
    Dim sheet_prefix As String
    Dim return_addr As String
    Dim prev_screen As Boolean
    Dim prev_calc As XlCalculation
    Dim prev_events As Boolean

    On Error GoTo CleanFail

    ' --- Validate the selection ---------------------------------------------
    If TypeName(Selection) <> "Range" Then
        tell "create_MEWC_level_table: please select the level's data range " & _
               "(header row plus one or more rows underneath) first."
        Exit Sub
    End If
    Set input_range = Selection
    If input_range.Cells.CountLarge < 2 Then
        tell "create_MEWC_level_table: only one cell is selected. Please " & _
               "select the array of data for the level (header row plus " & _
               "the rows underneath)."
        Exit Sub
    End If
    If input_range.Areas.count > 1 Then
        tell "create_MEWC_level_table: please select a single rectangular " & _
               "range, not multiple separate areas."
        Exit Sub
    End If
    If input_range.Columns.count < 2 Then
        tell "create_MEWC_level_table: the selection needs at least two " & _
               "columns - a game-number column plus one or more data columns."
        Exit Sub
    End If

    ' Note where we started - the case_sheet is the sheet the selection is on.
    Set case_sheet = input_range.Worksheet

    ' --- Snapshot Application state so a mid-run failure can't strand it ----
    prev_screen = Application.ScreenUpdating
    prev_calc = Application.Calculation
    prev_events = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False

    ' --- Create the _Tn sheet in the same workbook as the case sheet --------
    next_num = 1
    Do While SheetExists(case_sheet.Parent, "_T" & next_num)
        next_num = next_num + 1
    Loop
    Set table_sheet = case_sheet.Parent.Sheets.Add( _
        After:=case_sheet.Parent.Sheets(case_sheet.Parent.Sheets.count))
    table_sheet.Name = "_T" & next_num

    ' --- Copy header row (values + formatting) into A1 of table_sheet -------
    ' Values only, because formulas would refer back to case_sheet cells. Not
    ' with Copy: that empties the clipboard, even with a Destination.
    ' return_addr collects the ranges of the same columns for the XLOOKUP. The sheet
    ' name is in single quotes, so names with spaces or special characters work.
    sheet_prefix = "'" & Replace(case_sheet.Name, "'", "''") & "'!"
    Set input_data_range = input_range.Offset(1, 0).Resize( _
        input_range.Rows.count - 1, input_range.Columns.count)
    answer_col = answer_column(input_range)
    If answer_col > 0 Then
        check_col = answer_col + 1      ' it has no header
        If Len(Trim$(input_range.Cells(1, check_col).Text)) > 0 Then check_col = 0
    End If
    For r = 1 To input_range.Columns.count
        If r > 1 And (r = answer_col Or r = check_col) Then
            in_run = False
        Else
            kept = kept + 1
            copy_look input_range.Cells(1, r), table_sheet.Cells(1, kept)
            table_sheet.Cells(1, kept).Value = input_range.Cells(1, r).Value
            If r > 1 Then
                If in_run Then          ' make the last range one column wider
                    return_addr = Left$(return_addr, InStrRev(return_addr, ":") - 1)
                Else
                    return_addr = return_addr & IIf(runs > 0, ",", "") & sheet_prefix & _
                                  input_data_range.Cells(1, r).Address
                    runs = runs + 1
                End If
                return_addr = return_addr & ":" & _
                              input_data_range.Cells(input_data_range.Rows.count, r).Address
                in_run = True
            End If
        End If
    Next r
    If runs > 1 Then return_addr = "HSTACK(" & return_addr & ")"

    ' --- Write game numbers from leftmost column of input_range -------------
    ' Skip the top cell (header) and any truly blank cells. Keep non-numeric
    ' entries like "Example4a" verbatim - they're valid game identifiers for
    ' the XLOOKUP.
    dest_row = 5
    have_first = False
    For r = 1 To input_data_range.Rows.count
        src_val = input_data_range.Cells(r, 1).Value
        If Not IsEmpty(src_val) Then
            ' Also treat cells that hold "" (via a formula or entered
            ' apostrophe) as blank for this purpose.
            If VarType(src_val) <> vbString Or Len(Trim$(CStr(src_val))) > 0 Then
                table_sheet.Cells(dest_row, 1).Value = src_val
                If Not have_first Then
                    first_game = src_val
                    have_first = True
                End If
                dest_row = dest_row + 1
            End If
        End If
    Next r

    ' --- A2: first game number as a value; user will vary this cell ---------
    If have_first Then
        table_sheet.Range("A2").Value = first_game
    End If

    ' --- B4: yellow fill; user drops target formula here --------------------
    table_sheet.Range("B4").Interior.Color = RGB(255, 255, 0)

    ' --- B2: XLOOKUP that spills the matching row's data --------------------
    ' Without the game-number column, since A2 already holds it. That way the
    ' spilled row starting at B2 lines up with the header row starting at B1.
    If runs > 0 Then
        table_sheet.Range("B2").Formula2 = "=XLOOKUP(A2," & sheet_prefix & _
            input_data_range.Columns(1).Address & "," & return_addr & ")"
    End If

    ' --- Sheet-wide formatting ----------------------------------------------
    ' Left-align every cell. Applying to Cells (the whole sheet) is a single
    ' property assignment, so it doesn't materialise 17 billion cells.
    table_sheet.Cells.HorizontalAlignment = xlLeft

    ' Set every column that carries data to a uniform 8.00-unit width. The
    ' header row and the spilled B2 data end at the same column.
    table_sheet.Range( _
        table_sheet.Columns(1), _
        table_sheet.Columns(kept)).ColumnWidth = 8

    ' --- Land the user on the yellow cell -----------------------------------
    table_sheet.Activate
    table_sheet.Range("B4").Select

CleanExit:
    Application.ScreenUpdating = prev_screen
    Application.Calculation = prev_calc
    Application.EnableEvents = prev_events
    Exit Sub

CleanFail:
    tell "create_MEWC_level_table stopped because of this error:" & vbCrLf & vbCrLf & _
           Err.Number & " - " & Err.Description
    Resume CleanExit
End Sub

' The level's Answer column: the first header with "answer" in it. A later one, such as
' "Answer Range", is an input. 0 if there is none.
Private Function answer_column(ByVal input_range As Range) As Long
    Dim c As Long
    For c = 2 To input_range.Columns.count
        If InStr(1, input_range.Cells(1, c).Text, "answer", vbTextCompare) > 0 Then
            answer_column = c
            Exit Function
        End If
    Next c
End Function

' The look of a header cell: fill, font, borders and wrapping
Private Sub copy_look(ByVal from_cell As Range, ByVal to_cell As Range)
    Dim side As Variant
    to_cell.NumberFormat = from_cell.NumberFormat
    to_cell.WrapText = from_cell.WrapText
    If from_cell.Interior.ColorIndex <> xlNone Then to_cell.Interior.Color = from_cell.Interior.Color
    With to_cell.Font
        .Name = from_cell.Font.Name
        .Size = from_cell.Font.Size
        .Bold = from_cell.Font.Bold
        .Italic = from_cell.Font.Italic
        .Color = from_cell.Font.Color
    End With
    For Each side In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight)
        If from_cell.Borders(side).LineStyle <> xlNone Then
            to_cell.Borders(side).LineStyle = from_cell.Borders(side).LineStyle
            to_cell.Borders(side).Weight = from_cell.Borders(side).Weight
            to_cell.Borders(side).Color = from_cell.Borders(side).Color
        End If
    Next side
End Sub

' A script that runs Excel hidden gets the message in the Immediate window, because nobody
' can close a message box there.
Private Sub tell(ByVal text As String)
    If Application.Visible Then MsgBox text, vbExclamation Else Debug.Print text
End Sub
