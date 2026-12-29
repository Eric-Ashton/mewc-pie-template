Attribute VB_Name = "jump_buttons"
'==============================================================================
' jump_buttons  -  the "MEWC PiE" tab of the ribbon.
'
' The tab has 13 small buttons that go to a Python cell: S for the yellow Setup
' Data cell, L1 to L7 for the levels and B1 to B5 for the bonuses. Its XML is
' ribbon\customUI14.xml in the repo, and tools\build_template.ps1 puts it into the
' workbook file, so the tab comes with every workbook made from the template.
'
' Setup gives each of those cells a workbook name as it writes it: jump_S,
' jump_L1, jump_B1 and so on (name_jump in level_cells). A button looks its name
' up, so it still finds the cell after rows are added or the cell is moved.
'
' A button for a level or bonus the case does not have goes to the last one there
' is: with five levels L6 and L7 go to Level 5. In a case with no bonuses the B
' buttons do nothing.
'
' This module has no Option Private Module line, so that the ribbon is sure to
' find jump_to. Neither sub shows on Alt+F8, because both take an argument.
'==============================================================================
Option Explicit

Private Const ROWS_ABOVE As Long = 3        ' rows shown above the cell: the headers and the example

' What every button of the tab calls. The button says where to go through its tag.
Public Sub jump_to(control As IRibbonControl)
    jump_to_tag control.Tag
End Sub

' place is S, L1 to L7 or B1 to B5
Public Sub jump_to_tag(ByVal place As String)
    Dim kind As String, n As Long, target As Range

    kind = UCase$(Left$(place, 1))
    n = Val(Mid$(place, 2))                 ' 0 for S
    Do
        Set target = jump_cell(kind & IIf(n > 0, CStr(n), ""))
        n = n - 1                           ' no such cell: try the one before
    Loop While target Is Nothing And n >= 1
    If target Is Nothing Then Exit Sub

    On Error Resume Next                    ' a hidden sheet, or a window that cannot scroll
    Application.Goto target, True
    With ActiveWindow
        .ScrollColumn = 1
        .ScrollRow = IIf(target.Row > ROWS_ABOVE, target.Row - ROWS_ABOVE, 1)
        If Intersect(target, .VisibleRange) Is Nothing Then Application.Goto target, True
    End With
End Sub

Private Function jump_cell(ByVal label As String) As Range
    On Error Resume Next                    ' no such name, or its cell is gone
    Set jump_cell = ThisWorkbook.Names("jump_" & label).RefersToRange
End Function
