Attribute VB_Name = "jump_buttons"
'==============================================================================
' jump_buttons  -  the "MEWC PiE" tab of the ribbon.
'
' Its XML is ribbon\customUI14.xml in the repo, and tools\build_template.ps1 puts it
' into the workbook file, so the tab comes with every workbook made from the template.
'
' Jump To   16 small buttons that go to a cell: S for the yellow Setup Data cell, L1
'           to L7 for the levels, B1 to B5 for the bonuses, and P, AG and H for cell
'           A1 of the Prep, AG and Hints sheets.
'
'           Setup gives each of those cells a workbook name as it writes it: jump_S,
'           jump_L1, jump_B1, jump_P and so on (name_jump in level_cells). A button
'           looks its name up, so it still finds the cell after rows are added or the
'           cell is moved, and it finds a sheet that Setup had to rename.
'
'           A button for a level or bonus the case does not have goes to the last one
'           there is: with five levels L6 and L7 go to Level 5. In a case with no
'           bonuses the B buttons do nothing. Before Setup has run, P, AG and H look
'           for a sheet of that name.
'
' Tools     Five large buttons: Debug (DebugPython), Setup (setup_workbook), Python
'           Kit Diagram, Reset Python Runtime and Python Editor. The last two press
'           Excel's own buttons of the Formulas tab.
'
'           The kit diagram is docs\python-kit-diagram.html of the repo. The build
'           stores the page in the workbook (store_kit_diagram), without the two lines
'           that fetch fonts from the web, so the button needs no internet: it writes
'           the page to the temp folder and opens that file in the browser. This is the
'           one place where the template starts another program.
'
' This module has no Option Private Module line, so that the ribbon is sure to
' find jump_to and ribbon_button. None of its subs shows on Alt+F8 but
' open_kit_diagram: the others take an argument.
'==============================================================================
Option Explicit

Private Const ROWS_ABOVE As Long = 3        ' rows shown above the cell: the headers and the example
Private Const DIAGRAM_SPACE As String = "urn:mewc-pie-template:kit-diagram"
Private Const DIAGRAM_FILE As String = "mewc-pie-kit-diagram.html"
Private Const TAB_NAME As String = "MEWC PiE"

' What every small button of the tab calls. The button says where to go through its tag.
Public Sub jump_to(control As IRibbonControl)
    jump_to_tag control.Tag
End Sub

' place is S, L1 to L7, B1 to B5, P, AG or H
Public Sub jump_to_tag(ByVal place As String)
    Dim kind As String, n As Long, target As Range, sheet_name As String

    place = UCase$(Trim$(place))
    Select Case place
        Case "P": sheet_name = "Prep"
        Case "AG": sheet_name = "AG"
        Case "H": sheet_name = "Hints"
    End Select
    If Len(sheet_name) > 0 Then
        Set target = jump_cell(place)
        If target Is Nothing Then Set target = first_cell(sheet_name)
        If target Is Nothing Then Exit Sub
        On Error Resume Next                ' a hidden sheet
        Application.Goto target, True
        Exit Sub
    End If

    kind = Left$(place, 1)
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

Private Function first_cell(ByVal sheet_name As String) As Range
    On Error Resume Next                    ' no such sheet
    Set first_cell = ThisWorkbook.Worksheets(sheet_name).Range("A1")
End Function

' What every large button of the tab calls. The button says what to do through its tag.
Public Sub ribbon_button(control As IRibbonControl)
    run_tool control.Tag
End Sub

' what is debug, setup, diagram, reset or editor
Public Sub run_tool(ByVal what As String)
    Select Case LCase$(Trim$(what))
        Case "debug": DebugPython
        Case "setup": setup_workbook
        Case "diagram": open_kit_diagram
        Case "reset": press_excel_button "PythonResetRuntime", "Reset Runtime"
        Case "editor": press_excel_button "PythonEditor", "Editor"
    End Select
End Sub

' Presses one of Excel's own buttons. Excel has three of each Python button, for the
' three ways an account can have Python in Excel, and shows the one that fits.
Private Sub press_excel_button(ByVal id As String, ByVal label As String)
    Dim ending As Variant
    For Each ending In Array("Licensed", "Preview", "AllowRequestAndPurchase", "")
        If pressed(id & ending) Then Exit Sub
    Next ending
    MsgBox "This Excel did not let the " & label & " button be pressed from here." & vbLf & _
           "Use " & label & " on the Formulas tab, in the Python group.", vbInformation, TAB_NAME
End Sub

Private Function pressed(ByVal id As String) As Boolean
    On Error GoTo no_such_button            ' an Excel that does not know the button
    If Not Application.CommandBars.GetEnabledMso(id) Then Exit Function
    Application.CommandBars.ExecuteMso id
    pressed = True
no_such_button:
End Function

' ---- the kit diagram ---------------------------------------------------------

' Opens the kit's class diagram in the browser, from the copy this workbook holds.
Public Sub open_kit_diagram()
    Dim path As String
    path = kit_diagram_file()
    If Len(path) = 0 Then
        MsgBox "This workbook holds no kit diagram. The template has one from v0.9 on." & vbLf & _
               "The page is also in the repo: docs\python-kit-diagram.html.", vbInformation, TAB_NAME
        Exit Sub
    End If
    On Error GoTo failed
    CreateObject("Shell.Application").Open path
    Exit Sub
failed:
    MsgBox "The diagram is in this file, which did not open by itself:" & vbLf & path, vbInformation, TAB_NAME
End Sub

' Writes the page to the temp folder and gives its path, or "" when there is no page.
Public Function kit_diagram_file() As String
    Dim page As String, path As String, stream As Object
    page = kit_diagram_page()
    If Len(page) = 0 Then Exit Function
    On Error GoTo failed
    path = Environ$("TEMP") & "\" & DIAGRAM_FILE
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText page
    stream.SaveToFile path, 2
    stream.Close
    kit_diagram_file = path
failed:
End Function

' The page this workbook holds, or "".
Public Function kit_diagram_page() As String
    Dim parts As Object
    On Error Resume Next
    Set parts = ThisWorkbook.CustomXMLParts.SelectByNamespace(DIAGRAM_SPACE)
    If parts.Count > 0 Then kit_diagram_page = parts(1).DocumentElement.Text
End Function

' Stores the page in the workbook, in place of the one it held. The build calls this
' through the sync module with the text of docs\python-kit-diagram.html. Returns True
' when the workbook changed. The lines that fetch fonts from the web are left out: the
' page then uses the fonts of the computer.
Public Function store_kit_diagram(ByVal page As String) As Boolean
    Dim lines() As String, k As Long, kept As String, parts As Object, n As Long

    lines = Split(Replace(page, vbCrLf, vbLf), vbLf)
    For k = LBound(lines) To UBound(lines)
        If Not (LCase$(lines(k)) Like "*<link *" And LCase$(lines(k)) Like "*fonts.googleapis.com*") Then
            kept = kept & lines(k) & vbLf
        End If
    Next k
    Do While Right$(kept, 1) = vbLf         ' XML does not keep the blank end of a text
        kept = Left$(kept, Len(kept) - 1)
    Loop
    If kept = kit_diagram_page() Then Exit Function

    Set parts = ThisWorkbook.CustomXMLParts.SelectByNamespace(DIAGRAM_SPACE)
    For n = parts.Count To 1 Step -1
        parts(n).Delete
    Next n
    kept = Replace(Replace(Replace(kept, "&", "&amp;"), "<", "&lt;"), ">", "&gt;")
    ThisWorkbook.CustomXMLParts.Add "<kitDiagram xmlns=""" & DIAGRAM_SPACE & """>" & kept & "</kitDiagram>"
    store_kit_diagram = True
End Function
