Attribute VB_Name = "python_cells"
'==============================================================================
' python_cells  -  the only code that writes or reads Python in Excel cells.
'
'   write_python_cell   Put plain Python text in a cell as =PY("...", type).
'   read_python_cell    Give a cell's Python text back ("" if it holds none).
'   load_kit            Write the kit files to Prep, one per cell, from A36 down.
'   read_text_file      Read a UTF-8 text file (the kit has arrows and emoji).
'
' Seen in Excel (build 20625): Formula2 takes =PY(...) with quotes, percent signs,
' emoji and line breaks, and reads back the same code. A formula of 8,192 characters
' works; 8,193 fails with the misleading error "Out of memory".
'==============================================================================
Option Explicit

Public Const PY_FORMULA_LIMIT As Long = 8192
Public Const KIT_FIRST_CELL As String = "A36"
' The heading over the part of a level cell that plays the games. A debug copy leaves that part out.
Public Const OTHER_GAMES As String = "#Other Games"

' The symbols that start the lines a level cell and a debug copy print. They are written
' as Python escape codes, which Python turns into the symbol when it prints, so these
' files stay plain text. The kit has the same five in xdebug and xrun.
Public Const ANSWER_FLAG As String = "\U0001F3C1"       ' chequered flag: an example's or a bonus's answer
Public Const ERROR_SIGN As String = "\u26D4"            ' no entry: an error

Private Const PY_OPEN As String = "=PY("""

Public Sub write_python_cell(ByVal target As Range, ByVal code As String, _
                             Optional ByVal as_object As Boolean = False)
    Dim formula As String
    code = Replace(code, vbCrLf, vbLf)
    Do While Right$(code, 1) = vbLf
        code = Left$(code, Len(code) - 1)
    Loop
    formula = PY_OPEN & Replace(code, """", """""") & """," & IIf(as_object, 1, 0) & ")"
    If Len(formula) > PY_FORMULA_LIMIT Then
        Err.Raise vbObjectError + 513, "write_python_cell", _
            "The Python for " & target.Address(False, False) & " is " & Len(formula) & _
            " characters as a formula. Excel allows " & PY_FORMULA_LIMIT & "."
    End If
    target.Cells(1, 1).Formula2 = formula
End Sub

' "I59:I78" as "$I$59:$I$78". Every xl() the template writes is absolute, so a Python
' cell that is copied to another place still reads the same cells.
Public Function absolute_ref(ByVal address As String) As String
    Dim i As Long, c As String, before As String
    For i = 1 To Len(address)
        c = Mid$(address, i, 1)
        If c Like "[A-Za-z]" Then
            If Not before Like "[A-Za-z$]" Then absolute_ref = absolute_ref & "$"
        ElseIf c Like "#" Then
            If before Like "[A-Za-z]" Then absolute_ref = absolute_ref & "$"
        End If
        absolute_ref = absolute_ref & c
        before = c
    Next i
End Function

Public Function read_python_cell(ByVal target As Range) As String
    Dim formula As String, last_quote As Long
    formula = target.Cells(1, 1).Formula2
    If Left$(formula, Len(PY_OPEN)) <> PY_OPEN Then Exit Function
    last_quote = InStrRev(formula, """")
    read_python_cell = Replace(Mid$(formula, Len(PY_OPEN) + 1, last_quote - Len(PY_OPEN) - 1), """""", """")
End Function

Public Sub load_kit(ByVal kit_folder As String, ByVal prep As Worksheet)
    Dim names() As String, file_name As String, count As Long, i As Long, j As Long, held As String
    Dim cell As Range

    file_name = Dir$(kit_folder & "\*.py")
    Do While Len(file_name) > 0
        count = count + 1
        ReDim Preserve names(1 To count)
        names(count) = file_name
        file_name = Dir$
    Loop
    If count = 0 Then Err.Raise vbObjectError + 514, "load_kit", "No .py files in " & kit_folder

    For i = 2 To count                      ' the file numbers set the run order
        held = names(i)
        For j = i - 1 To 1 Step -1
            If names(j) <= held Then Exit For
            names(j + 1) = names(j)
        Next j
        names(j + 1) = held
    Next i

    Set cell = prep.Range(KIT_FIRST_CELL)
    For i = 1 To count
        write_python_cell cell, read_text_file(kit_folder & "\" & names(i)), True
        Set cell = cell.Offset(1, 0)
    Next i
    Do While Len(read_python_cell(cell)) > 0    ' cells left over from a longer kit
        cell.ClearContents
        Set cell = cell.Offset(1, 0)
    Loop
End Sub

Public Function read_text_file(ByVal path As String) As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile path
    read_text_file = stream.ReadText
    stream.Close
End Function
