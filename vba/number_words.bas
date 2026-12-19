Attribute VB_Name = "number_words"
Option Explicit

'==============================================================================
' number_words  -  a lookup sheet of English number words.
'
' create_eng_card_sheet
'   Alt+F8 -> create_eng_card_sheet. Adds the sheet "eng_card" to the active
'   workbook, straight after Prep, so its Python runs before the Case sheet's:
'     A1   =SEQUENCE(500)
'     B1   =TEXTBEFORE(LOWER(TRANSLATE(BAHTTEXT(A1#),"th","en"))," baht")
'     C1   Python: the Series eng_card, so eng_card[21] is "twenty-one"
'   BAHTTEXT writes the number in Thai words and TRANSLATE turns them into
'   English. This is how case authors are expected to get number words, so the
'   spelling here is the most likely to match an answer key.
'
'   TRANSLATE is an online Excel function: it sends the words to Microsoft's
'   translation service and shows #BUSY! until the answer is back (about half a
'   minute for 500). Nothing else in the template goes online, and Setup never
'   runs this macro. tools/no_ai_check.py allows TRANSLATE in this module only.
'
'   The service decides the spelling. Tens and units are joined with a hyphen.
'   A few numbers come back with "and" ("one hundred and one") and most without
'   ("one hundred four"), so compare with text.replace(" and ", " ") if in doubt.
'==============================================================================

Private Const SHEET_NAME As String = "eng_card"
Private Const HOW_MANY As Long = 500

Public Sub create_eng_card_sheet()
    Dim book As Workbook, sheet As Worksheet, last As String
    Dim prev_screen As Boolean

    If ActiveWorkbook Is Nothing Then
        tell "create_eng_card_sheet: open the workbook you are solving in first."
        Exit Sub
    End If
    Set book = ActiveWorkbook
    If has_sheet(book, SHEET_NAME) Then
        book.Worksheets(SHEET_NAME).Activate
        tell "create_eng_card_sheet: this workbook already has the sheet " & SHEET_NAME & "."
        Exit Sub
    End If

    On Error GoTo CleanFail
    prev_screen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    If has_sheet(book, "Prep") Then
        Set sheet = book.Worksheets.Add(After:=book.Worksheets("Prep"))
    Else
        Set sheet = book.Worksheets.Add(Before:=book.Sheets(1))
    End If
    sheet.Name = SHEET_NAME

    last = CStr(HOW_MANY)
    sheet.Range("A1").Formula2 = "=SEQUENCE(" & last & ")"
    sheet.Range("B1").Formula2 = _
        "=TEXTBEFORE(LOWER(TRANSLATE(BAHTTEXT(A1#),""th"",""en"")),"" baht"")"
    write_python_cell sheet.Range("C1"), _
        "eng_card = xl(""A1:B" & last & """).set_index(0)[1]" & vbLf & _
        "eng_card.index.name, eng_card.name = None, ""eng_card""" & vbLf & _
        "eng_card", True
    sheet.Columns("B").ColumnWidth = 34
    sheet.Columns("C").ColumnWidth = 14
    sheet.Range("A1").Select

    Application.ScreenUpdating = prev_screen
    Exit Sub

CleanFail:
    Application.ScreenUpdating = prev_screen
    tell "create_eng_card_sheet failed: " & Err.Description
End Sub

Private Function has_sheet(ByVal book As Workbook, ByVal title As String) As Boolean
    Dim found As Object
    On Error Resume Next
    Set found = book.Sheets(title)
    has_sheet = Not found Is Nothing
    On Error GoTo 0
End Function

' A script that runs Excel hidden gets the message in the Immediate window, because nobody
' can close a message box there.
Private Sub tell(ByVal text As String)
    If Application.Visible Then MsgBox text, vbExclamation Else Debug.Print text
End Sub
