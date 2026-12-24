Attribute VB_Name = "number_sheet"
Option Explicit

'==============================================================================
' number_sheet  -  the hidden sheet _nums: number words and primes, 1 to 10,000.
'
' write_nums_sheet
'   Writes the sheet as plain values, last in the workbook and hidden. The build
'   of the template runs it once, so every workbook Setup makes carries the sheet.
'   Nothing is looked up anywhere: the words come from the rules in this module.
'     A  n          1 to 10000 (row 1 holds these headings, so n is in row n + 1)
'     B  american   one hundred one, one thousand two hundred thirty-four
'     C  british    one hundred and one, one thousand two hundred and thirty-four
'     D  ordinal    first, twenty-first, one hundred first (American)
'     E  prime      P for a prime, C for a composite, empty for 1
'
' nums_line
'   The line Setup puts at the end of the yellow cell, as a comment: take away
'   the "# " and the cell loads the sheet as the table nums.
'
' tools/check_template.py compares every cell with words made in Python.
'==============================================================================

Public Const NUMS_SHEET As String = "_nums"
Public Const NUMS_COUNT As Long = 10000

Private Const ONES As String = " one two three four five six seven eight nine ten eleven twelve thirteen " & _
    "fourteen fifteen sixteen seventeen eighteen nineteen"
Private Const TENS As String = "  twenty thirty forty fifty sixty seventy eighty ninety"
Private Const ODD_ORDINALS As String = "|one=first|two=second|three=third|five=fifth|eight=eighth|nine=ninth|twelve=twelfth|"

Public Sub write_nums_sheet()
    Dim book As Workbook, sheet As Worksheet, cells() As Variant, composite() As Boolean
    Dim n As Long, k As Long, alerts As Boolean

    Set book = ThisWorkbook
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    If has_nums_sheet(book) Then
        book.Worksheets(own_name(NUMS_SHEET)).Visible = xlSheetVisible
        book.Worksheets(own_name(NUMS_SHEET)).Delete
    End If
    Application.DisplayAlerts = alerts
    Set sheet = book.Worksheets.Add(After:=book.Sheets(book.Sheets.Count))
    sheet.Name = NUMS_SHEET

    ReDim composite(1 To NUMS_COUNT)
    For n = 2 To Int(Sqr(NUMS_COUNT))
        If Not composite(n) Then
            For k = n * n To NUMS_COUNT Step n
                composite(k) = True
            Next k
        End If
    Next n

    ReDim cells(0 To NUMS_COUNT, 1 To 5)
    cells(0, 1) = "n": cells(0, 2) = "american": cells(0, 3) = "british": cells(0, 4) = "ordinal": cells(0, 5) = "prime"
    For n = 1 To NUMS_COUNT
        cells(n, 1) = n
        cells(n, 2) = number_words(n, False)
        cells(n, 3) = number_words(n, True)
        cells(n, 4) = ordinal_words(n)
        If n > 1 Then cells(n, 5) = IIf(composite(n), "C", "P")
    Next n
    sheet.Range("A1").Resize(NUMS_COUNT + 1, 5).Value = cells
    sheet.Range("A1:E1").Font.Bold = True
    sheet.Columns("B:D").ColumnWidth = 48
    book.Worksheets(1).Activate
    sheet.Visible = xlSheetHidden
End Sub

Public Function has_nums_sheet(ByVal book As Workbook) As Boolean
    Dim found As Object
    On Error Resume Next
    Set found = book.Worksheets(own_name(NUMS_SHEET))       ' __nums when the case has a _nums of its own
    has_nums_sheet = Not found Is Nothing
    On Error GoTo 0
End Function

Public Function nums_line(ByVal book As Workbook) As String
    If Not has_nums_sheet(book) Then Exit Function
    nums_line = "# nums = xl(""" & own_name(NUMS_SHEET) & "!" & absolute_ref("A1:E" & (NUMS_COUNT + 1)) & """, headers=True).set_index(""n"")" & _
                "   # number words and primes: take away the first # to load them"
End Function

' 1234 as "one thousand two hundred thirty-four", or with british as
' "one thousand two hundred and thirty-four". Good for 1 to 999,999.
Public Function number_words(ByVal n As Long, Optional ByVal british As Boolean = False) As String
    Dim rest As Long
    rest = n Mod 1000
    If n >= 1000 Then
        number_words = under_1000(n \ 1000, british) & " thousand"
        If rest > 0 Then number_words = number_words & IIf(british And rest < 100, " and ", " ") & under_1000(rest, british)
    Else
        number_words = under_1000(rest, british)
    End If
End Function

Private Function under_1000(ByVal n As Long, ByVal british As Boolean) As String
    Dim rest As Long
    rest = n Mod 100
    If n >= 100 Then
        under_1000 = Split(ONES, " ")(n \ 100) & " hundred"
        If rest > 0 Then under_1000 = under_1000 & IIf(british, " and ", " ")
    End If
    If rest >= 20 Then
        under_1000 = under_1000 & Split(TENS, " ")(rest \ 10)
        If rest Mod 10 > 0 Then under_1000 = under_1000 & "-" & Split(ONES, " ")(rest Mod 10)
    ElseIf rest > 0 Then
        under_1000 = under_1000 & Split(ONES, " ")(rest)
    End If
End Function

' 21 as "twenty-first": the American words with their last word made an ordinal.
Public Function ordinal_words(ByVal n As Long) As String
    Dim text As String, cut As Long, last As String, found As Long
    text = number_words(n, False)
    cut = InStrRev(text, " ")
    If InStrRev(text, "-") > cut Then cut = InStrRev(text, "-")
    last = Mid$(text, cut + 1)
    found = InStr(ODD_ORDINALS, "|" & last & "=")
    If found > 0 Then
        last = Mid$(ODD_ORDINALS, found + Len(last) + 2)
        last = Left$(last, InStr(last, "|") - 1)
    ElseIf Right$(last, 1) = "y" Then
        last = Left$(last, Len(last) - 1) & "ieth"
    Else
        last = last & "th"
    End If
    ordinal_words = Left$(text, cut) & last
End Function
