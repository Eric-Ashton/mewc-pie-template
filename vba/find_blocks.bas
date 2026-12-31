Attribute VB_Name = "find_blocks"
'==============================================================================
' find_blocks  -  finds the tables and maps on the sheets of a case.
'
'   find_all_blocks     Reads every sheet and fills the blocks() array.
'
' Each sheet is read in two calls: Range.Value for the values and Range.Value(11),
' the same range as XML, for fills, bold, merged cells and column widths. Nothing is
' read cell by cell. The rules are described in REQUIREMENTS.md, "Detection rules".
'==============================================================================
Option Explicit
Option Private Module

Public Type Box
    r0 As Long
    c0 As Long
    r1 As Long
    c1 As Long
End Type

Private Type BoxList
    n As Long
    b() As Box
End Type

' One sheet, in the sheet's own row and column numbers
Public Type Grid
    title As String
    on_case As Boolean      ' a sheet with questions: the Case sheet, or a level's or the bonuses' own sheet
    used As Box
    txt() As String         ' the value as text, "" when there is none
    kind() As Byte          ' 0 nothing, 1 text, 2 number
    fill() As Long          ' 0 no fill or white, otherwise RRGGBB + 1
    bold() As Byte
    down() As Long          ' rows and columns of a merged area, at its first cell
    across() As Long
    held() As Byte          ' holds a value, or is merged into a cell that does
    occ() As Byte           ' held or filled
    gone() As Byte          ' already part of a map
    fills_sheet As String   ' the copy with the fills written out, made by colour_maps
    wide() As Double        ' column widths and row heights in points
    high() As Double
End Type

Public Type Block
    sheet As Long           ' index in grids()
    area As Box
    kind As String          ' a type of Case Data Types, or "" when dropped
    level As Long           ' 0 whole case, -1 intro, n in-line in Level n
    heading As String       ' title rows cut from the top of the block
    headed As Boolean       ' the first row is a header
    marked As Boolean       ' ... and looks different from the next row
    sideways As Boolean     ' a list or table that runs along a row
    field_names As Boolean  ' ... and its first column holds the names of the fields
    skip As Long            ' rows between the first header row and the data: units, more headers, blanks
    head_names As String    ' names made from several header rows, with tabs between them
    head_row As Long        ' the row and the column with the names of a table that stands apart from them
    head_col As Long
    heads_of As Long        ' the block whose column names this one holds
    maybe As Boolean        ' on the Case sheet, without a marked header
    loose_rows As Boolean   ' blank rows between the rows of the table
    labels As Long          ' row labels this many columns left of the rest, 0 if none
    colour_key As Boolean   ' a lookup whose keys are fills
    part_of As Long         ' the collection this block belongs to
    lead As Long            ' on the first member: its collection
    members() As Long
    count As Long
    one_each As Boolean     ' a collection with one table on each sheet
    note As String
    name As String          ' filled in by block_code
    name_from As String
    copied As Long          ' FILLS_COPY when colour_maps made a copy of its sheet
    no_values As Boolean    ' a map without a value in any cell: only its fills are loaded
    fill_name As String     ' the variable that holds its fills
    colours As String       ' where the words for the fills came from
    loaded_in As String
    unsure As String
End Type

Private Type Strip
    c0 As Long
    c1 As Long
    wide As Double
    turns As Boolean
End Type

Public grids() As Grid
Public grid_count As Long
Public blocks() As Block
Public block_count As Long

Private Const XML_SPREADSHEET As Long = 11      ' xlRangeValueXMLSpreadsheet
Private Const CASE_TITLE_ROWS As Long = 11      ' no table of the case starts in these rows of the Case sheet
Private Const LEVEL_TITLE_ROWS As Long = 3      ' ... or in these of a sheet that holds one level
Private Const MOST_CELLS As Long = 1000000

' === The whole case ===========================================================

' sheets: the case sheet first, then the data sheets, as Worksheet objects.
Public Sub find_all_blocks(ByVal sheets As Collection)
    Dim ws As Worksheet, n As Long
    block_count = 0: ReDim blocks(1 To 64)
    grid_count = 0: ReDim grids(1 To sheets.count)
    For Each ws In sheets
        n = grid_count + 1
        On Error GoTo Unreadable
        Call read_sheet(ws, grids(n))
        grids(n).on_case = is_question_sheet(ws.name)
        grid_count = n
        If grids(n).on_case Then Call scan_case_sheet(n) Else Call scan_data_sheet(n)
NextSheet:
    Next ws
    On Error GoTo Ungrouped
    Call group_blocks
    Exit Sub
Ungrouped:
    Call LogError(Err.Number, "Grouping: " & Err.Description, "find_all_blocks")
    Exit Sub
Unreadable:
    Call LogError(Err.Number, "Sheet " & ws.name & ": " & Err.Description, "find_all_blocks")
    Resume NextSheet
End Sub

Private Function new_block(ByVal sheet As Long, ByRef area As Box, ByVal kind As String) As Long
    Dim blank As Block              ' area must not be an element of blocks(): an array in use cannot grow
    block_count = block_count + 1
    If block_count > UBound(blocks) Then ReDim Preserve blocks(1 To block_count * 2)
    blocks(block_count) = blank
    blocks(block_count).sheet = sheet
    blocks(block_count).area = area
    blocks(block_count).kind = kind
    new_block = block_count
End Function

Private Sub add_member(ByVal whole As Long, ByVal part As Long)
    With blocks(whole)
        .count = .count + 1
        ReDim Preserve .members(1 To .count)
        .members(.count) = part
        If .count = 1 Then blocks(part).lead = whole
    End With
    blocks(part).part_of = whole
End Sub

' === Reading a sheet ==========================================================

Private Sub read_sheet(ByVal ws As Worksheet, ByRef s As Grid)
    Dim area As Range, values As Variant, r As Long, c As Long
    Set area = ws.UsedRange
    If CDbl(area.Rows.count) * area.Columns.count > MOST_CELLS Then
        Set area = ws.Range(ws.Cells(1, 1), ws.Cells(GetLastUsedRow(ws) + 1, GetLastUsedCol(ws) + 1))
    End If
    s.title = ws.name
    s.used = make_box(area.Row, area.Column, area.Row + area.Rows.count - 1, area.Column + area.Columns.count - 1)
    With s.used
        ReDim s.txt(0 To .r1 + 2, 0 To .c1 + 2)
        ReDim s.kind(0 To .r1 + 2, 0 To .c1 + 2)
        ReDim s.fill(0 To .r1 + 2, 0 To .c1 + 2)
        ReDim s.bold(0 To .r1 + 2, 0 To .c1 + 2)
        ReDim s.down(0 To .r1 + 2, 0 To .c1 + 2)
        ReDim s.across(0 To .r1 + 2, 0 To .c1 + 2)
        ReDim s.held(0 To .r1 + 2, 0 To .c1 + 2)
        ReDim s.occ(0 To .r1 + 2, 0 To .c1 + 2)
        ReDim s.gone(0 To .r1 + 2, 0 To .c1 + 2)
        ReDim s.wide(0 To .c1 + 2)
        ReDim s.high(0 To .r1 + 2)
        If area.Cells.count = 1 Then
            ReDim values(1 To 1, 1 To 1)
            values(1, 1) = area.value
        Else
            values = area.value
        End If
        For c = .c0 To .c1
            For r = .r0 To .r1
                Call put_value(s, r, c, values(r - .r0 + 1, c - .c0 + 1))
            Next r
        Next c
        Call read_styles(area.value(XML_SPREADSHEET), s)
        For c = .c0 To .c1
            For r = .r0 To .r1
                If s.held(r, c) Or s.fill(r, c) <> 0 Then s.occ(r, c) = 1
            Next r
        Next c
    End With
End Sub

Private Sub put_value(ByRef s As Grid, ByVal r As Long, ByVal c As Long, ByRef value As Variant)
    Dim text As String
    Select Case VarType(value)
        Case vbEmpty, vbNull
            Exit Sub
        Case vbString
            text = trimmed(CStr(value))
            If Len(text) = 0 Then Exit Sub
            s.kind(r, c) = 1
        Case vbBoolean
            text = IIf(value, "1", "0"): s.kind(r, c) = 1
        Case vbError
            text = "#ERR": s.kind(r, c) = 1
        Case vbDate
            text = Format$(value, "yyyy-mm-dd") & "T" & Format$(value, "hh:nn:ss"): s.kind(r, c) = 1
        Case Else
            text = CStr(value): s.kind(r, c) = 2
    End Select
    s.txt(r, c) = text
    s.held(r, c) = 1
End Sub

Private Function trimmed(ByVal text As String) As String
    If InStr(text, ChrW$(160)) > 0 Then text = Replace(text, ChrW$(160), " ")
    If InStr(text, vbLf) > 0 Then text = Replace(text, vbLf, " ")
    If InStr(text, vbCr) > 0 Then text = Replace(text, vbCr, " ")
    If InStr(text, vbTab) > 0 Then text = Replace(text, vbTab, " ")
    trimmed = Trim$(text)
End Function

' Fills, bold, merged cells, widths and heights from the XML of the used range.
' Splitting the text is many times faster than loading it in an XML parser.
Private Sub read_styles(ByVal xml As String, ByRef s As Grid)
    Dim parts() As String, cells() As String, ids As Object, tag As String, id As String
    Dim fills() As Long, bolds() As Byte, col_style() As Long, seen() As Boolean
    Dim i As Long, j As Long, k As Long, q As Long, r As Long, c As Long, rr As Long, cc As Long
    Dim span As Long, across As Long, down As Long, row_style As Long, style As Long
    Dim start As Long, finish As Long, usual As Double, size As Double, ncol As Long

    start = InStr(xml, "<Table")
    If start = 0 Then Exit Sub
    Set ids = CreateObject("Scripting.Dictionary")
    parts = Split(Left$(xml, start), "<Style ")
    ReDim fills(0 To UBound(parts)): ReDim bolds(0 To UBound(parts))
    For i = 1 To UBound(parts)
        ids(attr_text(parts(i), "ss:ID=""")) = i
        j = InStr(parts(i), "<Interior")
        If j > 0 Then
            tag = Mid$(parts(i), j, InStr(j, parts(i), ">") - j)
            If InStr(tag, "ss:Pattern=") > 0 Then fills(i) = colour_number(attr_text(tag, "ss:Color="""))
        End If
        j = InStr(parts(i), "<Font")
        If j > 0 Then If InStr(Mid$(parts(i), j, InStr(j, parts(i), ">") - j), "ss:Bold=""1""") > 0 Then bolds(i) = 1
    Next i

    finish = InStr(start, xml, "</Table>")
    If finish = 0 Then finish = Len(xml) + 1        ' a table with nothing in it
    parts = Split(Mid$(xml, start, finish - start), "<Row")
    ncol = s.used.c1 - s.used.c0 + 1
    ReDim col_style(1 To ncol)

    ' Columns
    cells = Split(parts(0), "<Column")
    usual = Val(attr_text(cells(0), "ss:DefaultColumnWidth="""))
    If usual = 0 Then usual = 48
    For c = 0 To UBound(s.wide): s.wide(c) = usual: Next c
    c = 0
    For j = 1 To UBound(cells)
        i = Val(attr_text(cells(j), "ss:Index="""))
        c = IIf(i > 0, i, c + 1)
        span = Val(attr_text(cells(j), "ss:Span="""))
        id = attr_text(cells(j), "ss:StyleID=""")
        tag = attr_text(cells(j), "ss:Width=""")
        For k = c To c + span
            If k > ncol Then Exit For
            If Len(id) > 0 Then If ids.Exists(id) Then col_style(k) = ids(id)
            If Len(tag) > 0 Then s.wide(k + s.used.c0 - 1) = Val(tag)
        Next k
        c = c + span
    Next j

    ' Rows. A height of 409 or more is a default Excel reports for sheets without one.
    usual = Val(attr_text(cells(0), "ss:DefaultRowHeight="""))
    If usual = 0 Or usual >= 409 Then usual = 15
    For r = 0 To UBound(s.high): s.high(r) = usual: Next r
    r = 0
    For i = 1 To UBound(parts)
        cells = Split(parts(i), "<Cell")
        tag = cells(0)
        j = Val(attr_text(tag, "ss:Index="""))
        r = IIf(j > 0, j, r + 1)
        span = Val(attr_text(tag, "ss:Span="""))
        size = Val(attr_text(tag, "ss:Height="""))
        id = attr_text(tag, "ss:StyleID=""")
        row_style = 0
        If Len(id) > 0 Then If ids.Exists(id) Then row_style = ids(id)
        rr = r + s.used.r0 - 1
        If size > 0 And size < 409 Then
            For q = rr To rr + span
                If q <= s.used.r1 Then s.high(q) = size
            Next q
        End If
        ReDim seen(1 To ncol)
        c = 0
        For j = 1 To UBound(cells)
            tag = Left$(cells(j), InStr(cells(j), ">"))
            k = 0: across = 0: down = 0: style = 0
            If InStr(tag, "ss:Index") > 0 Then k = Val(attr_text(tag, "ss:Index="""))
            c = IIf(k > 0, k, c + 1)
            If InStr(tag, "ss:Merge") > 0 Then
                across = Val(attr_text(tag, "ss:MergeAcross="""))
                down = Val(attr_text(tag, "ss:MergeDown="""))
            End If
            id = attr_text(tag, "ss:StyleID=""")
            If Len(id) > 0 Then If ids.Exists(id) Then style = ids(id)
            cc = c + s.used.c0 - 1
            If across + down > 0 And cc <= s.used.c1 Then
                s.across(rr, cc) = across + 1: s.down(rr, cc) = down + 1
            End If
            For k = cc To least(cc + across, s.used.c1)
                seen(k - s.used.c0 + 1) = True
                For q = rr To least(rr + down, s.used.r1)
                    If fills(style) <> 0 Then s.fill(q, k) = fills(style)
                    If bolds(style) Then s.bold(q, k) = 1
                    If q > rr Or k > cc Then
                        s.txt(q, k) = "": s.kind(q, k) = 0
                        s.held(q, k) = s.held(rr, cc)
                    End If
                Next q
            Next k
            c = c + across
        Next j
        For k = 1 To ncol
            If Not seen(k) Then
                style = IIf(row_style > 0, row_style, col_style(k))
                If fills(style) <> 0 Or bolds(style) Then
                    cc = k + s.used.c0 - 1
                    For q = rr To least(rr + span, s.used.r1)
                        If s.fill(q, cc) = 0 Then
                            s.fill(q, cc) = fills(style)
                            If bolds(style) Then s.bold(q, cc) = 1
                        End If
                    Next q
                End If
            End If
        Next k
        r = r + span
    Next i
End Sub

' The text after key (which ends in =") up to the closing quote.
Private Function attr_text(ByRef tag As String, ByVal key As String) As String
    Dim start As Long
    start = InStr(tag, key)
    If start = 0 Then Exit Function
    start = start + Len(key)
    attr_text = Mid$(tag, start, InStr(start, tag, """") - start)
End Function

' "#D9E1F2" as a number above 0. White counts as no fill.
Private Function colour_number(ByVal hex_code As String) As Long
    If Len(hex_code) <> 7 Or UCase$(hex_code) = "#FFFFFF" Then Exit Function
    colour_number = CLng("&H" & Mid$(hex_code, 2)) + 1
End Function

' === Boxes ====================================================================

Private Function make_box(ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long) As Box
    make_box.r0 = r0: make_box.c0 = c0: make_box.r1 = r1: make_box.c1 = c1
End Function

Private Sub add_box(ByRef list As BoxList, ByRef b As Box)
    list.n = list.n + 1
    If list.n = 1 Then
        ReDim list.b(1 To 16)
    ElseIf list.n > UBound(list.b) Then
        ReDim Preserve list.b(1 To list.n * 2)
    End If
    list.b(list.n) = b
End Sub

Public Function rows_of(ByRef b As Box) As Long
    rows_of = b.r1 - b.r0 + 1
End Function

Public Function cols_of(ByRef b As Box) As Long
    cols_of = b.c1 - b.c0 + 1
End Function

Private Function least(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then least = a Else least = b
End Function

Private Function most(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then most = a Else most = b
End Function

Public Function overlap(ByRef a As Box, ByRef b As Box) As Boolean
    overlap = Not (a.r1 < b.r0 Or b.r1 < a.r0 Or a.c1 < b.c0 Or b.c1 < a.c0)
End Function

Private Function around(ByRef a As Box, ByRef b As Box) As Box
    around = make_box(least(a.r0, b.r0), least(a.c0, b.c0), most(a.r1, b.r1), most(a.c1, b.c1))
End Function

' The part of a box's cells that are set in the mask.
Private Function share(ByRef mask() As Byte, ByRef b As Box) As Double
    Dim r As Long, c As Long, n As Long
    For c = b.c0 To b.c1
        For r = b.r0 To b.r1
            If mask(r, c) Then n = n + 1
        Next r
    Next c
    share = n / (CDbl(rows_of(b)) * cols_of(b))
End Function

Private Function fill_share(ByRef s As Grid, ByRef b As Box) As Double
    Dim r As Long, c As Long, n As Long
    For c = b.c0 To b.c1
        For r = b.r0 To b.r1
            If s.fill(r, c) <> 0 Then n = n + 1
        Next r
    Next c
    fill_share = n / (CDbl(rows_of(b)) * cols_of(b))
End Function

Private Function value_share(ByRef s As Grid, ByRef b As Box) As Double
    Dim r As Long, c As Long, n As Long
    For c = b.c0 To b.c1
        For r = b.r0 To b.r1
            If s.kind(r, c) Then n = n + 1
        Next r
    Next c
    value_share = n / (CDbl(rows_of(b)) * cols_of(b))
End Function

' How many different fills a box has, counting no more than enough of them.
Private Function fill_kinds(ByRef s As Grid, ByRef b As Box, ByVal blanks_too As Boolean, _
                            Optional ByVal enough As Long = 100000) As Long
    Dim kinds As Object, r As Long, c As Long, last As Long
    If b.r1 < b.r0 Or b.c1 < b.c0 Then Exit Function
    Set kinds = CreateObject("Scripting.Dictionary")
    last = -1
    For c = b.c0 To b.c1
        For r = b.r0 To b.r1
            If s.fill(r, c) <> last Then
                last = s.fill(r, c)
                If last <> 0 Or blanks_too Then
                    kinds(last) = 1
                    If kinds.count >= enough Then fill_kinds = enough: Exit Function
                End If
            End If
        Next r
    Next c
    fill_kinds = kinds.count
End Function

Private Function values_in_row(ByRef s As Grid, ByVal r As Long, ByVal c0 As Long, ByVal c1 As Long) As Long
    Dim c As Long
    For c = c0 To c1
        If s.kind(r, c) Then values_in_row = values_in_row + 1
    Next c
End Function

Private Function values_in_col(ByRef s As Grid, ByVal c As Long, ByVal r0 As Long, ByVal r1 As Long) As Long
    Dim r As Long
    For r = r0 To r1
        If s.kind(r, c) Then values_in_col = values_in_col + 1
    Next r
End Function

Private Function row_text(ByRef s As Grid, ByVal r As Long, ByVal c0 As Long, ByVal c1 As Long) As String
    Dim c As Long
    For c = c0 To c1
        If s.kind(r, c) Then row_text = row_text & IIf(Len(row_text) > 0, " ", "") & s.txt(r, c)
    Next c
End Function

' Cut a box at its blank rows and columns until nothing splits.
Private Sub cut(ByRef mask() As Byte, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long, ByRef out As BoxList)
    Dim hit() As Boolean, r As Long, c As Long, first As Long, parts As Long
    ReDim hit(c0 To c1 + 1)
    For c = c0 To c1
        For r = r0 To r1
            If mask(r, c) Then hit(c) = True: Exit For
        Next r
        If hit(c) Then
            If c = c0 Then
                parts = parts + 1
            ElseIf Not hit(c - 1) Then
                parts = parts + 1
            End If
        End If
    Next c
    If parts = 0 Then Exit Sub
    For c = c0 To c1 + 1
        If hit(c) And first = 0 Then first = c
        If Not hit(c) And first > 0 Then
            If parts > 1 Then Call cut(mask, r0, first, r1, c - 1, out) Else c0 = first: c1 = c - 1: Exit For
            first = 0
        End If
    Next c
    If parts > 1 Then Exit Sub

    parts = 0: first = 0
    ReDim hit(r0 To r1 + 1)
    For c = c0 To c1
        For r = r0 To r1
            If mask(r, c) Then hit(r) = True
        Next r
    Next c
    For r = r0 To r1
        If hit(r) And Not hit(r + 1) Then parts = parts + 1
    Next r
    For r = r0 To r1 + 1
        If hit(r) And first = 0 Then first = r
        If Not hit(r) And first > 0 Then
            If parts > 1 Then Call cut(mask, first, c0, r - 1, c1, out) Else Call add_box(out, make_box(first, c0, r - 1, c1))
            first = 0
        End If
    Next r
End Sub

Private Sub cut_box(ByRef mask() As Byte, ByRef b As Box, ByRef out As BoxList)
    Call cut(mask, b.r0, b.c0, b.r1, b.c1, out)
End Sub

' The pieces of a box that only touch at a corner. Pieces whose boxes overlap are joined.
Private Sub islands(ByRef mask() As Byte, ByRef b As Box, ByRef out As BoxList)
    Dim seen() As Byte, qr() As Long, qc() As Long, head As Long, tail As Long
    Dim r As Long, c As Long, i As Long, j As Long, k As Long, y As Long, x As Long, me_box As Box, joined As Boolean
    If share(mask, b) = 1 Then Call add_box(out, b): Exit Sub
    ReDim seen(b.r0 To b.r1, b.c0 To b.c1)
    ReDim qr(1 To rows_of(b) * cols_of(b)): ReDim qc(1 To rows_of(b) * cols_of(b))
    For c = b.c0 To b.c1
        For r = b.r0 To b.r1
            If mask(r, c) And seen(r, c) = 0 Then
                head = 1: tail = 1: qr(1) = r: qc(1) = c: seen(r, c) = 1
                me_box = make_box(r, c, r, c)
                Do While head <= tail
                    For k = 1 To 4
                        y = qr(head) + Choose(k, 1, -1, 0, 0): x = qc(head) + Choose(k, 0, 0, 1, -1)
                        If y >= b.r0 And y <= b.r1 And x >= b.c0 And x <= b.c1 Then
                            If mask(y, x) And seen(y, x) = 0 Then
                                seen(y, x) = 1: tail = tail + 1: qr(tail) = y: qc(tail) = x
                                me_box = around(me_box, make_box(y, x, y, x))
                            End If
                        End If
                    Next k
                    head = head + 1
                Loop
                Call add_box(out, me_box)
            End If
        Next r
    Next c
    Do
        joined = False
        For i = 1 To out.n - 1
            For j = i + 1 To out.n
                If overlap(out.b(i), out.b(j)) Then
                    out.b(i) = around(out.b(i), out.b(j))
                    For k = j To out.n - 1: out.b(k) = out.b(k + 1): Next k
                    out.n = out.n - 1
                    joined = True: Exit For
                End If
            Next j
            If joined Then Exit For
        Next i
    Loop While joined
End Sub

' === Row numbers and column letters ===========================================

' The number a row or column label stands for, or -1.
Private Function label_number(ByVal text As String) As Long
    Dim k As Long, n As Long
    label_number = -1
    If Len(text) = 0 Or Len(text) > 8 Then Exit Function
    If Not text Like "*[!0-9]*" Then
        label_number = CLng(text)
    ElseIf (Len(text) <= 3 And Not text Like "*[!A-Z]*") Or text Like "[a-z]" Then
        text = UCase$(text)
        For k = 1 To Len(text): n = n * 26 + Asc(Mid$(text, k, 1)) - 64: Next k
        label_number = n
    End If
End Function

' A line of row numbers or column letters: 1, 2, 3 or A, B, C, in even steps. In a
' long line the first and the last may be words, like Street and Roof.
Private Function is_labels(ByRef s As Grid, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long) As Boolean
    Dim v() As Long, n As Long, r As Long, c As Long, i As Long, first As Long, last As Long, even As Long, gap As Long
    ReDim v(1 To (r1 - r0 + 1) * (c1 - c0 + 1))
    For r = r0 To r1
        For c = c0 To c1
            If s.kind(r, c) Then n = n + 1: v(n) = label_number(s.txt(r, c))
        Next c
    Next r
    If n < 3 Or n < 0.6 * UBound(v) Then Exit Function
    first = 1: last = n
    If last - first + 1 >= 10 And v(first) < 0 Then first = first + 1
    If last - first + 1 >= 10 And v(last) < 0 Then last = last - 1
    For i = first To last
        If v(i) < 0 Then Exit Function
    Next i
    gap = v(first + 1) - v(first)
    If gap = 0 Or Abs(gap) > 10 Then Exit Function
    For i = first To last - 1
        If v(i + 1) - v(i) = gap Then even = even + 1
    Next i
    is_labels = even >= 0.9 * (last - first)
End Function

Private Function is_label_col(ByRef s As Grid, ByVal c As Long, ByVal r0 As Long, ByVal r1 As Long) As Boolean
    If c >= s.used.c0 And c <= s.used.c1 Then is_label_col = is_labels(s, r0, c, r1, c)
End Function

Private Function is_label_row(ByRef s As Grid, ByVal r As Long, ByVal c0 As Long, ByVal c1 As Long) As Boolean
    If r >= s.used.r0 And r <= s.used.r1 Then is_label_row = is_labels(s, r, c0, r, c1)
End Function

' === Maps =====================================================================

' Runs of five or more columns of one width, and runs where two widths take turns.
Private Sub find_strips(ByRef s As Grid, ByRef out() As Strip, ByRef n As Long)
    Dim c As Long, e As Long, e2 As Long, middle As Double
    n = 0: ReDim out(1 To s.used.c1 - s.used.c0 + 1)
    c = s.used.c0
    Do While c <= s.used.c1
        e = c: middle = s.wide(c)
        Do While e + 1 <= s.used.c1
            If Abs(s.wide(e + 1) - middle) > IIf(0.15 * middle > 2.5, 0.15 * middle, 2.5) Then Exit Do
            e = e + 1
            middle = median(s.wide, c, e)
        Loop
        If e - c + 1 >= 5 Then
            n = n + 1: out(n).c0 = c: out(n).c1 = e: out(n).wide = middle
        ElseIf e - c + 1 < 3 Then
            e2 = c
            Do While e2 + 2 <= s.used.c1
                If Abs(s.wide(e2 + 2) - s.wide(e2)) > 2 Then Exit Do
                e2 = e2 + 1
            Loop
            If e2 + 1 - c + 1 >= 9 Then
                e = e2 + 1
                n = n + 1: out(n).c0 = c: out(n).c1 = e: out(n).turns = True
                out(n).wide = (s.wide(c) + s.wide(c + 1)) / 2
            End If
        End If
        c = e + 1
    Loop
End Sub

Private Function median(ByRef v() As Double, ByVal a As Long, ByVal b As Long) As Double
    Dim w() As Double, i As Long, j As Long, x As Double, n As Long
    n = b - a + 1
    ReDim w(1 To n)
    For i = 1 To n
        x = v(a + i - 1)
        For j = i - 1 To 1 Step -1
            If w(j) <= x Then Exit For
            w(j + 1) = w(j)
        Next j
        w(j + 1) = x
    Next i
    median = (w((n + 1) \ 2) + w(n \ 2 + 1)) / 2
End Function

' The map without title bars, row numbers, column letters and blank edges.
Private Function trim_map(ByRef s As Grid, ByRef whole As Box) As Box
    Dim b As Box, turn As Long, was As Box
    b = whole
    For turn = 1 To 8
        was = b
        If b.r1 - b.r0 >= 6 Then                                    ' stray notes with a blank row between
            If is_stray_row(s, b.r0, b.r0 + 1, b) Then b.r0 = b.r0 + 2
            If is_stray_row(s, b.r1, b.r1 - 1, b) Then b.r1 = b.r1 - 2
        End If
        If b.r1 - b.r0 >= 3 Then
            If is_title_bar(s, b.r0, b) Or is_lone_label_row(s, b.r0, b.r0 + 1, b) Or nothing_in(s.occ, b.r0, b.c0, b.r0, b.c1) Then b.r0 = b.r0 + 1
            If is_lone_label_row(s, b.r1, b.r1 - 1, b) Or is_title_bar(s, b.r1, b) Or nothing_in(s.occ, b.r1, b.c0, b.r1, b.c1) Then b.r1 = b.r1 - 1
        End If
        If b.c1 - b.c0 >= 3 Then
            If is_lone_label_col(s, b.c0, b.c0 + 1, b) Or nothing_in(s.occ, b.r0, b.c0, b.r1, b.c0) Then b.c0 = b.c0 + 1
            If is_lone_label_col(s, b.c1, b.c1 - 1, b) Or nothing_in(s.occ, b.r0, b.c1, b.r1, b.c1) Then b.c1 = b.c1 - 1
        End If
        If was.r0 = b.r0 And was.c0 = b.c0 And was.r1 = b.r1 And was.c1 = b.c1 Then Exit For
    Next turn
    trim_map = b
End Function

' Texts merged over the whole width are a note.
Private Function is_one_note(ByRef s As Grid, ByRef b As Box) As Boolean
    Dim r As Long, c As Long, n As Long
    For r = b.r0 To b.r1
        If fill_kinds(s, make_box(r, b.c0, r, b.c1), True, 2) > 1 Then Exit Function
        For c = b.c0 To b.c1
            If s.kind(r, c) Then
                n = n + 1
                If s.across(r, c) < 0.6 * cols_of(b) Then Exit Function
            End If
        Next c
    Next r
    is_one_note = n > 0
End Function

Private Function is_stray_row(ByRef s As Grid, ByVal r As Long, ByVal next_row As Long, ByRef b As Box) As Boolean
    If Not nothing_in(s.occ, next_row, b.c0, next_row, b.c1) Then Exit Function
    If fill_kinds(s, make_box(r, b.c0, r, b.c1), False, 1) > 0 Then Exit Function
    is_stray_row = values_in_row(s, r, b.c0, b.c1) <= 0.3 * cols_of(b)
End Function

Private Function is_title_bar(ByRef s As Grid, ByVal r As Long, ByRef b As Box) As Boolean
    If values_in_row(s, r, b.c0, b.c1) <> 1 Then Exit Function
    If Len(row_text(s, r, b.c0, b.c1)) <= 3 Then Exit Function
    is_title_bar = fill_kinds(s, make_box(r, b.c0, r, b.c1), True, 2) = 1
End Function

' Labels, and the next line in is not: a map may itself hold 1, 2, 3 in every row.
Private Function is_lone_label_row(ByRef s As Grid, ByVal r As Long, ByVal next_row As Long, ByRef b As Box) As Boolean
    If is_label_row(s, r, b.c0, b.c1) Then is_lone_label_row = Not is_label_row(s, next_row, b.c0, b.c1)
End Function

Private Function is_lone_label_col(ByRef s As Grid, ByVal c As Long, ByVal next_col As Long, ByRef b As Box) As Boolean
    If is_label_col(s, c, b.r0, b.r1) Then is_lone_label_col = Not is_label_col(s, next_col, b.r0, b.r1)
End Function

Private Function nothing_in(ByRef mask() As Byte, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long) As Boolean
    Dim r As Long, c As Long
    For c = c0 To c1
        For r = r0 To r1
            If mask(r, c) Then Exit Function
        Next r
    Next c
    nothing_in = True
End Function

' Edge columns of another width belong to the map when they carry its colours, or when
' they are narrower and hold something in a fifth of the rows.
Private Function grow(ByRef s As Grid, ByRef u As Box, ByVal usual As Double) As Box
    Dim side As Long, c As Long, b As Box, edge As Box
    b = u
    For side = 1 To 2
        Do
            c = IIf(side = 1, b.c0 - 1, b.c1 + 1)
            If c < s.used.c0 Or c > s.used.c1 Then Exit Do
            edge = make_box(b.r0, c, b.r1, c)
            If fill_share(s, edge) < 0.5 Then If s.wide(c) >= usual Or share(s.occ, edge) < 0.2 Then Exit Do
            If is_label_col(s, c, b.r0, b.r1) Then Exit Do
            If side = 1 Then b.c0 = c Else b.c1 = c
        Loop
    Next side
    grow = b
End Function

Private Sub use_up(ByRef s As Grid, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long)
    Dim r As Long, c As Long
    For c = most(c0, 0) To least(c1, s.used.c1)
        For r = most(r0, 0) To least(r1, s.used.r1)
            If s.occ(r, c) Then s.gone(r, c) = 1
        Next r
    Next c
End Sub

Private Sub find_maps(ByVal sheet As Long)
    Dim list() As Strip, n As Long, i As Long, first As Long
    first = block_count + 1
    Call find_strips(grids(sheet), list, n)
    For i = 1 To n
        Call map_in_strip(sheet, grids(sheet), list(i))
    Next i
    Call group_equal_maps(sheet, first)
End Sub

Private Sub map_in_strip(ByVal sheet As Long, ByRef s As Grid, ByRef strip_ As Strip)
    Dim whole As Box, pieces As BoxList, big As Box, u As Box, has_big As Boolean
    Dim cells As Long, filled As Long, kinds As Long, high() As Double, n As Long, r As Long, c As Long, i As Long
    Dim ratio As Double, columns As Long, ok As Boolean
    whole = make_box(s.used.r0, strip_.c0, s.used.r1, strip_.c1)
    ReDim high(1 To rows_of(whole))
    For r = whole.r0 To whole.r1
        ok = False
        For c = whole.c0 To whole.c1
            If s.occ(r, c) Then
                ok = True: cells = cells + 1
                If s.fill(r, c) <> 0 Then filled = filled + 1
            End If
        Next c
        If ok Then n = n + 1: high(n) = s.high(r)
    Next r
    If cells < 12 Then Exit Sub
    ratio = strip_.wide / median(high, 1, n)
    columns = cols_of(whole)
    kinds = fill_kinds(s, whole, False, 2)
    ok = (ratio >= 0.45 And ratio <= 2) _
        Or (ratio <= 4 And columns >= 7 And filled >= 0.9 * cells And kinds >= 2) _
        Or (ratio <= 3.6 And columns >= 25) _
        Or (strip_.turns And ratio < 2.5)
    If Not ok Then Exit Sub

    Call cut_box(s.occ, whole, pieces)
    If found_tiles(sheet, s, pieces) Then Exit Sub

    For i = 1 To pieces.n
        If rows_of(pieces.b(i)) >= 2 And cols_of(pieces.b(i)) >= 2 And CDbl(rows_of(pieces.b(i))) * cols_of(pieces.b(i)) >= 9 And Not is_one_note(s, pieces.b(i)) Then
            If has_big Then big = around(big, pieces.b(i)) Else big = pieces.b(i)
            has_big = True
        End If
    Next i
    If Not has_big Then Exit Sub
    u = trim_map(s, big)
    If rows_of(u) < 4 Or cols_of(u) < 4 Then Exit Sub
    If is_one_note(s, u) Then Exit Sub
    If strip_.c0 = u.c0 Or strip_.c1 = u.c1 Then If middle_of_table(s, u) Then Exit Sub
    u = grow(s, u, strip_.wide)
    For i = 1 To block_count                ' two strips can grow into one and the same map
        If blocks(i).sheet = sheet And blocks(i).kind = "Map" And blocks(i).count = 0 Then
            If overlap(blocks(i).area, u) Then Exit For
        End If
    Next i
    If i <= block_count Then
        u = around(blocks(i).area, u)
        blocks(i).area = u
    Else
        i = new_block(sheet, u, "Map")
    End If
    Call use_up(s, u.r0, u.c0, u.r1, u.c1)
    Call use_up(s, big.r0, big.c0, big.r1, big.c1)
    For i = 1 To 2
        If is_label_col(s, u.c0 - i, u.r0, u.r1) Then Call use_up(s, s.used.r0, u.c0 - i, s.used.r1, u.c0 - i)
        If is_label_col(s, u.c1 + i, u.r0, u.r1) Then Call use_up(s, s.used.r0, u.c1 + i, s.used.r1, u.c1 + i)
        If is_label_row(s, u.r0 - i, u.c0, u.c1) Then Call use_up(s, u.r0 - i, u.c0 - 2, u.r0 - i, u.c1 + 2)
        If is_label_row(s, u.r1 + i, u.c0, u.c1) Then Call use_up(s, u.r1 + i, u.c0 - 2, u.r1 + i, u.c1 + 2)
    Next i
End Sub

' A full column of data beside the strip, with values the strip itself does not have,
' means the strip is the middle of a table. One or two marks repeated are not data.
Private Function middle_of_table(ByRef s As Grid, ByRef u As Box) As Boolean
    Dim inner As Object, marks As Object, side As Long, r As Long, c As Long, text As String, ok As Boolean
    For side = 1 To 2
        c = IIf(side = 1, u.c0 - 1, u.c1 + 1)
        If c >= s.used.c0 And c <= s.used.c1 Then
            If values_in_col(s, c, u.r0 + 1, u.r1) >= 0.8 * (u.r1 - u.r0) Then
                If Not is_label_col(s, c, u.r0 + 1, u.r1) Then
                    If inner Is Nothing Then
                        Set inner = CreateObject("Scripting.Dictionary")
                        Call add_texts(inner, s, u)
                    End If
                    Set marks = CreateObject("Scripting.Dictionary")
                    ok = False
                    For r = u.r0 + 1 To u.r1
                        text = s.txt(r, c)
                        If Not inner.Exists(text) Then ok = True
                        If Len(text) > 0 Then marks(text) = 1
                    Next r
                    If ok And marks.count > 2 Then middle_of_table = True: Exit Function
                End If
            End If
        End If
    Next side
End Function

Private Sub add_texts(ByVal texts As Object, ByRef s As Grid, ByRef b As Box)
    Dim r As Long, c As Long
    For c = b.c0 To b.c1
        For r = b.r0 To b.r1
            texts(s.txt(r, c)) = 1
        Next r
    Next c
End Sub

' Several separate, solid blocks in one strip are tiles, each a map of its own.
Private Function found_tiles(ByVal sheet As Long, ByRef s As Grid, ByRef pieces As BoxList) As Boolean
    Dim tiles As BoxList, kept As BoxList, t As Box, u As Box, i As Long, j As Long, clash As Boolean
    Dim copies As Long, best As Long, best_at As Long, whole As Long, side As Long
    For i = 1 To pieces.n
        t = trim_map(s, pieces.b(i))
        If rows_of(t) >= 2 And cols_of(t) >= 3 And Not is_one_note(s, t) Then
            If share(s.occ, t) >= 0.75 Then
                If rows_of(t) >= 3 Then
                    Call add_box(tiles, t)
                ElseIf share(s.held, t) > 0.75 Then
                    Call add_box(tiles, t)
                End If
            End If
        End If
    Next i
    If tiles.n < 2 Then Exit Function
    For i = 1 To pieces.n           ' anything left over means it is one map
        If rows_of(pieces.b(i)) >= 2 And cols_of(pieces.b(i)) >= 2 And Not is_one_note(s, pieces.b(i)) Then
            clash = False
            For j = 1 To tiles.n
                If overlap(pieces.b(i), tiles.b(j)) Then clash = True: Exit For
            Next j
            If Not clash Then Exit Function
        End If
    Next i

    ' When nearly all are one size, the odd ones are titles and keys
    For i = 1 To tiles.n
        copies = 0
        For j = 1 To tiles.n
            If rows_of(tiles.b(j)) = rows_of(tiles.b(i)) And cols_of(tiles.b(j)) = cols_of(tiles.b(i)) Then copies = copies + 1
        Next j
        If copies > best Then best = copies: best_at = i
    Next i
    If best >= 3 And best < tiles.n And tiles.n <= best + 3 Then
        t = tiles.b(best_at)
        For i = 1 To tiles.n
            If Abs(rows_of(tiles.b(i)) - rows_of(t)) <= 1 And Abs(cols_of(tiles.b(i)) - cols_of(t)) <= 1 Then Call add_box(kept, tiles.b(i))
        Next i
        tiles = kept
    End If

    u = tiles.b(1)
    For i = 2 To tiles.n: u = around(u, tiles.b(i)): Next i
    found_tiles = True
    For i = 1 To tiles.n
        t = tiles.b(i)
        Call use_up(s, t.r0, t.c0, t.r1, t.c1)
        For side = 1 To 2
            j = IIf(side = 1, t.c0 - 1, t.c1 + 1)
            If is_label_col(s, j, t.r0, t.r1) Then Call use_up(s, t.r0, j, t.r1, j)
            j = IIf(side = 1, t.r0 - 1, t.r1 + 1)
            If is_label_row(s, j, t.c0, t.c1) Then Call use_up(s, j, t.c0 - 1, j, t.c1 + 1)
        Next side
    Next i
    If tiles.n > 40 Then            ' too many to name: one map of them all
        u = make_box(u.r0, s.used.c0, u.r1, s.used.c1)
        Call tighten(s.occ, u)
        whole = new_block(sheet, u, "Map")
        blocks(whole).note = tiles.n & " separate pictures"
        Call use_up(s, u.r0, u.c0, u.r1, u.c1)
    ElseIf tiles.n >= 3 Then
        whole = new_block(sheet, u, "Map collection")
        For i = 1 To tiles.n
            Call add_member(whole, new_block(sheet, tiles.b(i), "Map"))
        Next i
    Else
        For i = 1 To tiles.n
            whole = new_block(sheet, tiles.b(i), "Map")
        Next i
    End If
End Function

' Shrink a box to the cells that are set.
Private Sub tighten(ByRef mask() As Byte, ByRef b As Box)
    Do While b.r0 < b.r1
        If Not nothing_in(mask, b.r0, b.c0, b.r0, b.c1) Then Exit Do
        b.r0 = b.r0 + 1
    Loop
    Do While b.r0 < b.r1
        If Not nothing_in(mask, b.r1, b.c0, b.r1, b.c1) Then Exit Do
        b.r1 = b.r1 - 1
    Loop
    Do While b.c0 < b.c1
        If Not nothing_in(mask, b.r0, b.c0, b.r1, b.c0) Then Exit Do
        b.c0 = b.c0 + 1
    Loop
    Do While b.c0 < b.c1
        If Not nothing_in(mask, b.r0, b.c1, b.r1, b.c1) Then Exit Do
        b.c1 = b.c1 - 1
    Loop
End Sub

' Three or more maps of one size on a sheet are a collection.
Private Sub group_equal_maps(ByVal sheet As Long, ByVal first As Long)
    Dim i As Long, j As Long, last As Long, u As Box, whole As Long, same() As Long, n As Long
    last = block_count
    If last < first + 2 Then Exit Sub
    For i = first To last
        ReDim same(1 To last)
        n = 0
        For j = i To last
            If blocks(j).kind = "Map" And blocks(j).part_of = 0 Then
                If rows_of(blocks(j).area) = rows_of(blocks(i).area) And cols_of(blocks(j).area) = cols_of(blocks(i).area) Then n = n + 1: same(n) = j
            End If
        Next j
        If n >= 3 And same(1) = i And rows_of(blocks(i).area) <= 40 Then
            u = blocks(i).area
            For j = 2 To n: u = around(u, blocks(same(j)).area): Next j
            whole = new_block(sheet, u, "Map collection")
            For j = 1 To n: Call add_member(whole, same(j)): Next j
        End If
    Next i
End Sub

' === Tables ===================================================================

' Title rows above the header, a heading down the side, notes and totals underneath,
' and blank edges are not part of the table. The titles come back in heading.
Private Sub trim_table(ByRef s As Grid, ByRef b As Box, ByRef heading As String)
    Dim e As Long, c As Long, n As Long, r As Long, width As Long, last As Long
    Call cut_titles(s, b, heading)
    Do While b.r1 - b.r0 >= 2 And b.c1 - b.c0 >= 2      ' two titles side by side over a full header
        n = values_in_row(s, b.r0, b.c0, b.c1): width = values_in_row(s, b.r0 + 1, b.c0, b.c1)
        If n * 2 > width Or width < b.c1 - b.c0 Then Exit Do
        If Not row_stands_out(s, b.r0 + 1, b) Or row_stands_out(s, b.r0 + 2, b) Then Exit Do
        Call add_heading(heading, row_text(s, b.r0, b.c0, b.c1)): b.r0 = b.r0 + 1
    Loop
    Do While b.c1 - b.c0 >= 3 And b.r1 > b.r0 + 2       ' a heading down the side
        n = values_in_col(s, b.c0, b.r0, b.r1)
        If n > 2 Then Exit Do
        If n = 2 Then If Not tall_merge(s, b.c0, b.r0, b.r1) Then Exit Do
        If values_in_col(s, b.c0 + 1, b.r0, b.r1) < 3 Then Exit Do
        If fill_kinds(s, make_box(b.r0 + 1, b.c0, b.r1, b.c0), True, 3) >= 3 Then Exit Do
        For r = b.r0 To b.r1
            If s.kind(r, b.c0) Then Call add_heading(heading, s.txt(r, b.c0))
        Next r
        b.c0 = b.c0 + 1
    Loop
    Do While b.r1 - b.r0 >= 2 And b.c1 > b.c0           ' a note or a total underneath
        If values_in_row(s, b.r1, b.c0, b.c1) <> 1 Then Exit Do
        For c = b.c0 To b.c1
            If s.kind(b.r1, c) Then Exit For
        Next c
        If (Len(s.txt(b.r1, c)) > 25 And InStr(s.txt(b.r1, c), " ") > 0 And c = b.c0) Or s.across(b.r1, c) >= 3 Then
            b.r1 = b.r1 - 1
        ElseIf b.c1 - b.c0 = 1 And c = b.c1 And s.fill(b.r1, b.c0) = 0 And values_in_row(s, b.r1 - 1, b.c0, b.c1) = 2 Then
            b.r1 = b.r1 - 1
        Else
            Exit Do
        End If
    Loop
    Call cut_titles(s, b, heading)
    For e = 1 To 2                                      ' blank edge columns, unless they are a colour key
        Do While b.c1 > b.c0
            c = IIf(e = 1, b.c1, b.c0)
            If values_in_col(s, c, b.r0, b.r1) > 0 Then Exit Do
            n = fill_kinds(s, make_box(b.r0 + 1, c, b.r1, c), False)
            If n >= 2 And n >= 0.6 * (b.r1 - b.r0) Then Exit Do
            If e = 1 Then b.c1 = b.c1 - 1 Else b.c0 = b.c0 + 1
        Loop
    Next e
    Do While b.r1 > b.r0                                ' blank rows underneath
        If values_in_row(s, b.r1, b.c0, b.c1) > 0 Then Exit Do
        last = fill_kinds(s, make_box(b.r1, b.c0, b.r1, b.c1), True, 2)
        If last <> 1 Then If share(s.held, make_box(b.r1, b.c0, b.r1, b.c1)) < 1 Then Exit Do
        b.r1 = b.r1 - 1
    Loop
End Sub

Private Sub cut_titles(ByRef s As Grid, ByRef b As Box, ByRef heading As String)
    Dim n As Long, r As Long, fuller As Boolean
    Do While b.r1 > b.r0 And b.c1 > b.c0
        n = values_in_row(s, b.r0, b.c0, b.c1)
        If n > 1 Then Exit Do
        fuller = False
        For r = b.r0 + 1 To least(b.r0 + 3, b.r1)
            If values_in_row(s, r, b.c0, b.c1) > 1 Then fuller = True
        Next r
        If Not fuller Then Exit Do
        If n = 1 Then Call add_heading(heading, row_text(s, b.r0, b.c0, b.c1))
        b.r0 = b.r0 + 1
    Loop
End Sub

Private Sub add_heading(ByRef heading As String, ByVal text As String)
    heading = heading & IIf(Len(heading) > 0 And Len(text) > 0, " ", "") & text
End Sub

' Every value in the row is bold, or every value sits on a fill.
Private Function row_stands_out(ByRef s As Grid, ByVal r As Long, ByRef b As Box) As Boolean
    Dim c As Long, all_filled As Boolean, all_bold As Boolean
    all_filled = True: all_bold = True
    For c = b.c0 To b.c1
        If s.kind(r, c) Then
            If s.fill(r, c) = 0 Then all_filled = False
            If s.bold(r, c) = 0 Then all_bold = False
        End If
    Next c
    row_stands_out = all_filled Or all_bold
End Function

Private Function tall_merge(ByRef s As Grid, ByVal c As Long, ByVal r0 As Long, ByVal r1 As Long) As Boolean
    Dim r As Long
    For r = r0 To r1
        If s.down(r, c) >= 3 And s.down(r, c) >= 0.6 * (r1 - r0) Then tall_merge = True: Exit Function
    Next r
End Function

' The first row reads as a header: bold or filled where the second is not, or text
' above a column of numbers.
Private Function header_ok(ByRef s As Grid, ByRef b As Box) As Boolean
    Dim c As Long, r As Long, top_bold As Boolean, low_bold As Boolean, top_filled As Boolean, low_filled As Boolean
    Dim all_text As Boolean, numbers As Boolean
    top_bold = True: low_bold = True: top_filled = True: low_filled = True: all_text = True
    For c = b.c0 To b.c1
        If s.bold(b.r0, c) = 0 And s.held(b.r0, c) Then top_bold = False
        If s.bold(b.r0 + 1, c) = 0 Then low_bold = False
        If s.fill(b.r0, c) = 0 Then top_filled = False
        If s.fill(b.r0 + 1, c) = 0 Then low_filled = False
        If s.kind(b.r0, c) <> 1 Then all_text = False
    Next c
    If (top_bold And Not low_bold) Or (top_filled And Not low_filled) Then header_ok = True: Exit Function
    If Not all_text Then Exit Function
    For c = b.c0 To b.c1
        numbers = True
        For r = b.r0 + 1 To least(b.r1, b.r0 + 12)
            If s.kind(r, c) = 1 Then numbers = False: Exit For
        Next r
        If numbers Then header_ok = True: Exit Function
    Next c
End Function

' The first row (or the first two) is all bold or all filled and the next is not.
Private Function is_marked(ByRef s As Grid, ByRef b As Box) As Boolean
    If b.r1 <= b.r0 Then Exit Function
    If b.r1 > b.r0 + 1 Then
        If row_all(s, b.r0, b, False) And row_all(s, b.r0 + 1, b, False) And Not row_all(s, b.r0 + 2, b, False) Then is_marked = True: Exit Function
    End If
    is_marked = (row_all(s, b.r0, b, True) And Not row_all(s, b.r0 + 1, b, True)) _
             Or (row_all(s, b.r0, b, False) And Not row_all(s, b.r0 + 1, b, False))
End Function

Private Function row_all(ByRef s As Grid, ByVal r As Long, ByRef b As Box, ByVal look_for_bold As Boolean) As Boolean
    Dim c As Long
    For c = b.c0 To b.c1
        If s.held(r, c) Then
            If look_for_bold Then
                If s.bold(r, c) = 0 Then Exit Function
            ElseIf s.fill(r, c) = 0 Then
                Exit Function
            End If
        End If
    Next c
    row_all = True
End Function

' What sort of value a text is, to tell one kind of column from another.
Private Function shape_of(ByVal text As String) As String
    Dim bare As String, k As Long
    If Len(text) = 0 Then Exit Function
    bare = text
    If Left$(bare, 1) = "-" Then bare = Mid$(bare, 2)
    If Right$(bare, 1) = "%" Then bare = Left$(bare, Len(bare) - 1)
    If Len(bare) > 0 And Not bare Like "*[!0-9.,]*" Then shape_of = "n": Exit Function
    For k = 1 To 3
        If k < Len(text) And Len(text) - k <= 3 Then
            If Not Left$(text, k) Like "*[!A-Z]*" And Not Mid$(text, k + 1) Like "*[!0-9]*" Then shape_of = "cell": Exit Function
        End If
    Next k
    shape_of = IIf(Len(text) <= 12, "t", "long")
End Function

' The one shape of all values in a box, "" when there are several.
Private Function one_shape(ByRef s As Grid, ByRef b As Box) As String
    Dim r As Long, c As Long, shape As String, found As String
    For c = b.c0 To b.c1
        For r = b.r0 To b.r1
            If s.kind(r, c) Then
                shape = shape_of(s.txt(r, c))
                If Len(found) = 0 Then found = shape
                If shape <> found Then Exit Function
            End If
        Next r
    Next c
    one_shape = found
End Function

Private Function all_different(ByRef s As Grid, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long) As Boolean
    Dim seen As Object, r As Long, c As Long
    Set seen = CreateObject("Scripting.Dictionary")
    For c = c0 To c1
        For r = r0 To r1
            If s.kind(r, c) = 0 Then Exit Function
            If seen.Exists(s.txt(r, c)) Then Exit Function
            seen(s.txt(r, c)) = 1
        Next r
    Next c
    all_different = True
End Function

' Trim one block and decide what it is.
Private Function typed_block(ByVal sheet As Long, ByRef s As Grid, ByRef area As Box) As Long
    Dim b As Box, heading As String, n As Long
    b = area
    Call trim_table(s, b, heading)
    n = new_block(sheet, b, "")
    blocks(n).heading = heading
    If rows_of(b) > 1 Then blocks(n).headed = header_ok(s, b)
    blocks(n).marked = is_marked(s, b)
    Call join_header_rows(s, b, blocks(n))
    If Not blocks(n).headed And cols_of(b) = 1 And rows_of(b) > 3 Then
        If shares_header_row(s, b) Then blocks(n).headed = True: blocks(n).marked = True
    End If
    blocks(n).kind = kind_of(s, b, blocks(n))
    If blocks(n).kind = "Ignore" And Not s.on_case Then Call keep_long_text(s, b, blocks(n))
    typed_block = n
End Function

' A whole story in one cell.
Private Sub keep_long_text(ByRef s As Grid, ByRef b As Box, ByRef x As Block)
    Dim r As Long, c As Long, n As Long, y As Long, w As Long
    For r = b.r0 To b.r1
        For c = b.c0 To b.c1
            If s.kind(r, c) Then n = n + 1: y = r: w = c
        Next c
    Next r
    If n <> 1 Then Exit Sub
    If Len(s.txt(y, w)) < 500 Then Exit Sub
    x.kind = "Long text"
    x.area = make_box(y, w, y, w)
End Sub

' A header of two or three rows: names with units under them, or groups of columns over
' the names. The lowest text that no other column has is the name, otherwise the highest
' one; texts that repeat on both rows are put together.
Private Sub join_header_rows(ByRef s As Grid, ByRef b As Box, ByRef x As Block)
    Dim n As Long, r As Long, c As Long, k As Long, j As Long, deep As Long, over_numbers As Boolean, texts() As String, names() As String, used As Object
    If rows_of(b) < 4 Or cols_of(b) < 2 Then Exit Sub
    For n = 0 To 3
        If b.r0 + n >= b.r1 Then Exit Sub
        If Not row_stands_out(s, b.r0 + n, b) Then Exit For
        If n > 0 Then If row_all(s, b.r0 + n, b, False) <> row_all(s, b.r0, b, False) Then If Not row_all(s, b.r0 + n, b, True) Then Exit For
    Next n
    If n < 2 Or n > 3 Then Exit Sub
    deep = b.r0 + n - 1
    For c = b.c0 To b.c1                    ' the last of these rows is text over at least one column of numbers
        If s.kind(deep, c) = 2 Then Exit Sub
        If s.kind(deep, c) = 1 And s.kind(deep + 1, c) = 2 And s.kind(deep + 2, c) <> 1 Then over_numbers = True
    Next c
    If Not over_numbers Then Exit Sub

    Set used = CreateObject("Scripting.Dictionary")
    ReDim texts(1 To n, b.c0 To b.c1): ReDim names(b.c0 To b.c1)
    For k = 1 To n
        For c = b.c0 To b.c1
            r = b.r0 + k - 1
            texts(k, c) = s.txt(r, c)
            If Len(texts(k, c)) = 0 And c > b.c0 Then       ' a name over several columns
                For j = c - 1 To b.c0 Step -1
                    If s.kind(r, j) Then
                        If s.across(r, j) > c - j Then texts(k, c) = s.txt(r, j)
                        Exit For
                    End If
                Next j
            End If
        Next c
    Next k
    If all_different(s, b.r0, b.c0, b.r0, b.c1) Then    ' the first row has a name for every column
        x.headed = True: x.marked = True: x.skip = n - 1
        Exit Sub
    End If
    For c = b.c0 To b.c1
        For k = n To 1 Step -1
            If Len(texts(k, c)) > 0 And alone_in_row(texts, k, c, b) Then names(c) = texts(k, c): Exit For
        Next k
        If Len(names(c)) = 0 Then
            For k = 1 To n
                If Len(texts(k, c)) > 0 And InStr(names(c), texts(k, c)) = 0 Then names(c) = Trim$(names(c) & " " & texts(k, c))
            Next k
            Do While Len(names(c)) > 20 And InStr(names(c), " ") > 0
                names(c) = Left$(names(c), InStrRev(names(c), " ") - 1)
            Loop
        End If
        If used.Exists(names(c)) Then       ' Low tide, Low tide 2
            used(names(c)) = used(names(c)) + 1
            names(c) = Trim$(names(c) & " " & used(names(c)))
        End If
        used(names(c)) = 1
    Next c
    x.headed = True: x.marked = True: x.skip = n - 1
    x.head_names = Join(names, vbTab)
End Sub

Private Function alone_in_row(ByRef texts() As String, ByVal k As Long, ByVal c As Long, ByRef b As Box) As Boolean
    Dim j As Long
    For j = b.c0 To b.c1
        If j <> c And texts(k, j) = texts(k, c) Then Exit Function
    Next j
    alone_in_row = True
End Function

' The first cell of a list has the fill of the header of a table beside it.
Private Function shares_header_row(ByRef s As Grid, ByRef b As Box) As Boolean
    Dim side As Long, c As Long, f As Long
    f = s.fill(b.r0, b.c0)
    If f = 0 Or s.kind(b.r0, b.c0) <> 1 Or f = s.fill(b.r0 + 1, b.c0) Then Exit Function
    For side = 1 To 2
        For c = 2 To 3
            If Not shares_header_row Then
                If side = 1 Then
                    If b.c0 - c - 1 >= 0 Then shares_header_row = s.kind(b.r0, b.c0 - c) = 1 And s.kind(b.r0, b.c0 - c - 1) = 1 And _
                        s.fill(b.r0, b.c0 - c) = f And s.fill(b.r0, b.c0 - c - 1) = f And s.fill(b.r0 + 1, b.c0 - c - 1) <> f
                ElseIf b.c0 + c + 1 <= s.used.c1 Then
                    shares_header_row = s.kind(b.r0, b.c0 + c) = 1 And s.kind(b.r0, b.c0 + c + 1) = 1 And _
                        s.fill(b.r0, b.c0 + c) = f And s.fill(b.r0, b.c0 + c + 1) = f And s.fill(b.r0 + 1, b.c0 + c + 1) <> f
                End If
            End If
        Next c
    Next side
End Function

' Every row holds one sort of value and the columns mix them: the records stand side by
' side. 1 when the first column names the fields, 2 when there are no names.
Private Function runs_sideways(ByRef s As Grid, ByRef b As Box) As Long
    Dim r As Long, c As Long, text As Boolean, number As Boolean, mixed As Long, words As Long, first As Long, seen As Object
    If cols_of(b) < 4 Or rows_of(b) < 2 Or rows_of(b) > 20 Then Exit Function
    first = b.c0 + 1
    For r = b.r0 To b.r1
        text = False: number = False
        For c = first To b.c1
            If s.kind(r, c) = 1 Then text = True
            If s.kind(r, c) = 2 Then number = True
        Next c
        If text And number Then Exit Function
        If text Then words = words + 1
    Next r
    If words = 0 Or words = rows_of(b) Then Exit Function
    For c = first To b.c1
        text = False: number = False
        For r = b.r0 To b.r1
            If s.kind(r, c) = 1 Then text = True
            If s.kind(r, c) = 2 Then number = True
        Next r
        If text And number Then mixed = mixed + 1
    Next c
    If mixed < 0.8 * (cols_of(b) - 1) Then Exit Function
    If words = 1 And s.kind(b.r0, b.c0 + 1) = 1 Then Exit Function     ' a header over numbers
    runs_sideways = 2
    For r = b.r0 To b.r1
        If s.kind(r, b.c0) <> 1 Then Exit Function
    Next r
    If all_different(s, b.r0, b.c0, b.r1, b.c0) Then runs_sideways = 1
End Function

Private Function kind_of(ByRef s As Grid, ByRef b As Box, ByRef x As Block) As String
    Dim nr As Long, nc As Long, r As Long, c As Long, values As Long, letters As Long, n As Long, body As Box, shape As String
    nr = rows_of(b): nc = cols_of(b)
    body = make_box(b.r0 + 1, b.c0, b.r1, b.c1)
    If x.skip > 0 Then                      ' judge it without the extra header rows
        kind_of = "Record table"
        If nc = 2 Then If all_different(s, b.r0 + 1 + x.skip, b.c0, b.r1, b.c0) Then kind_of = "Lookup"
        Exit Function
    End If
    If nc > 1 And nr > 1 And Not (x.headed And x.marked) Then
        n = runs_sideways(s, b)
        If n > 0 Then x.sideways = True: x.field_names = (n = 1): x.headed = False: kind_of = "Record table": Exit Function
        n = 0
    End If
    If nc = 1 Then
        For r = b.r0 To b.r1
            If s.kind(r, b.c0) Then values = values + 1: letters = letters + Len(s.txt(r, b.c0))
        Next r
        If values < 2 Or nr < 3 Then kind_of = "Ignore": Exit Function
        If letters / values > 25 Then kind_of = IIf(values >= 5, "Text", "Ignore"): Exit Function
        kind_of = "List"
        If fill_share(s, body) = 1 Then If fill_kinds(s, body, False) >= 0.8 * (nr - 1) Then kind_of = "Lookup": x.colour_key = True
        Exit Function
    End If
    If nr < 2 Then kind_of = "Ignore": Exit Function
    For r = b.r0 To b.r1
        values = values + values_in_row(s, r, b.c0, b.c1)
        If values >= 2 Then Exit For
    Next r
    If values < 2 Then kind_of = "Ignore": Exit Function

    If nc >= 5 And nr >= 5 Then
        If fill_kinds(s, body, False, 3) >= 3 Then
            If fill_share(s, body) >= 0.85 And value_share(s, b) < 0.6 Then kind_of = "Map": Exit Function
        End If
    End If
    If nc >= 20 And nc >= 10 * nr Then
        x.sideways = True
        kind_of = IIf(nr = 2, "List", "Record table")
        Exit Function
    End If
    If nr = 2 And nc >= 3 Then
        For c = b.c0 + 1 To b.c1
            If s.txt(b.r0, c) <> s.txt(b.r0, b.c0) Then Exit For
        Next c
        If c > b.c1 Then x.sideways = True: kind_of = "List": Exit Function
    End If

    If nc = 2 Then
        n = values_in_col(s, b.c0, b.r0 + 1, b.r1)
        If fill_share(s, make_box(b.r0 + 1, b.c0, b.r1, b.c0)) = 1 And n <= 0.5 * (nr - 1) Then
            x.colour_key = fill_kinds(s, make_box(b.r0 + 1, b.c0, b.r1, b.c0), True) >= 0.6 * (nr - 1)
        End If
        If n = 0 Then If fill_kinds(s, make_box(b.r0 + 1, b.c0, b.r1, b.c0), True, 2) >= 2 Then x.colour_key = True
        kind_of = "Record table"
        If x.colour_key Then
            kind_of = "Lookup"
        ElseIf all_different(s, b.r0 + IIf(x.headed, 1, 0), b.c0, b.r1, b.c0) Then
            kind_of = "Lookup"
        End If
        Exit Function
    End If

    kind_of = "Record table"
    If all_different(s, b.r0 + 1, b.c0, b.r1, b.c0) And all_different(s, b.r0, b.c0 + 1, b.r0, b.c1) Then
        If s.kind(b.r0, b.c0) = 0 Or filled_row_heads(s, b) Or same_heads(s, b) Then kind_of = "Cross-tab": Exit Function
        If nc >= 8 Then
            shape = one_shape(s, make_box(b.r0 + 1, b.c0 + 1, b.r1, b.c1))
            If shape = "cell" And nc >= 20 Then kind_of = "Cross-tab": Exit Function
            If Len(shape) > 0 Then If one_shape(s, make_box(b.r0, b.c0 + 1, b.r0, b.c1)) = "n" Then If number_heads(s, b) Then kind_of = "Cross-tab": Exit Function
        End If
    End If
    If Not x.headed And nc >= 4 And Abs(nr - nc) <= 1 Then
        If Len(one_shape(s, b)) > 0 And value_share(s, b) > 0.9 Then kind_of = "Map"
    End If
End Function

' Numbers as column names: they look different from the rest, or they go up.
Private Function number_heads(ByRef s As Grid, ByRef b As Box) As Boolean
    Dim c As Long
    If row_stands_out(s, b.r0, b) And Not row_stands_out(s, b.r0 + 1, b) Then number_heads = True: Exit Function
    For c = b.c0 + 2 To b.c1
        If Val(Replace(s.txt(b.r0, c), ",", "")) <= Val(Replace(s.txt(b.r0, c - 1), ",", "")) Then Exit Function
    Next c
    number_heads = True
End Function

' Row headings on one fill beside a plain body whose columns hold the same sort of values.
Private Function filled_row_heads(ByRef s As Grid, ByRef b As Box) As Boolean
    Dim r As Long, left_texts As Object, both As Object
    If s.fill(b.r0 + 1, b.c0) = 0 Then Exit Function
    If fill_kinds(s, make_box(b.r0 + 1, b.c0, b.r1, b.c0), True, 2) > 1 Then Exit Function
    If fill_share(s, make_box(b.r0 + 1, b.c0 + 1, b.r1, b.c1)) >= 0.1 Then Exit Function
    Set left_texts = CreateObject("Scripting.Dictionary"): Set both = CreateObject("Scripting.Dictionary")
    For r = b.r0 + 1 To b.r1: left_texts(s.txt(r, b.c0 + 1)) = 1: Next r
    For r = b.r0 + 1 To b.r1
        If left_texts.Exists(s.txt(r, b.c0 + 2)) Then both(s.txt(r, b.c0 + 2)) = 1
    Next r
    filled_row_heads = both.count >= 2
End Function

' The same names across the top and down the side: distances, results.
Private Function same_heads(ByRef s As Grid, ByRef b As Box) As Boolean
    Dim heads As Object, k As Long
    If rows_of(b) <> cols_of(b) Then Exit Function
    Set heads = CreateObject("Scripting.Dictionary")
    For k = b.c0 + 1 To b.c1: heads(s.txt(b.r0, k)) = 1: Next k
    For k = b.r0 + 1 To b.r1
        If Not heads.Exists(s.txt(k, b.c0)) Then Exit Function
    Next k
    same_heads = True
End Function

' Tables that touch: the header repeats itself, each has its own title and length, or
' the columns end at two different rows.
Private Sub side_by_side(ByRef s As Grid, ByRef whole As Box, ByRef out As BoxList)
    Dim b As Box, heading As String, n As Long, p As Long, i As Long, r As Long, c As Long
    Dim starts() As Long, t As Long, ends() As Long, foot() As Long, steps As Long, at As Long, ok As Boolean
    b = whole
    Call trim_table(s, b, heading)
    n = cols_of(b)
    For p = 2 To n \ 2
        If n Mod p = 0 Then
            ok = True
            For i = p To n - 1
                If s.txt(b.r0, b.c0 + i) <> s.txt(b.r0, b.c0 + i Mod p) Then ok = False: Exit For
            Next i
            If ok Then
                For i = 1 To p - 1
                    For c = 0 To i - 1
                        If s.txt(b.r0, b.c0 + i) = s.txt(b.r0, b.c0 + c) Then ok = False
                    Next c
                Next i
            End If
            If ok Then
                For i = 0 To n - 1 Step p
                    Call add_box(out, make_box(b.r0, b.c0 + i, b.r1, b.c0 + i + p - 1))
                Next i
                Exit Sub
            End If
        End If
    Next p

    If b.r1 > b.r0 Then
        ReDim starts(1 To n + 1)
        For c = b.c0 To b.c1
            If s.kind(b.r0, c) Then t = t + 1: starts(t) = c
        Next c
        If t >= 2 Then
            starts(t + 1) = b.c1 + 1
            ok = (starts(1) = b.c0)
            For i = 1 To t
                If starts(i + 1) - starts(i) < 2 Or s.kind(b.r0 + 1, starts(i)) = 0 Then ok = False
            Next i
            If ok And values_in_row(s, b.r0 + 1, b.c0, b.c1) > t + 1 Then
                ReDim ends(1 To t)
                ok = False
                For i = 1 To t
                    For r = b.r1 To b.r0 Step -1
                        If Not nothing_in(s.held, r, starts(i), r, starts(i + 1) - 1) Then Exit For
                    Next r
                    ends(i) = r
                    If ends(i) <> ends(1) Then ok = True
                Next i
                If ok Then
                    For i = 1 To t
                        Call add_box(out, make_box(b.r0, starts(i), ends(i), starts(i + 1) - 1))
                    Next i
                    Exit Sub
                End If
            End If
        End If
    End If

    ReDim foot(0 To n - 1)
    p = b.r1
    For i = 0 To n - 1
        For r = b.r1 To b.r0 + 1 Step -1
            If s.held(r, b.c0 + i) Then Exit For
        Next r
        foot(i) = r
        If r < p Then p = r
        If i > 0 Then If foot(i) <> foot(i - 1) Then steps = steps + 1: at = i
    Next i
    If steps = 1 And at >= 2 And at <= n - 2 And p > b.r0 + 1 Then
        If Abs(foot(0) - foot(n - 1)) >= 3 Then
            If value_share(s, make_box(b.r0, b.c0, foot(0), b.c0 + at - 1)) > 0.7 And _
               value_share(s, make_box(b.r0, b.c0 + at, foot(n - 1), b.c1)) > 0.7 Then
                Call add_box(out, make_box(b.r0, b.c0, foot(0), b.c0 + at - 1))
                Call add_box(out, make_box(b.r0, b.c0 + at, foot(n - 1), b.c1))
                Exit Sub
            End If
        End If
    End If
    Call add_box(out, whole)
End Sub

' The separate tables among the cells of a mask.
Private Sub find_tables(ByRef s As Grid, ByRef mask() As Byte, ByRef out As BoxList)
    Dim pieces As BoxList, parts As BoxList, none As BoxList, all_boxes As BoxList, i As Long, j As Long
    Call cut_box(mask, s.used, pieces)
    For i = 1 To pieces.n
        parts = none
        Call islands(mask, pieces.b(i), parts)
        For j = 1 To parts.n
            Call side_by_side(s, parts.b(j), all_boxes)
        Next j
    Next i
    Call stack_text(s, all_boxes, out)
End Sub

' Four or more pieces of one column with blank rows between, without headers of their
' own, are one text: lyrics, a long script.
Private Sub stack_text(ByRef s As Grid, ByRef list As BoxList, ByRef out As BoxList)
    Dim i As Long, j As Long, n As Long, t As Box, pile() As Long, whole() As Box, size() As Long, heads() As Long, piles As Long
    If list.n = 0 Then Exit Sub
    For i = 2 To list.n                     ' top to bottom, then left to right
        t = list.b(i)
        For j = i - 1 To 1 Step -1
            If list.b(j).r0 < t.r0 Or (list.b(j).r0 = t.r0 And list.b(j).c0 <= t.c0) Then Exit For
            list.b(j + 1) = list.b(j)
        Next j
        list.b(j + 1) = t
    Next i
    ReDim pile(1 To list.n): ReDim whole(1 To list.n): ReDim size(1 To list.n): ReDim heads(1 To list.n)
    For i = 1 To list.n
        For j = piles To 1 Step -1
            If least(whole(j).c1, list.b(i).c1) >= most(whole(j).c0, list.b(i).c0) _
               And most(whole(j).c1, list.b(i).c1) - least(whole(j).c0, list.b(i).c0) <= 2 _
               And list.b(i).r0 - whole(j).r1 > 1 And list.b(i).r0 - whole(j).r1 <= 4 Then Exit For
        Next j
        If j = 0 Then
            piles = piles + 1: j = piles: whole(j) = list.b(i)
        Else
            whole(j) = make_box(whole(j).r0, least(whole(j).c0, list.b(i).c0), list.b(i).r1, most(whole(j).c1, list.b(i).c1))
        End If
        pile(i) = j: size(j) = size(j) + 1
        If is_marked(s, list.b(i)) Then heads(j) = heads(j) + 1
        If is_short_table(s, list.b(i)) Then heads(j) = heads(j) + list.n
    Next i
    For j = 1 To piles
        If size(j) >= 4 And heads(j) < 0.5 * size(j) Then
            Call add_box(out, whole(j))
        Else
            For i = 1 To list.n
                If pile(i) = j Then Call add_box(out, list.b(i))
            Next i
        End If
    Next j
End Sub

' Three rows or more of short values in several columns: a table, not a verse.
Private Function is_short_table(ByRef s As Grid, ByRef b As Box) As Boolean
    Dim r As Long, c As Long, n As Long, letters As Long
    If cols_of(b) < 2 Or rows_of(b) < 3 Then Exit Function
    For c = b.c0 To b.c1
        For r = b.r0 To b.r1
            If s.kind(r, c) Then n = n + 1: letters = letters + Len(s.txt(r, c))
        Next r
    Next c
    is_short_table = n >= 0.6 * rows_of(b) * cols_of(b) And letters <= 14 * n
End Function

' === One sheet ================================================================

Private Sub scan_data_sheet(ByVal sheet As Long)
    Dim first As Long, i As Long
    first = block_count + 1
    Call find_maps(sheet)
    Call find_painted_maps(sheet, grids(sheet))
    Call find_sheet_tables(sheet, grids(sheet))
    For i = first To block_count
        If blocks(i).kind <> "Ignore" And is_example(grids(sheet), blocks(i)) Then blocks(i).kind = "Example"
    Next i
End Sub

' A filled block with few values is a picture, whatever the width of its columns.
Private Sub find_painted_maps(ByVal sheet As Long, ByRef s As Grid)
    Dim mask() As Byte, pieces As BoxList, i As Long, b As Box, n As Long
    mask = s.occ
    Call take_out(mask, s)
    Call cut_box(mask, s.used, pieces)
    For i = 1 To pieces.n
        b = pieces.b(i)
        If rows_of(b) >= 8 And cols_of(b) >= 5 And CDbl(rows_of(b)) * cols_of(b) < 40000 Then
            If fill_share(s, b) >= 0.9 Then
                If share(s.held, b) < 0.2 And fill_kinds(s, b, True, 3) >= 3 Then
                    If share(s.held, make_box(b.r0, b.c0, b.r0, b.c1)) < 1 And _
                       share(s.held, make_box(b.r0 + 1, b.c0, b.r0 + 1, b.c1)) < 1 And _
                       share(s.held, make_box(b.r0 + 2, b.c0, b.r0 + 2, b.c1)) < 1 Then
                        n = new_block(sheet, b, "Map")
                        Call use_up(s, b.r0, b.c0, b.r1, b.c1)
                    End If
                End If
            End If
        End If
    Next i
End Sub

Private Sub take_out(ByRef mask() As Byte, ByRef s As Grid)
    Dim r As Long, c As Long
    For c = s.used.c0 To s.used.c1
        For r = s.used.r0 To s.used.r1
            If s.gone(r, c) Then mask(r, c) = 0
        Next r
    Next c
End Sub

' Tables are cut from the cells with a value, plus blank cells with a fill unlike all
' their neighbours: those are the keys of a colour legend.
Private Sub find_sheet_tables(ByVal sheet As Long, ByRef s As Grid)
    Dim mask() As Byte, r As Long, c As Long, f As Long, list As BoxList, i As Long, n As Long
    mask = s.held
    For c = s.used.c0 To s.used.c1
        For r = s.used.r0 To s.used.r1
            f = s.fill(r, c)
            If f <> 0 And mask(r, c) = 0 Then
                If f <> s.fill(r + 1, c) And f <> s.fill(r - 1, c) And f <> s.fill(r, c + 1) And f <> s.fill(r, c - 1) Then mask(r, c) = 1
            End If
        Next r
    Next c
    Call take_out(mask, s)
    Call find_tables(s, mask, list)
    For i = 1 To list.n
        n = typed_block(sheet, s, list.b(i))
        With blocks(n)
            If .kind <> "Ignore" And cols_of(.area) = 1 Then
                If is_label_col(s, .area.c0, .area.r0, .area.r1) Then .kind = "Ignore"
            End If
        End With
    Next i
    Call join_heads(s, block_count - list.n + 1)
End Sub

' A table without a header, whose column names or row names stand one or two blank lines
' away: a strip above it on the same columns, or a block at its left on the same rows.
Private Sub join_heads(ByRef s As Grid, ByVal first As Long)
    Dim i As Long, j As Long, b As Box, h As Box, r As Long, c As Long, is_body As Boolean
    For i = first To block_count
        b = blocks(i).area
        If rows_of(b) >= 3 And cols_of(b) >= 2 And Not blocks(i).marked And blocks(i).skip = 0 Then
            is_body = rows_of(b) >= 3 And cols_of(b) >= 3 And number_share(s, b) >= 0.7
            For j = first To block_count
                If j <> i Then
                    h = blocks(j).area
                    If h.c0 = b.c0 And h.c1 = b.c1 And h.r1 < b.r0 - 1 And h.r1 >= b.r0 - 3 And rows_of(h) <= 2 Then
                        r = h.r0
                        If (is_body Or (row_stands_out(s, r, h) And Not row_stands_out(s, b.r0, b))) And all_different(s, r, h.c0, r, h.c1) Then
                            If number_share(s, make_box(r, h.c0, r, h.c1)) < 0.5 Or Not is_body Then
                                blocks(i).head_row = r
                                If rows_of(h) = 1 Then
                                    blocks(j).kind = ""
                                Else                    ' two names for every column: the second by the first
                                    blocks(j).heads_of = i: blocks(j).maybe = False
                                    blocks(j).kind = "Lookup": blocks(j).sideways = True: blocks(j).headed = False
                                End If
                            End If
                        End If
                    ElseIf is_body And h.c1 < b.c0 - 1 And h.c1 >= b.c0 - 3 And h.r1 = b.r1 And (h.r0 = b.r0 Or h.r0 = b.r0 - 1) And cols_of(h) <= 2 Then
                        If all_different(s, b.r0, h.c0, b.r1, h.c0) Then
                            If number_share(s, make_box(b.r0, h.c0, b.r1, h.c0)) < 0.5 Then
                                blocks(i).head_col = h.c0
                                If cols_of(h) = 1 Then blocks(j).kind = ""
                            End If
                        End If
                    End If
                End If
            Next j
            If blocks(i).headed And blocks(i).head_row = 0 Then blocks(i).head_col = 0
            If blocks(i).head_col > 0 Or blocks(i).head_row > 0 Then
                blocks(i).headed = False: blocks(i).maybe = False
                blocks(i).kind = IIf(blocks(i).head_col > 0, "Cross-tab", "Record table")
            End If
        End If
    Next i
End Sub

Private Function is_map_kind(ByVal kind As String) As Boolean
    is_map_kind = Left$(kind, 3) = "Map"
End Function

Private Function number_share(ByRef s As Grid, ByRef b As Box) As Double
    Dim r As Long, c As Long, n As Long
    For c = b.c0 To b.c1
        For r = b.r0 To b.r1
            If s.kind(r, c) = 2 Then n = n + 1
        Next r
    Next c
    number_share = n / (CDbl(rows_of(b)) * cols_of(b))
End Function

Private Function is_example(ByRef s As Grid, ByRef x As Block) As Boolean
    Dim text As String
    text = " " & LCase$(s.title & " " & x.heading) & " "
    If InStr(text, "example") > 0 Or InStr(text, "exaple") > 0 Or InStr(text, " guide ") > 0 _
       Or InStr(text, "visualisation") > 0 Or InStr(text, "visualization") > 0 Then
        ' "Layout and Examples": what stands at the left is the layout
        is_example = Not (x.area.c0 <= 3 And InStr(LCase$(s.title), "and") > 0)
    End If
End Function

' The Case sheet: everything but the level tables and the prose. Only tables with a
' marked header count, because most of what stands here is worked examples.
Private Sub scan_case_sheet(ByVal sheet As Long)
    Dim first As Long, i As Long, j As Long, list As BoxList, lone() As Byte
    first = block_count + 1
    Call case_tables(sheet, grids(sheet), lone, list)
    For i = 1 To list.n
        Call one_case_table(sheet, grids(sheet), list.b(i), lone)
    Next i
    Call join_heads(grids(sheet), first)
    For i = first To block_count            ' without a marked header: only solid tables above Level 1
        If blocks(i).maybe Then
            If blocks(i).level <> -1 Or Not is_short_table(grids(sheet), blocks(i).area) Or blocks(i).kind = "Ignore" Then blocks(i).kind = ""
        End If
    Next i
    For i = first To block_count            ' a table that took in its labels replaces what it covers
        If blocks(i).labels > 0 Then
            For j = first To block_count
                If j <> i And blocks(j).labels = 0 And Len(blocks(j).kind) > 0 Then
                    If overlap(blocks(i).area, blocks(j).area) Then blocks(j).kind = ""
                End If
            Next j
        End If
    Next i
End Sub

Private Sub case_tables(ByVal sheet As Long, ByRef s As Grid, ByRef lone() As Byte, ByRef list As BoxList)
    Dim mask() As Byte, r As Long, c As Long, n As Long, w As Long, h As Long, y As Long, x As Long
    Dim prose As Boolean, taken() As Box, level_count As Long, inside As Boolean
    ReDim mask(0 To s.used.r1 + 2, 0 To s.used.c1 + 2)
    ReDim lone(0 To s.used.r1 + 2, 0 To s.used.c1 + 2)
    ReDim taken(1 To number_of_levels + 1)
    For n = 1 To number_of_levels               ' the level tables on this sheet
        If level_sheet_name(n) = s.title Then
            level_count = level_count + 1
            taken(level_count) = level_box(n)
        End If
    Next n
    For c = s.used.c0 To s.used.c1
        For r = s.used.r0 To s.used.r1
            If s.kind(r, c) Then
                inside = False
                For n = 1 To level_count
                    If r >= taken(n).r0 And r <= taken(n).r1 And c >= taken(n).c0 And c <= taken(n).c1 Then inside = True: Exit For
                Next n
                If Not inside Then
                    w = most(s.across(r, c), 1): h = most(s.down(r, c), 1)
                    prose = w >= 3 And Len(s.txt(r, c)) > 12 And InStr(s.txt(r, c), " ") > 0
                    If Not prose Then
                        prose = s.held(r, least(c + w, s.used.c1 + 1)) = 0 And s.held(r, c - 1) = 0
                    End If
                    If prose Then
                        lone(r, c) = least(w, 200)
                    Else
                        For x = c To least(c + w - 1, s.used.c1)
                            For y = r To least(r + h - 1, s.used.r1): mask(y, x) = 1: Next y
                        Next x
                    End If
                End If
            End If
        Next r
    Next c
    Call find_tables(s, mask, list)
End Sub

Private Sub one_case_table(ByVal sheet As Long, ByRef s As Grid, ByRef area As Box, ByRef lone() As Byte)
    Dim b As Box, c As Long, more As Boolean, n As Long, text As String, level As Long, away As Long, r As Long, ok As Boolean
    b = area
    Do                                      ' a last row with one value
        more = False
        For c = b.c0 To b.c1
            If lone(b.r1 + 1, c) > 0 And lone(b.r1 + 1, c) < 3 And c + lone(b.r1 + 1, c) - 1 <= b.c1 Then more = True
        Next c
        If more Then b.r1 = b.r1 + 1
    Loop While more
    n = typed_block(sheet, s, b)
    b = blocks(n).area
    ok = cols_of(b) >= 2 And blocks(n).kind <> "Map"
    blocks(n).maybe = Not blocks(n).marked Or rows_of(b) < 2 Or blocks(n).kind = "Ignore" Or (rows_of(b) = 2 And cols_of(b) < 4)
    text = LCase$(row_text(s, b.r0, b.c0, b.c1))
    If InStr(text, "level code") > 0 Or (InStr(text, "point") > 0 And InStr(text, "answer") > 0) Then ok = False
    ' The title and the score fill the top of the Case sheet, and the first rows of a level's own sheet
    If b.r0 < IIf(s.title = case_worksheet.name, CASE_TITLE_ROWS, LEVEL_TITLE_ROWS) + 1 Then ok = False
    level = level_at(s.title, b.r0)
    If level = -1 Then If lists_levels(s, b) Then ok = False
    If level = 0 Then ok = False            ' below the last level
    If Not ok Then block_count = n - 1: Exit Sub
    blocks(n).level = level
    If InStr(LCase$(blocks(n).heading), "example") > 0 Or InStr(LCase$(blocks(n).heading), "exaple") > 0 Then blocks(n).kind = "Example"

    ' Row labels one or two columns to the left
    For away = 1 To 2
        c = b.c0 - away
        If rows_of(b) > 2 And c > 2 Then
            ok = s.kind(b.r0, c) = 0 And all_different(s, b.r0 + 1, c, b.r1, c)
            For r = b.r0 + 1 To b.r1
                If Not s.txt(r, c) Like "*[!0-9.,-]*" Then ok = False
                If away = 2 Then If s.kind(r, c + 1) Then ok = False
            Next r
            If away = 2 Then If s.kind(b.r0, c + 1) Then ok = False
            If ok Then
                blocks(n).labels = away
                blocks(n).area.c0 = c
                blocks(n).kind = "Cross-tab"
                Exit For
            End If
        End If
    Next away
End Sub

' A table of contents: Level 1, Level 2, Level 3 (or Mission 1, Mission 2) down one of
' its first columns, or the difficulty and the points of each level. With the levels on
' sheets of their own it is the score table, which names those sheets down a column.
Private Function lists_levels(ByRef s As Grid, ByRef b As Box) As Boolean
    Dim r As Long, c As Long, n As Long, sheets As Long, text As String
    text = LCase$(row_text(s, b.r0, b.c0, b.c1))
    If InStr(text, "difficult") > 0 And InStr(text, "point") > 0 Then lists_levels = True: Exit Function
    For c = b.c0 To least(b.c0 + 1, b.c1)
        n = 0: sheets = 0
        For r = b.r0 To b.r1
            If s.txt(r, c) Like "[A-Za-z]*[a-z] " & n + 1 Then n = n + 1
            If split_case And Len(s.txt(r, c)) > 0 And s.txt(r, c) <> s.title Then
                If is_question_sheet(s.txt(r, c)) Then sheets = sheets + 1
            End If
        Next r
        If n >= 3 And n >= number_of_levels - 1 Then lists_levels = True: Exit Function
        If sheets >= 3 And sheets >= number_of_levels - 1 Then lists_levels = True: Exit Function
    Next c
End Function

' === Collections ==============================================================

' The same map on several sheets, and three or more tables with one header, one place
' or one shape, are a collection.
Private Sub group_blocks()
    Dim groups As Object, key As Variant, i As Long, last As Long, n As Long, parts As Variant, ok As Boolean
    Dim sheets As Object, whole As Long, seen As Boolean, spot As Box
    Set groups = CreateObject("Scripting.Dictionary")
    last = block_count
    For i = 1 To last
        With blocks(i)
            If .part_of = 0 And .level = 0 And Not grids(.sheet).on_case Then
                Select Case .kind
                    Case "Map"
                        Call add_to(groups, "M|" & box_key(.area) & "|" & Round(fill_share(grids(.sheet), .area)), i)
                    Case "Map collection"
                        Call add_to(groups, "M|" & box_key(.area) & "|x" & .count, i)
                    Case "Record table", "Lookup", "Cross-tab"
                        If .headed And .marked Then
                            Call add_to(groups, "T|" & header_key(grids(.sheet), .area), i)
                        Else
                            Call add_to(groups, "T|" & cols_of(.area) & "|" & .area.c0 & "|" & .area.r0, i)
                        End If
                        Call add_to(groups, "S|" & .sheet & "|" & .area.c0 & "|" & rows_of(.area), i)
                    Case "Text", "List"
                        Call add_to(groups, "T|" & .kind & "|" & .area.c0 & "|" & .area.r0, i)
                End Select
            End If
        End With
    Next i
    For Each key In groups.Keys
        parts = Split(groups(key), ",")
        Set sheets = CreateObject("Scripting.Dictionary")
        seen = False
        For i = 0 To UBound(parts)
            n = CLng(parts(i))
            sheets(blocks(n).sheet) = 1
            If blocks(n).part_of <> 0 Then seen = True
        Next i
        If Left$(key, 1) = "M" Then ok = sheets.count >= 2 Else ok = UBound(parts) >= 2
        If ok And Not seen Then
            n = CLng(parts(0))
            spot = blocks(n).area
            whole = new_block(blocks(n).sheet, spot, IIf(Left$(key, 1) = "M", "Map collection", "Table collection"))
            blocks(whole).one_each = (sheets.count = UBound(parts) + 1)
            For i = 0 To UBound(parts)
                Call add_member(whole, CLng(parts(i)))
            Next i
        End If
    Next key
    For whole = last + 1 To block_count
        If blocks(whole).kind = "Table collection" Then
            Call no_names_in_data(whole)
        End If
    Next whole
    For i = 1 To 2                          ' what one collection takes out of a block is free for the next
        For whole = last + 1 To block_count
            If blocks(whole).kind = "Table collection" And blocks(whole).one_each And blocks(whole).count >= 3 Then Call add_missing(whole)
        Next whole
    Next i
    Call join_runs(last)
    Call drop_copies(last)
    Call find_single_values
    For whole = last + 1 To block_count     ' the range shown is what the first sheet holds
        For i = 2 To blocks(whole).count
            n = blocks(whole).members(i)
            If blocks(n).sheet = blocks(whole).sheet Then blocks(whole).area = around(blocks(whole).area, blocks(n).area)
        Next i
    Next whole
End Sub

' The "headers" of one table are values in the next: they are data. When such tables are
' much wider than tall, the records stand side by side.
Private Sub no_names_in_data(ByVal whole As Long)
    Dim k As Long, c As Long, r As Long, n As Long, known As Object, moved As Long, total As Long, wide As Boolean, b As Box, spot As Object
    wide = True
    For k = 1 To blocks(whole).count
        n = blocks(whole).members(k)
        If Not blocks(n).headed Or blocks(n).skip > 0 Or blocks(n).kind = "List" Or blocks(n).kind = "Text" Then Exit Sub
    Next k
    Set known = CreateObject("Scripting.Dictionary"): Set spot = CreateObject("Scripting.Dictionary")
    For k = 1 To blocks(whole).count
        n = blocks(whole).members(k): b = blocks(n).area
        If cols_of(b) < 3 * rows_of(b) Then wide = False
        If k > 1 Then
            For c = b.c0 To b.c1
                If grids(blocks(n).sheet).kind(b.r0, c) Then
                    total = total + 1
                    If known.Exists(grids(blocks(n).sheet).txt(b.r0, c)) Then
                        If Not spot.Exists(c - b.c0 & vbTab & grids(blocks(n).sheet).txt(b.r0, c)) Then moved = moved + 1
                    End If
                End If
            Next c
        End If
        For c = b.c0 To b.c1
            For r = b.r0 To b.r1
                If grids(blocks(n).sheet).kind(r, c) Then known(grids(blocks(n).sheet).txt(r, c)) = 1
            Next r
            spot(c - b.c0 & vbTab & grids(blocks(n).sheet).txt(b.r0, c)) = 1
        Next c
    Next k
    If total = 0 Or moved < 0.4 * total Then Exit Sub
    For k = 1 To blocks(whole).count
        With blocks(blocks(whole).members(k))
            .headed = False: .marked = False: .kind = "Record table"
            If wide Then .sideways = True
        End With
    Next k
End Sub

' Sheets where the table stands in the same place but touches something else or has an
' empty last column: they belong to the collection too.
Private Sub add_missing(ByVal whole As Long)
    Dim have As Object, i As Long, k As Long, n As Long, b As Box, u As Box, sheet As Long, r As Long, c As Long, members As Long
    Dim same As Long, columns As Long, ok As Boolean, plain As Boolean, rest As Box, added As Long
    Set have = CreateObject("Scripting.Dictionary")
    members = blocks(whole).count
    n = blocks(whole).members(1): b = blocks(n).area
    plain = blocks(n).kind <> "List" And blocks(n).kind <> "Text"
    For k = 1 To members
        With blocks(blocks(whole).members(k))
            If .area.r0 <> b.r0 Or .area.c0 <> b.c0 Or .head_row + .head_col + .skip > 0 Or .sideways Then Exit Sub
            If .area.c1 > b.c1 Then b.c1 = .area.c1
            have(.sheet) = 1
        End With
    Next k
    For sheet = 1 To grid_count
        If Not have.Exists(sheet) And Not grids(sheet).on_case Then
            u = b: u.r1 = b.r0 - 1
            With grids(sheet)
                If b.c1 <= .used.c1 + 2 And b.r0 <= .used.r1 Then
                    For r = b.r0 To .used.r1
                        If nothing_in(.held, r, b.c0, r, least(b.c1, .used.c1 + 2)) Then Exit For
                        u.r1 = r
                    Next r
                End If
            End With
            ok = rows_of(u) >= 2
            If ok Then ok = nothing_in(grids(sheet).held, b.r0 - 1, b.c0, b.r0 - 1, b.c1) And nothing_loose(sheet, u.r0, b.c0 - 1, u.r1)
            If ok Then
                same = 0: columns = 0
                For c = b.c0 To b.c1
                    k = usual_kind(grids(blocks(n).sheet), c, blocks(n).area)
                    If k > 0 And usual_kind(grids(sheet), c, u) > 0 Then
                        columns = columns + 1
                        If usual_kind(grids(sheet), c, u) = k Then same = same + 1
                    End If
                Next c
                ok = same >= 0.7 * columns And columns >= least(2, cols_of(b))
                If ok And blocks(n).headed Then ok = header_key(grids(sheet), u) = header_key(grids(blocks(n).sheet), b)
            End If
            If ok Then                                  ' whatever was found there makes way
                For i = 1 To block_count
                    If blocks(i).sheet = sheet And blocks(i).count = 0 And Len(blocks(i).kind) > 0 Then
                        If overlap(blocks(i).area, u) And (blocks(i).part_of > 0 Or is_map_kind(blocks(i).kind)) Then ok = False: Exit For
                    End If
                Next i
            End If
            If ok Then
                For i = 1 To block_count
                    If blocks(i).sheet = sheet And blocks(i).count = 0 And Len(blocks(i).kind) > 0 Then
                        If overlap(blocks(i).area, u) Then
                            blocks(i).kind = ""
                            rest = blocks(i).area
                            If rest.c1 > b.c1 And rest.c0 = b.c0 Then    ' it was joined to a table at its right
                                rest.c0 = b.c1 + 1
                                Call tighten(grids(sheet).held, rest)
                                k = typed_block(sheet, grids(sheet), rest)
                            End If
                        End If
                    End If
                Next i
                k = new_block(sheet, u, blocks(n).kind)
                blocks(k).headed = blocks(n).headed: blocks(k).marked = blocks(n).marked
                Call add_member(whole, k)
                added = added + 1
            End If
        End If
    Next sheet
    If added = 0 Then Exit Sub
    If plain And Not blocks(n).headed Then              ' one width for all
        For k = 1 To blocks(whole).count: blocks(blocks(whole).members(k)).area.c1 = b.c1: Next k
    End If
    Call sort_members(whole)
End Sub

' Nothing in these cells but what is part of a collection already.
Private Function nothing_loose(ByVal sheet As Long, ByVal r0 As Long, ByVal c As Long, ByVal r1 As Long) As Boolean
    Dim r As Long, i As Long, ok As Boolean
    For r = r0 To r1
        If grids(sheet).held(r, c) Then
            ok = False
            For i = 1 To block_count
                If blocks(i).sheet = sheet And blocks(i).part_of > 0 And blocks(i).count = 0 Then
                    If r >= blocks(i).area.r0 And r <= blocks(i).area.r1 And c >= blocks(i).area.c0 And c <= blocks(i).area.c1 Then ok = True: Exit For
                End If
            Next i
            If Not ok Then Exit Function
        End If
    Next r
    nothing_loose = True
End Function

Private Function usual_kind(ByRef s As Grid, ByVal c As Long, ByRef b As Box) As Long
    Dim r As Long, words As Long, numbers As Long
    If c > s.used.c1 Then Exit Function
    For r = b.r0 To b.r1
        If s.kind(r, c) = 1 Then words = words + 1
        If s.kind(r, c) = 2 Then numbers = numbers + 1
    Next r
    If words + numbers = 0 Then Exit Function
    usual_kind = IIf(numbers > words, 2, 1)
End Function

' Members in the order of the sheets.
Private Sub sort_members(ByVal whole As Long)
    Dim k As Long, j As Long, hold As Long
    With blocks(whole)
        blocks(.members(1)).lead = 0
        For k = 2 To .count
            hold = .members(k)
            For j = k - 1 To 1 Step -1
                If blocks(.members(j)).sheet <= blocks(hold).sheet Then Exit For
                .members(j + 1) = .members(j)
            Next j
            .members(j + 1) = hold
        Next k
        blocks(.members(1)).lead = whole
        .sheet = blocks(.members(1)).sheet
        .area = blocks(.members(1)).area
    End With
End Sub

' On sheets of one layout, a cell with the same label on every sheet and not the same
' value: Rooms available, 25 on one sheet and 8 on the next.
Private Sub find_single_values()
    Dim i As Long, k As Long, best As Long, r As Long, c As Long, side As Long, n As Long, sheet As Long, first As Long
    Dim label As String, text As String, seen As Object, ok As Boolean, whole As Long, found As Long, last As Long, area As Box
    last = block_count
    For i = 1 To last
        If (blocks(i).kind = "Table collection" Or blocks(i).kind = "Map collection") And blocks(i).one_each And blocks(i).count >= 3 Then
            If best = 0 Then
                best = i
            ElseIf blocks(i).count > blocks(best).count Then
                best = i
            End If
        End If
    Next i
    If best = 0 Then Exit Sub
    first = blocks(blocks(best).members(1)).sheet
    For r = 1 To least(20, grids(first).used.r1)
        For c = 1 To least(12, grids(first).used.c1)
            For side = 1 To 2                           ' the label at the left, or above
                ok = grids(first).kind(r, c) > 0 And found < 4
                If ok Then ok = is_name_cell(grids(first), r, c, side, label)
                If ok Then
                    Set seen = CreateObject("Scripting.Dictionary")
                    For k = 1 To blocks(best).count
                        sheet = blocks(blocks(best).members(k)).sheet
                        If r > grids(sheet).used.r1 Or c > grids(sheet).used.c1 Then ok = False: Exit For
                        If grids(sheet).kind(r, c) = 0 Then ok = False: Exit For
                        If Not is_name_cell(grids(sheet), r, c, side, text) Then ok = False: Exit For
                        If text <> label Or in_loaded_block(sheet, r, c) Then ok = False: Exit For
                        seen(grids(sheet).txt(r, c)) = 1
                    Next k
                    If ok And seen.count >= 2 Then
                        found = found + 1
                        area = make_box(r, c, r, c)
                        whole = new_block(first, area, "Value collection")
                        blocks(whole).heading = label
                        blocks(whole).one_each = True
                        For k = 1 To blocks(best).count
                            n = new_block(blocks(blocks(best).members(k)).sheet, area, "Value")
                            Call add_member(whole, n)
                        Next k
                        Exit For
                    End If
                End If
            Next side
        Next c
    Next r
End Sub

Private Function is_name_cell(ByRef s As Grid, ByVal r As Long, ByVal c As Long, ByVal side As Long, ByRef label As String) As Boolean
    Dim y As Long, x As Long
    y = r - IIf(side = 2, 1, 0): x = c - IIf(side = 1, 1, 0)
    label = ""
    If y < 1 Or x < 1 Then Exit Function
    If s.kind(y, x) <> 1 Then Exit Function
    If side = 2 And c + 1 <= s.used.c1 Then If s.kind(r, c + 1) > 0 Or s.kind(y, x + 1) > 0 Then Exit Function    ' a table
    If side = 2 Then If s.kind(r + 1, c) > 0 Then Exit Function
    If Len(s.txt(y, x)) > 40 Or Len(s.txt(r, c)) > 60 Then Exit Function
    If Not s.txt(y, x) Like "*[A-Za-z]*" Then Exit Function
    label = s.txt(y, x)
    is_name_cell = True
End Function

Private Function in_loaded_block(ByVal sheet As Long, ByVal r As Long, ByVal c As Long) As Boolean
    Dim i As Long
    For i = 1 To block_count
        If blocks(i).sheet = sheet And blocks(i).count = 0 And Len(blocks(i).kind) > 0 And blocks(i).kind <> "Ignore" Then
            With blocks(i).area
                If r >= .r0 And r <= .r1 And c >= .c0 And c <= .c1 Then in_loaded_block = True: Exit Function
            End With
        End If
    Next i
End Function

Private Sub add_to(ByVal groups As Object, ByVal key As String, ByVal i As Long)
    If groups.Exists(key) Then groups(key) = groups(key) & "," & i Else groups(key) = CStr(i)
End Sub

Private Function box_key(ByRef b As Box) As String
    box_key = b.r0 & ":" & b.c0 & ":" & b.r1 & ":" & b.c1
End Function

Private Function header_key(ByRef s As Grid, ByRef b As Box) As String
    Dim c As Long
    For c = b.c0 To b.c1: header_key = header_key & LCase$(s.txt(b.r0, c)) & vbTab: Next c
End Function

' Three or more collections on the same sheets and columns are one table per sheet that
' blank rows or section titles had cut into pieces.
Private Sub join_runs(ByVal last As Long)
    Dim groups As Object, key As Variant, i As Long, k As Long, j As Long, n As Long, whole As Long, parts As Variant
    Dim members As Long, b As Box, r As Long, top As Long, sheet As Long
    Set groups = CreateObject("Scripting.Dictionary")
    For i = last + 1 To block_count
        If blocks(i).kind = "Table collection" And blocks(i).one_each Then
            key = ""
            For k = 1 To blocks(i).count: key = key & blocks(blocks(i).members(k)).sheet & ",": Next k
            n = blocks(i).members(1)
            Call add_to(groups, key & blocks(n).area.c0 & ":" & blocks(n).area.c1, i)
        End If
    Next i
    For Each key In groups.Keys
        parts = Split(groups(key), ",")
        If UBound(parts) >= 2 Then
            whole = CLng(parts(0))
            members = blocks(whole).count
            For k = 1 To members
                n = blocks(whole).members(k)
                b = blocks(n).area: sheet = blocks(n).sheet
                For j = 1 To UBound(parts)
                    i = blocks(CLng(parts(j))).members(k)
                    b.r0 = least(b.r0, blocks(i).area.r0): b.r1 = most(b.r1, blocks(i).area.r1)
                    blocks(i).part_of = whole: blocks(i).lead = 0
                Next j
                top = b.r0
                For r = top - 1 To most(1, top - 5) Step -1
                    If values_in_row(grids(sheet), r, b.c0, b.c1) = cols_of(b) Then
                        b.r0 = r
                        If row_stands_out(grids(sheet), r, b) Then Exit For
                    End If
                Next r
                blocks(n).area = b
                blocks(n).kind = "Record table"
                blocks(n).headed = header_ok(grids(sheet), b)
                blocks(n).loose_rows = True
            Next k
            blocks(whole).area = blocks(blocks(whole).members(1)).area
            For j = 1 To UBound(parts): blocks(CLng(parts(j))).kind = "": Next j
        End If
    Next key
End Sub

' A table repeated word for word on several sheets is kept once.
Private Sub drop_copies(ByVal last As Long)
    Dim i As Long, k As Long, a As Long, b As Long, same As Boolean
    For i = last + 1 To block_count
        If blocks(i).kind = "Table collection" Then
            same = True
            a = blocks(i).members(1)
            For k = 2 To blocks(i).count
                b = blocks(i).members(k)
                If Not same_content(grids(blocks(a).sheet), blocks(a).area, grids(blocks(b).sheet), blocks(b).area) Then same = False: Exit For
            Next k
            If same Then
                blocks(a).part_of = 0: blocks(a).lead = 0
                blocks(a).note = "the same on " & blocks(i).count & " sheets"
                blocks(i).kind = ""
            End If
        End If
    Next i
End Sub

Private Function same_content(ByRef s As Grid, ByRef a As Box, ByRef t As Grid, ByRef b As Box) As Boolean
    Dim r As Long, c As Long
    If rows_of(a) <> rows_of(b) Or cols_of(a) <> cols_of(b) Then Exit Function
    For c = 0 To a.c1 - a.c0
        For r = 0 To a.r1 - a.r0
            If s.txt(a.r0 + r, a.c0 + c) <> t.txt(b.r0 + r, b.c0 + c) Then Exit Function
        Next r
    Next c
    same_content = True
End Function
