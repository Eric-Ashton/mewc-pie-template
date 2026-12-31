Attribute VB_Name = "colour_maps"
'==============================================================================
' colour_maps  -  makes the fills of a map readable, because xl() reads only values.
'
'   make_colour_copies  Copies the sheet of every map whose fills mean something to
'                       "<sheet> fills" and writes the meaning of each fill there. The
'                       map itself is always read from its own sheet, so it holds what
'                       is typed in the cells and nothing else.
'   copy_of             The sheet that the fills of a map are loaded from.
'   name_legends        Calls the table that explains a map <map>_legend.
'   input_fills         The same for the fills of a level's inputs on the Case sheet.
'   legend_rows         The colour legend for the _blocks sheet.
'
' The meaning comes from a colour key on a sheet of the case. A fill without one is
' written as its hex code, such as #156082. The rules are in REQUIREMENTS.md, "Colours".
'==============================================================================
Option Explicit
Option Private Module

Public Const FILLS_COPY As Long = 2

Private Const FEW_VALUES As Double = 0.05       ' a map with fewer values than this is all colour
Private Const MOST_SHEETS As Long = 12          ' more fill copies than this only crowd the tabs
Private Const MOST_SHOWN As Long = 20000        ' cells under conditional formatting, read one by one
Private Const LONGEST_WORD As Long = 40
Private Const MOST_LISTED As Long = 40          ' fills per map in the legend on _blocks

' A colour key: touching cells in a column or a row that each have another fill
Private Type ColourKey
    sheet As Long
    at As String
    r0 As Long                  ' its first cell
    c0 As Long
    used_by As Long             ' the map whose fills it named
    n As Long
    fills() As Long
    words() As String           ' "" where the key says nothing, or the same thing twice
    numeric() As Boolean
    clear_word As String        ' what cells without a fill mean, if the key says so
End Type

Private keys() As ColourKey
Private key_count As Long
Private mapped() As Boolean     ' cells that are part of a map, on the sheet being searched
Private legends As Collection   ' rows for the _blocks sheet

' === All maps =================================================================

Public Sub make_colour_copies()
    Dim k As Long, i As Long, parts() As Long, n As Long
    On Error GoTo ErrorHandler
    Set legends = New Collection
    key_count = 0: ReDim keys(1 To 16)
    For k = 1 To shown_count()
        i = shown_block(k)
        If is_loaded(blocks(i)) And is_map(blocks(i)) Then
            n = 0
            Call list_parts(i, parts, n)
            Call read_shown_fills(parts, n)
        End If
    Next k
    For k = 1 To grid_count
        Call find_keys(k)
    Next k
    For k = 1 To shown_count()
        i = shown_block(k)
        If is_loaded(blocks(i)) And is_map(blocks(i)) Then
            On Error GoTo OneMap
            n = 0
            Call list_parts(i, parts, n)
            blocks(i).copied = copy_needed(i, parts, n)
            If blocks(i).copied > 0 Then Call copy_map(i, parts, n)
        End If
NextMap:
        On Error GoTo ErrorHandler
    Next k
    For k = 1 To shown_count()
        i = shown_block(k)
        If blocks(i).colour_key And is_loaded(blocks(i)) Then Call write_key_codes(i)
    Next k
    Exit Sub
OneMap:
    blocks(i).copied = 0
    blocks(i).note = "its colours could not be copied"
    Call LogError(Err.Number, blocks(i).name & ": " & Err.Description, "make_colour_copies")
    Resume NextMap
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "make_colour_copies")
End Sub

' 0 when the fills add nothing to the values, otherwise the kind of copy.
Private Function copy_needed(ByVal i As Long, ByRef parts() As Long, ByVal n As Long) As Long
    Dim fill_of As Object, value_of As Object, sheets As Object
    Dim p As Long, r As Long, c As Long, f As Long, text As String, values As Long, cells As Double, one_to_one As Boolean
    Set fill_of = CreateObject("Scripting.Dictionary")
    Set value_of = CreateObject("Scripting.Dictionary")
    Set sheets = CreateObject("Scripting.Dictionary")
    one_to_one = True
    For p = 1 To n
        With blocks(parts(p))
            sheets(.sheet) = 1
            cells = cells + CDbl(rows_of(.area)) * cols_of(.area)
            For c = .area.c0 To .area.c1
                For r = .area.r0 To .area.r1
                    f = grids(.sheet).fill(r, c)
                    text = grids(.sheet).txt(r, c)
                    If Len(text) > 0 Then values = values + 1
                    If Not value_of.Exists(f) Then
                        value_of(f) = text
                    ElseIf one_to_one Then
                        If value_of(f) <> text Then one_to_one = False
                    End If
                    If one_to_one Then
                        If Not fill_of.Exists(text) Then
                            fill_of(text) = f
                        ElseIf fill_of(text) <> f Then
                            one_to_one = False
                        End If
                    End If
                Next r
            Next c
        End With
    Next p
    If value_of.count < 2 Then                          ' one fill everywhere, or none
        If values = 0 Then blocks(i).note = "the map is empty"
    ElseIf Not one_to_one Then                          ' the fills say more than the values do
        If sheets.count > MOST_SHEETS And values >= FEW_VALUES * cells Then
            blocks(i).note = "its fills are not loaded, because that takes " & sheets.count & " more sheets"
        Else
            copy_needed = FILLS_COPY
            blocks(i).no_values = (values = 0)
        End If
    End If
End Function

' Conditional formatting counts too, but only DisplayFormat knows it, cell by cell.
' Colour scales, data bars and icons only repeat the value, so they are left out.
Private Sub read_shown_fills(ByRef parts() As Long, ByVal n As Long)
    Dim p As Long, k As Long, f As Long, total As Long, sheet As Long
    Dim ws As Worksheet, area As Range, shown As Range, cell As Range
    On Error GoTo ErrorHandler
    For p = 1 To n
        sheet = blocks(parts(p)).sheet
        Set ws = attempt_workbook.Worksheets(grids(sheet).title)
        If ws.Cells.FormatConditions.count > 0 Then
            Set area = map_area(ws, blocks(parts(p)).area)
            Set shown = Nothing
            For k = 1 To ws.Cells.FormatConditions.count
                Set cell = Nothing
                Select Case ws.Cells.FormatConditions(k).Type
                    Case xlColorScale, xlDatabar, xlIconSets
                    Case Else: Set cell = Application.Intersect(area, ws.Cells.FormatConditions(k).AppliesTo)
                End Select
                If Not cell Is Nothing Then
                    If shown Is Nothing Then Set shown = cell Else Set shown = Application.Union(shown, cell)
                End If
            Next k
            If Not shown Is Nothing Then
                total = total + shown.Cells.count
                If total > MOST_SHOWN Then Err.Raise vbObjectError + 541, , "Too many cells with conditional formatting on " & ws.name & "."
                For Each cell In shown.Cells
                    f = 0
                    With cell.DisplayFormat.Interior
                        If .Pattern <> xlNone And .Color <> vbWhite Then f = fill_number(.Color)
                    End With
                    grids(sheet).fill(cell.Row, cell.Column) = f
                Next cell
            End If
        End If
    Next p
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "read_shown_fills")
End Sub

' Excel keeps a colour as BGR; grids() keeps it as RRGGBB + 1.
Private Function fill_number(ByVal colour As Long) As Long
    fill_number = (colour And 255) * 65536 + ((colour \ 256) And 255) * 256 + (colour \ 65536) + 1
End Function

Private Function hex_code(ByVal fill As Long) As String
    hex_code = "#" & Right$("00000" & Hex$(fill - 1), 6)
End Function

Private Function map_area(ByVal ws As Worksheet, ByRef b As Box) As Range
    Set map_area = ws.Range(ws.Cells(b.r0, b.c0), ws.Cells(b.r1, b.c1))
End Function

' === Colour keys ==============================================================

Private Sub find_keys(ByVal sheet As Long)
    Dim i As Long, r As Long, c As Long, q As Long, b As Box
    With grids(sheet)
        ReDim mapped(0 To UBound(.fill, 1), 0 To UBound(.fill, 2))
        For i = 1 To block_count
            If blocks(i).sheet = sheet And blocks(i).count = 0 And (blocks(i).kind = "Map" Or in_map_collection(i)) Then
                b = blocks(i).area
                For c = b.c0 To b.c1
                    For r = b.r0 To b.r1: mapped(r, c) = True: Next r
                Next c
            End If
        Next i
        For c = .used.c0 To .used.c1                    ' down the columns
            r = .used.r0
            Do While r <= .used.r1
                If is_key_cell(sheet, r, c) Then
                    q = r
                    Do
                        If is_key_cell(sheet, q + 1, c) Then
                            q = q + 1
                        ElseIf is_clear_key(sheet, q + 1, c) And is_key_cell(sheet, q + 2, c) Then
                            q = q + 2
                        Else
                            Exit Do
                        End If
                    Loop
                    If q > r Then Call add_key(sheet, r, c, q, c)
                    r = q
                End If
                r = r + 1
            Loop
        Next c
        For r = .used.r0 To .used.r1                    ' along the rows, with the meaning in the cells
            c = .used.c0
            Do While c <= .used.c1
                If is_key_cell(sheet, r, c) And .kind(r, c) = 1 Then
                    q = c
                    Do While is_key_cell(sheet, r, q + 1)
                        If .kind(r, q + 1) <> 1 Then Exit Do
                        q = q + 1
                    Loop
                    If q > c Then Call add_key(sheet, r, c, r, q)
                    c = q
                End If
                c = c + 1
            Loop
        Next r
    End With
End Sub

Private Function in_map_collection(ByVal i As Long) As Boolean
    Do While blocks(i).part_of > 0
        i = blocks(i).part_of
        If blocks(i).kind = "Map collection" Then in_map_collection = True: Exit Function
    Loop
End Function

Private Function is_key_cell(ByVal sheet As Long, ByVal r As Long, ByVal c As Long) As Boolean
    With grids(sheet)
        If r <= .used.r1 And c <= .used.c1 Then If .fill(r, c) <> 0 Then is_key_cell = Not mapped(r, c)
    End With
End Function

' A cell without a fill, with something in it or beside it: "White", or [ ] Austria.
Private Function is_clear_key(ByVal sheet As Long, ByVal r As Long, ByVal c As Long) As Boolean
    Dim k As Long, rr As Long, cc As Long
    If r > grids(sheet).used.r1 Then Exit Function
    If grids(sheet).fill(r, c) <> 0 Or mapped(r, c) Then Exit Function
    For k = -1 To 1
        If kind_at(sheet, r, c + k, rr, cc) > 0 Then is_clear_key = True: Exit Function
    Next k
End Function

' What kind of value a cell shows, and the cell that holds it: for a merged cell that
' is the first cell of the area.
Private Function kind_at(ByVal sheet As Long, ByVal r As Long, ByVal c As Long, ByRef rr As Long, ByRef cc As Long) As Long
    Dim q As Long, k As Long
    rr = r: cc = c
    With grids(sheet)
        If r < 1 Or c < 1 Or r > .used.r1 Or c > .used.c1 Then Exit Function
        kind_at = .kind(r, c)
        If kind_at > 0 Or .held(r, c) = 0 Then Exit Function
        For k = c To IIf(c > 20, c - 20, 1) Step -1
            For q = r To IIf(r > 60, r - 60, 1) Step -1
                If q + .down(q, k) > r And k + .across(q, k) > c Then
                    rr = q: cc = k: kind_at = .kind(q, k): Exit Function
                End If
            Next q
        Next k
    End With
End Function

' The same fill in the cell to the left or right: a header bar, not a key.
Private Function runs_on(ByVal sheet As Long, ByVal r As Long, ByVal c As Long) As Boolean
    With grids(sheet)
        If .fill(r, c) = 0 Then Exit Function
        runs_on = (.fill(r, c + 1) = .fill(r, c) Or .fill(r, c - 1) = .fill(r, c))
    End With
End Function

Private Sub add_key(ByVal sheet As Long, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long)
    Dim x As ColourKey
    If c0 = c1 And r1 - r0 >= 2 Then
        If runs_on(sheet, r0, c0) And Not runs_on(sheet, r0 + 1, c0) Then r0 = r0 + 1
        If grids(sheet).fill(r0, c0) = 0 Then r0 = r0 + 1
    End If
    If Not all_fills_differ(sheet, r0, c0, r1, c1) Then
        If c0 <> c1 Or r1 - r0 < 3 Then Exit Sub        ' the first cell may be a header in a key's colour
        r0 = r0 + 1
        If grids(sheet).fill(r0, c0) = 0 Then r0 = r0 + 1
        If Not all_fills_differ(sheet, r0, c0, r1, c1) Then Exit Sub
    End If
    x.sheet = sheet
    If Not read_words(x, r0, c0, r1, c1) Then Exit Sub
    key_count = key_count + 1
    If key_count > UBound(keys) Then ReDim Preserve keys(1 To key_count * 2)
    keys(key_count) = x
End Sub

Private Function all_fills_differ(ByVal sheet As Long, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long) As Boolean
    Dim seen As Object, r As Long, c As Long, f As Long
    Set seen = CreateObject("Scripting.Dictionary")
    For r = r0 To r1
        For c = c0 To c1
            f = grids(sheet).fill(r, c)
            If seen.Exists(f) Then Exit Function
            seen(f) = 1
        Next c
    Next r
    all_fills_differ = seen.count >= 2
End Function

' The meaning stands in the cell itself, else right of it, else left of it, else two,
' three or four to the right: a legend may be a table with the colour's name in a later
' column. Texts go before numbers. False when the key does not tell two fills apart.
Private Function read_words(ByRef x As ColourKey, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long) As Boolean
    Dim turn As Long, off As Long, want As Long, found As Long, k As Long, n As Long, hits As Long, r As Long, c As Long
    Dim rr As Long, cc As Long, f As Long, first As Long, different As Object, places As Object
    Dim words() As String, numeric() As Boolean
    n = (r1 - r0 + 1) * (c1 - c0 + 1)
    For turn = 1 To 9
        off = Choose(turn, 0, 1, -1, 2, 3, 4, 0, 1, -1)
        want = IIf(turn <= 6, 1, 2)
        If c1 > c0 And off <> 0 Then Exit For
        ReDim words(1 To n): ReDim numeric(1 To n)
        Set different = CreateObject("Scripting.Dictionary")
        Set places = CreateObject("Scripting.Dictionary")
        hits = 0
        For k = 1 To n
            r = r0 + IIf(c1 > c0, 0, k - 1): c = c0 + IIf(c1 > c0, k - 1, 0) + off
            found = kind_at(x.sheet, r, c, rr, cc)
            If off <> 0 And cc = c - off Then found = 0  ' merged with the key cell: a bar
            If found = want Then hits = hits + 1
            If found > 0 Then
                numeric(k) = (found = 2)
                words(k) = Left$(grids(x.sheet).txt(rr, cc), LONGEST_WORD)
                If Not places.Exists(words(k)) Then
                    places(words(k)) = rr & "," & cc
                ElseIf places(words(k)) <> rr & "," & cc Then
                    places(words(k)) = "twice"          ' typed twice, so it does not tell the fills apart
                End If
            End If
        Next k
        If hits >= 2 And hits * 2 >= n Then
            For k = 1 To n
                If Len(words(k)) > 0 Then
                    If places(words(k)) = "twice" Then words(k) = "" Else different(words(k)) = 1
                End If
            Next k
            If different.count >= 2 Then
                read_words = True
                Exit For
            End If
        End If
    Next turn
    If Not read_words Then Exit Function

    first = 1                                       ' a bar above the key has no word
    If c0 = c1 Then
        Do While Len(words(first)) = 0 Or grids(x.sheet).fill(r0 + first - 1, c0) = 0: first = first + 1: Loop
    End If
    x.at = address_of(r0 + first - 1, c0, r1, c1)
    x.r0 = r0 + first - 1: x.c0 = c0
    ReDim x.fills(1 To n): ReDim x.words(1 To n): ReDim x.numeric(1 To n)
    For k = first To n
        f = grids(x.sheet).fill(r0 + IIf(c1 > c0, 0, k - 1), c0 + IIf(c1 > c0, k - 1, 0))
        If f = 0 Then
            x.clear_word = words(k)
        Else
            x.n = x.n + 1
            x.fills(x.n) = f: x.words(x.n) = words(k): x.numeric(x.n) = numeric(k)
        End If
    Next k
    If off = 0 Or Len(x.clear_word) > 0 Or r1 >= grids(x.sheet).used.r1 Then Exit Function
    If grids(x.sheet).fill(r1 + 1, c0) = 0 And kind_at(x.sheet, r1 + 1, c0, rr, cc) = 0 Then      ' [ ] as the last line
        If kind_at(x.sheet, r1 + 1, c0 + off, rr, cc) = want And rr = r1 + 1 Then
            If Len(grids(x.sheet).txt(rr, cc)) <= LONGEST_WORD Then x.clear_word = grids(x.sheet).txt(rr, cc)
        End If
    End If
End Function

' The words for the fills of a map on one sheet: from a key on that sheet, else on the
' Case sheet, else on another. A key fits when the map has at least two of its fills and
' half of them, and when that is half of the fills in the map. For a collection that is
' judged on all its maps together (whole), because one of them may show a single fill.
Private Function words_for(ByVal sheet As Long, ByVal counts As Object, ByVal whole As Object, ByRef from As String, _
                           Optional ByVal user As Long = 0) As Object
    Dim turn As Long, k As Long, j As Long, hits As Long, kinds As Long, good As Boolean, found As Object
    Set found = CreateObject("Scripting.Dictionary")
    from = ""
    kinds = whole.count
    If whole.Exists(0&) Then kinds = kinds - 1
    For turn = 1 To 3
        For k = 1 To key_count
            With keys(k)
                Select Case turn
                    Case 1: good = (.sheet = sheet)
                    Case 2: good = (.sheet <> sheet And grids(.sheet).on_case)
                    Case 3: good = (.sheet <> sheet And Not grids(.sheet).on_case)
                End Select
                hits = 0
                If good Then
                    For j = 1 To .n
                        If whole.Exists(.fills(j)) Then hits = hits + 1
                    Next j
                End If
                If hits >= 2 And hits * 2 >= .n And hits * 2 >= kinds Then
                    good = False
                    For j = 1 To .n
                        If Len(.words(j)) > 0 And counts.Exists(.fills(j)) And Not found.Exists(.fills(j)) Then
                            found(.fills(j)) = cell_value(.words(j), .numeric(j)): good = True
                        End If
                    Next j
                    If Len(.clear_word) > 0 And Not found.Exists(0&) Then found(0&) = cell_value(.clear_word, False)
                    If good Then
                        from = from & IIf(Len(from) > 0, " and ", "") & grids(.sheet).title & "!" & .at
                        If user > 0 And .used_by = 0 Then .used_by = user
                    End If
                End If
            End With
        Next k
        If found.count > 0 Then Exit For
    Next turn
    Set words_for = found
End Function

' Excel turns a text such as 1/2 or =A into something else, unless it starts with '.
Private Function cell_value(ByVal word As String, ByVal numeric As Boolean) As Variant
    If numeric Then
        cell_value = CDbl(word)
    ElseIf IsNumeric(word) Or IsDate(word) Or word Like "[=+@'-]*" Or LCase$(word) = "true" Or LCase$(word) = "false" Then
        cell_value = "'" & word
    Else
        cell_value = word
    End If
End Function

' === Copies ===================================================================

Public Function copy_of(ByVal sheet As Long, ByVal which As Long) As String
    If which = FILLS_COPY Then copy_of = grids(sheet).fills_sheet
    If Len(copy_of) = 0 Then copy_of = grids(sheet).title
End Function

Private Sub copy_map(ByVal i As Long, ByRef parts() As Long, ByVal n As Long)
    Dim p As Long, j As Long, sheet As Long, from As String, sources As String, ws As Worksheet
    Dim words As Object, counts As Object, whole As Object, totals As Object, done As Object
    Set totals = CreateObject("Scripting.Dictionary")
    Set done = CreateObject("Scripting.Dictionary")
    Set whole = CreateObject("Scripting.Dictionary")
    For p = 1 To n
        Call count_fills(parts(p), whole)
    Next p
    For p = 1 To n
        sheet = blocks(parts(p)).sheet
        If Not done.Exists(sheet) Then                  ' all parts on one sheet share its colour key
            done(sheet) = 1
            Set counts = CreateObject("Scripting.Dictionary")
            For j = p To n
                If blocks(parts(j)).sheet = sheet Then Call count_fills(parts(j), counts)
            Next j
            Set words = words_for(sheet, counts, whole, from, i)
            If Len(from) > 0 And InStr(sources & ", ", from & ", ") = 0 Then sources = sources & IIf(Len(sources) > 0, ", ", "") & from
            Set ws = sheet_copy(sheet, blocks(i).copied)
            For j = p To n
                If blocks(parts(j)).sheet = sheet Then
                    With map_area(ws, blocks(parts(j)).area)
                        .UnMerge
                        .WrapText = False               ' or the rows grow with the words
                    End With
                    Call write_fills(ws, parts(j), words)
                End If
            Next j
            Call add_totals(totals, counts, words)
        End If
    Next p
    blocks(i).fill_name = whole_name(blocks(i).name & "_fill")
    blocks(i).colours = IIf(Len(sources) > 0, "colours named by " & sources, "no colour key, so hex codes")
    Call add_legend(i, totals)
End Sub

' Every fill, and the cells without one that hold a value.
Private Sub count_fills(ByVal i As Long, ByVal counts As Object)
    Dim r As Long, c As Long, f As Long
    With blocks(i)
        For c = .area.c0 To .area.c1
            For r = .area.r0 To .area.r1
                f = grids(.sheet).fill(r, c)
                If f <> 0 Or grids(.sheet).kind(r, c) <> 0 Then counts(f) = counts(f) + 1
            Next r
        Next c
    End With
End Sub

' The copy of a sheet, made when the first map on it needs one.
Private Function sheet_copy(ByVal sheet As Long, ByVal which As Long) As Worksheet
    Dim source As Worksheet, name As String, suffix As String, n As Long
    name = copy_of(sheet, which)
    If name <> grids(sheet).title Then Set sheet_copy = attempt_workbook.Worksheets(name): Exit Function
    If grids(sheet).on_case Then Err.Raise vbObjectError + 542, , "The map is on the case sheet, which is not copied."
    Set source = attempt_workbook.Worksheets(name)
    n = 1
    Do
        suffix = " fills" & IIf(n > 1, " " & n, "")
        name = Trim$(Left$(grids(sheet).title, 31 - Len(suffix))) & suffix
        n = n + 1
    Loop While SheetExists(attempt_workbook, name)
    source.Copy After:=source
    Set sheet_copy = attempt_workbook.Sheets(source.Index + 1)
    sheet_copy.name = name
    grids(sheet).fills_sheet = name
    Call keep_after(grids(sheet).title, name)
End Function

Private Function meaning_of(ByVal fill As Long, ByVal words As Object) As Variant
    If words.Exists(fill) Then
        meaning_of = words(fill)
    ElseIf fill <> 0 Then
        meaning_of = hex_code(fill)
    End If
End Function

' Only the fills. A cell without a fill stays empty, unless it holds a value and the
' colour key has a word for it.
Private Sub write_fills(ByVal ws As Worksheet, ByVal i As Long, ByVal words As Object)
    Dim out() As Variant, r As Long, c As Long, f As Long
    With blocks(i)
        ReDim out(1 To rows_of(.area), 1 To cols_of(.area))
        For c = .area.c0 To .area.c1
            For r = .area.r0 To .area.r1
                f = grids(.sheet).fill(r, c)
                If f <> 0 Or grids(.sheet).kind(r, c) <> 0 Then out(r - .area.r0 + 1, c - .area.c0 + 1) = meaning_of(f, words)
            Next r
        Next c
        map_area(ws, .area).value = out
    End With
End Sub

' A table whose key cells are blank gets the hex codes of their fills, in the copy of
' its sheet if there is one, so that it can be loaded with its keys.
Private Sub write_key_codes(ByVal i As Long)
    Dim which As Long, r As Long, n As Long, ws As Worksheet
    On Error GoTo ErrorHandler
    With blocks(i)
        If Len(grids(.sheet).fills_sheet) > 0 Then which = FILLS_COPY
        If which = 0 Then Exit Sub
        Set ws = attempt_workbook.Worksheets(copy_of(.sheet, which))
        For r = .area.r0 + IIf(.headed, 1, 0) To .area.r1
            If grids(.sheet).kind(r, .area.c0) = 0 And grids(.sheet).fill(r, .area.c0) <> 0 Then
                ws.Cells(r, .area.c0).value = hex_code(grids(.sheet).fill(r, .area.c0))
                n = n + 1
            End If
        Next r
        If n > 0 Then .copied = which: .colours = "its keys are the hex codes of their fills"
    End With
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, blocks(i).name & ": " & Err.Description, "write_key_codes")
End Sub

' === Legends ==================================================================

' The table that explains a map is called <map>_legend, so it is easy to find: a table
' whose keys are fills, the table with the colour key that named the map's fills, and a
' table on the map's sheet with a column of values that stand in the map (an icon and
' what it means). A table in a level's own text keeps its name: it is that level's data.
Public Sub name_legends()
    Dim k As Long, i As Long, j As Long, m As Long, texts As Object
    On Error GoTo ErrorHandler
    Set texts = CreateObject("Scripting.Dictionary")
    For k = 1 To shown_count()
        i = shown_block(k)
        m = 0
        If is_legend_kind(i) Then
            For j = 1 To key_count
                If keys(j).used_by > 0 And keys(j).sheet = blocks(i).sheet And m = 0 Then
                    With blocks(i).area
                        If keys(j).r0 >= .r0 And keys(j).r0 <= .r1 And keys(j).c0 >= .c0 And keys(j).c0 <= .c1 Then
                            If blocks(i).colour_key Or on_sheet_of(keys(j).used_by, blocks(i).sheet) Then m = keys(j).used_by
                        End If
                    End With
                End If
            Next j
            If m = 0 And Not grids(blocks(i).sheet).on_case Then m = map_explained(i, texts)
        End If
        If m > 0 Then
            blocks(i).name = whole_name(legend_base(i, m) & "_legend")
            blocks(i).name_from = "the map it explains"
        End If
    Next k
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "name_legends")
End Sub

' A set of maps on sheets of their own can have a legend on each sheet. Each is then
' named after its sheet, because the name of the set says nothing about which it is.
' One legend for the whole set, or the same one on every sheet, has the set's name.
Private Function legend_base(ByVal i As Long, ByVal m As Long) As String
    Dim parts() As Long, n As Long, p As Long, apart As Boolean
    legend_base = blocks(m).name
    If Left$(blocks(i).note, 11) = "the same on" Then Exit Function
    Call list_parts(m, parts, n)
    For p = 2 To n
        If blocks(parts(p)).sheet <> blocks(parts(1)).sheet Then apart = True
    Next p
    If Not apart Or Not on_sheet_of(m, blocks(i).sheet) Then Exit Function
    If Len(argument_name(grids(blocks(i).sheet).title)) > 0 Then legend_base = argument_name(grids(blocks(i).sheet).title)
End Function

' A legend has a key and what it means, with a column or two more at most.
Private Function is_legend_kind(ByVal i As Long) As Boolean
    With blocks(i)
        If Not is_loaded(blocks(i)) Or .count > 0 Or .part_of > 0 Or .level > 0 Or .heads_of > 0 Or .sideways Then Exit Function
        If .area.c1 - .area.c0 > 3 Then Exit Function
        is_legend_kind = (.kind = "Lookup" Or .kind = "Record table" Or .kind = "Cross-tab" Or .kind = "List")
    End With
End Function

' True when the map, or one of the maps of the collection, is on the sheet.
Private Function on_sheet_of(ByVal map As Long, ByVal sheet As Long) As Boolean
    Dim parts() As Long, n As Long, p As Long
    Call list_parts(map, parts, n)
    For p = 1 To n
        If blocks(parts(p)).sheet = sheet Then on_sheet_of = True: Exit Function
    Next p
End Function

' The map on the table's sheet that the table explains: its fills are the table's keys,
' or at least half the texts in one of the table's columns stand in the map. 0 if none.
Private Function map_explained(ByVal i As Long, ByVal texts As Object) As Long
    Dim k As Long, m As Long, c As Long, r As Long, first As Long, rows As Long, hits As Long, best As Long, seen As Object
    With blocks(i)
        first = .area.r0 + IIf(.headed, 1, 0) + .skip
        For k = 1 To shown_count()
            m = shown_block(k)
            If is_loaded(blocks(m)) And is_map(blocks(m)) Then
                If on_sheet_of(m, .sheet) Then
                    If .colour_key Then map_explained = m: Exit Function
                    Set seen = map_texts(m, .sheet, texts)
                    For c = .area.c0 To .area.c1
                        rows = 0: hits = 0
                        For r = first To .area.r1
                            If grids(.sheet).kind(r, c) = 1 Then
                                rows = rows + 1
                                If seen.Exists(grids(.sheet).txt(r, c)) Then hits = hits + 1
                            End If
                        Next r
                        If hits > best And hits * 2 >= rows Then best = hits: map_explained = m
                    Next c
                End If
            End If
        Next k
    End With
End Function

' Every text in the cells of a map on one sheet.
Private Function map_texts(ByVal map As Long, ByVal sheet As Long, ByVal texts As Object) As Object
    Dim parts() As Long, n As Long, p As Long, r As Long, c As Long, seen As Object
    If texts.Exists(map & "," & sheet) Then Set map_texts = texts(map & "," & sheet): Exit Function
    Set seen = CreateObject("Scripting.Dictionary")
    Call list_parts(map, parts, n)
    For p = 1 To n
        With blocks(parts(p))
            If .sheet = sheet Then
                For c = .area.c0 To .area.c1
                    For r = .area.r0 To .area.r1
                        If grids(sheet).kind(r, c) = 1 Then seen(grids(sheet).txt(r, c)) = 1
                    Next r
                Next c
            End If
        End With
    Next p
    Set texts(map & "," & sheet) = seen
    Set map_texts = seen
End Function

' === The fills of a level's inputs ============================================

' A level's inputs stand on a sheet with questions, which is not copied. When their fills
' say more than their values do and a colour key names them, words comes back with the
' key's word for each cell, in the columns whose fills differ, for level_cells to write
' beside the level table. Without a key nothing is written: rows shaded in turn are not data.
Public Function input_fills(ByVal sheet_name As String, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long, _
                            ByRef words() As Variant, ByRef from As String) As Boolean
    Dim g As Long, k As Long, r As Long, c As Long, f As Long, text As String, coloured() As Boolean, any_col As Boolean
    Dim counts As Object, value_of As Object, fill_of As Object, found As Object, one_to_one As Boolean
    For k = 1 To grid_count
        If grids(k).title = sheet_name Then g = k
    Next k
    If g = 0 Or key_count = 0 Then Exit Function
    If r1 > grids(g).used.r1 Then r1 = grids(g).used.r1
    If c1 > grids(g).used.c1 Then c1 = grids(g).used.c1
    If r1 < r0 Or c1 < c0 Then Exit Function
    Set counts = CreateObject("Scripting.Dictionary")
    Set value_of = CreateObject("Scripting.Dictionary")
    Set fill_of = CreateObject("Scripting.Dictionary")
    ReDim coloured(c0 To c1)
    For c = c0 To c1
        f = -1
        For r = r0 To r1
            If grids(g).kind(r, c) <> 0 Then
                If f = -1 Then f = grids(g).fill(r, c)
                If grids(g).fill(r, c) <> f Then coloured(c) = True: any_col = True: Exit For
            End If
        Next r
    Next c
    If Not any_col Then Exit Function
    one_to_one = True
    For c = c0 To c1
        If coloured(c) Then
            For r = r0 To r1
                If grids(g).kind(r, c) <> 0 Then
                    f = grids(g).fill(r, c): text = grids(g).txt(r, c)
                    counts(f) = counts(f) + 1
                    If Not value_of.Exists(f) Then value_of(f) = text Else If value_of(f) <> text Then one_to_one = False
                    If Not fill_of.Exists(text) Then fill_of(text) = f Else If fill_of(text) <> f Then one_to_one = False
                End If
            Next r
        End If
    Next c
    If counts.count < 2 Or one_to_one Then Exit Function
    Set found = words_for(g, counts, counts, from)
    If Len(from) = 0 Then Exit Function
    ReDim words(1 To r1 - r0 + 1, 1 To c1 - c0 + 1)
    For c = c0 To c1
        If coloured(c) Then
            For r = r0 To r1
                If grids(g).kind(r, c) <> 0 Then words(r - r0 + 1, c - c0 + 1) = meaning_of(grids(g).fill(r, c), found)
            Next r
        End If
    Next c
    input_fills = True
End Function

' === The legend on _blocks ====================================================

Private Sub add_totals(ByVal totals As Object, ByVal counts As Object, ByVal words As Object)
    Dim f As Variant, text As String
    For Each f In counts.keys
        If f <> 0 Or words.Exists(0&) Then
            text = CStr(meaning_of(CLng(f), words))
            If Left$(text, 1) = "'" Then text = Mid$(text, 2)
            If f = 0 Then text = "no fill" & vbTab & text Else text = hex_code(CLng(f)) & vbTab & text
            totals(text) = totals(text) + counts(f)
        End If
    Next f
End Sub

' The commonest fills first
Private Sub add_legend(ByVal i As Long, ByVal totals As Object)
    Dim k As Long, best As String, f As Variant, name As String, left_out As Long, texts() As String
    name = blocks(i).fill_name
    left_out = totals.count - MOST_LISTED
    For k = 1 To MOST_LISTED
        If totals.count = 0 Then Exit For
        best = ""
        For Each f In totals.keys
            If Len(best) = 0 Then
                best = f
            ElseIf totals(f) > totals(best) Then
                best = f
            End If
        Next f
        texts = Split(best, vbTab)
        legends.Add Array(name, texts(0), texts(1), totals(best))
        totals.Remove best
    Next k
    If left_out > 0 Then legends.Add Array(name, "", "and " & left_out & " more fills", "")
End Sub

Public Function legend_rows() As Collection
    If legends Is Nothing Then Set legends = New Collection
    Set legend_rows = legends
End Function
