Attribute VB_Name = "block_code"
'==============================================================================
' block_code  -  turns the blocks that find_blocks found into Python.
'
'   name_blocks         Gives every block to load a variable name.
'   note_all_doubts     What to look at twice, once the colours are copied.
'   write_setup_code    The yellow cell: what the whole case uses.
'   inline_code         What a level cell loads first: the tables in its own text.
'   write_blocks_sheet  The hidden _blocks sheet: what was found, and what is unsure.
'==============================================================================
Option Explicit
Option Private Module

Private Const LONGEST_NAME As Long = 15
Private Const LONGEST_TITLE As Long = 40        ' a longer text is a sentence, not a title
Private Const CELL_LIMIT As Long = 7500         ' Excel stops at 8,192; this leaves room for edits
Private Const MOST_VALUES As Long = 12          ' a map with more different values than this does not list them
' An emoji can carry the selector U+FE0F, which nothing shows. A typed emoji has none, so
' it does not equal the one in the cell; the print of such a map says so.
Private Const SELECTOR_NOTE As String = "Note: symbols here end in the hidden character U+FE0F. Copy them from the sheet: a typed one differs."

Private order() As Long         ' the blocks to show, in tab order
Private order_count As Long
Private used_names As String     ' |name|name|

' === What to load =============================================================

Public Function is_loaded(ByRef x As Block) As Boolean
    is_loaded = x.kind <> "" And x.kind <> "Ignore" And x.kind <> "Example"
End Function

Public Function is_map(ByRef x As Block) As Boolean
    is_map = x.kind = "Map" Or x.kind = "Map collection"
End Function

Public Function shown_count() As Long
    shown_count = order_count
End Function

Public Function shown_block(ByVal k As Long) As Long
    shown_block = order(k)
End Function

' A collection stands where its first member was found.
Private Sub put_in_order()
    Dim i As Long, top As Long
    order_count = 0
    ReDim order(1 To block_count + 1)
    For i = 1 To block_count
        top = 0
        If blocks(i).count = 0 Then
            If blocks(i).part_of = 0 Then
                top = i
            ElseIf blocks(i).lead > 0 Then
                top = blocks(i).lead
                Do While blocks(top).part_of > 0
                    If blocks(top).lead = 0 Then top = 0: Exit Do
                    top = blocks(top).lead
                Loop
            End If
        End If
        If top > 0 Then If blocks(top).kind = "Ignore" And rows_of(blocks(top).area) * cols_of(blocks(top).area) = 1 Then top = 0
        If top > 0 Then
            If blocks(top).kind <> "" Then order_count = order_count + 1: order(order_count) = top
        End If
    Next i
End Sub

' The single tables or maps of a collection; a collection of collections is flattened.
Public Sub list_parts(ByVal i As Long, ByRef parts() As Long, ByRef n As Long)
    Dim k As Long
    If n = 0 Then ReDim parts(1 To block_count)
    If blocks(i).count = 0 Then
        n = n + 1: parts(n) = i
    Else
        For k = 1 To blocks(i).count: Call list_parts(blocks(i).members(k), parts, n): Next k
    End If
End Sub

' === Names ====================================================================

Public Sub name_blocks()
    Dim inputs As String, k As Long, j As Long, i As Long, on_sheet As Long, at As String, turn As Long
    On Error GoTo ErrorHandler
    Call put_in_order
    For k = 1 To order_count                ' a worked example on the Case sheet
        i = order(k)
        If blocks(i).level <> 0 Then If InStr(LCase$(title_of(i, at)), "example") > 0 Then blocks(i).kind = "Example"
    Next k
    inputs = input_names()
    used_names = inputs
    For turn = 1 To 2                       ' a long text gets what the tables leave
        For k = 1 To order_count
            i = order(k)
            If is_loaded(blocks(i)) And blocks(i).heads_of = 0 And (blocks(i).kind = "Long text") = (turn = 2) Then
                on_sheet = 0
                For j = 1 To order_count
                    If blocks(order(j)).sheet = blocks(i).sheet And is_loaded(blocks(order(j))) Then
                        If is_map(blocks(order(j))) = is_map(blocks(i)) And (blocks(order(j)).kind <> "Long text" Or turn = 2) Then on_sheet = on_sheet + 1
                    End If
                Next j
                Call name_block(i, on_sheet = 1, inputs)
            End If
        Next k
    Next turn
    For k = 1 To order_count
        i = order(k)
        If blocks(i).heads_of > 0 And is_loaded(blocks(i)) Then
            blocks(i).name = new_name(blocks(blocks(i).heads_of).name, "_names")
            blocks(i).name_from = "the table under it"
        End If
    Next k
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "name_blocks")
End Sub

' The first of these that makes a name: the block's own title, the sheet name, the
' first header. The only map on a sheet takes the sheet name first.
Private Sub name_block(ByVal i As Long, ByVal only_one As Boolean, ByVal inputs As String)
    Dim tries(1 To 5) As String, from(1 To 5) As String, k As Long, turn As Long, name As String, suffix As String
    Dim first As Long, parts() As Long, n As Long, sheet_name As String, title As String, at As String, base As String
    suffix = IIf(is_map(blocks(i)), "_map", "_table")
    Call list_parts(i, parts, n)
    first = parts(1)
    sheet_name = grids(blocks(i).sheet).title
    If grids(blocks(i).sheet).on_case Or LCase$(sheet_name) Like "sheet#*" Then sheet_name = ""
    title = title_of(first, at)
    If blocks(i).kind = "Value collection" Then title = blocks(i).heading: at = "its label"
    If n > 1 Then
        If blocks(parts(n)).sheet <> blocks(first).sheet Then
            sheet_name = ""                             ' one sheet's name does not fit them all
            If blocks(i).kind <> "Value collection" Then If title_of(parts(2), base) <> title Then title = ""
        Else
            title = ""
        End If
        If blocks(i).kind = "Map collection" Then tries(5) = "Maps" Else tries(5) = "Tables"
        from(5) = "what it is"
        If blocks(i).level <= 0 Then                    ' Area 1, Area 2 ... are the areas
            tries(4) = plural_of(shared_word(i, "")): from(4) = "what its parts are called"
        End If
    End If
    k = IIf(is_map(blocks(i)) And only_one, 2, 1)
    tries(k) = title: from(k) = "title in " & at
    tries(3 - k) = sheet_name: from(3 - k) = "sheet name"
    If blocks(first).headed Then
        With blocks(first)
            For k = .area.c0 To .area.c1
                If grids(.sheet).kind(.area.r0, k) = 1 Then
                    tries(3) = grids(.sheet).txt(.area.r0, k): from(3) = "first header": Exit For
                End If
            Next k
        End With
    End If
    If blocks(i).level > 0 Then
        tries(4) = "Level" & blocks(i).level & " table": from(4) = "its level"
    ElseIf n = 1 And Len(sheet_name) = 0 Then
        tries(4) = IIf(is_map(blocks(i)), "Board", "Data"): from(4) = "what it is"
    End If

    ' The first name not taken yet, or else the first name with a number
    For turn = 1 To 2
        For k = 1 To 5
            name = ""
            If Len(tries(k)) > 0 And Len(tries(k)) <= LONGEST_TITLE Then name = argument_name(tries(k))
            If Len(name) > 0 Then
                If name Like "*_in" Then name = with_suffix(Left$(name, Len(name) - 3), suffix)
                If Len(name) < 3 Or InStr(inputs, "|" & name & "|") > 0 Then name = with_suffix(name, suffix)
                If turn = 2 Or InStr(used_names, "|" & name & "|") = 0 Then Exit For
            End If
        Next k
        If k <= 5 Then Exit For
    Next turn
    blocks(i).name_from = from(k)
    blocks(i).name = new_name(name, "")
End Sub

' name with suffix, and with a number when that is taken.
Public Function new_name(ByVal name As String, ByVal suffix As String) As String
    Dim n As Long, base As String
    If Len(suffix) > 0 Then name = with_suffix(name, suffix)
    base = name: n = 1
    Do While InStr(used_names, "|" & name & "|") > 0
        n = n + 1: name = with_suffix(base, "_" & n)
    Loop
    used_names = used_names & name & "|"
    new_name = name
End Function

' A name made from another one, such as tiles_fill or tiles_legend. It is never cut
' short, so it can be guessed from the map's name; a number follows when it is taken.
Public Function whole_name(ByVal name As String) As String
    Dim n As Long, base As String
    base = name: n = 1
    Do While InStr(used_names, "|" & name & "|") > 0
        n = n + 1: name = base & "_" & n
    Loop
    used_names = used_names & name & "|"
    whole_name = name
End Function

Private Function plural_of(ByVal word As String) As String
    If Len(word) = 0 Or Right$(word, 1) = "s" Then
        plural_of = word
    ElseIf word Like "*[!aeiou]y" Then
        plural_of = Left$(word, Len(word) - 1) & "ies"
    Else
        plural_of = word & "s"
    End If
End Function

' name and suffix in at most 15 characters: whole words go first, then letters.
Private Function with_suffix(ByVal name As String, ByVal suffix As String) As String
    Do While Len(name) + Len(suffix) > LONGEST_NAME And InStr(name, "_") > 0
        name = Left$(name, InStrRev(name, "_") - 1)
    Loop
    with_suffix = Left$(name, LONGEST_NAME - Len(suffix)) & suffix
End Function

' The nearest text in the three rows above a block: over its first column if there is
' one, otherwise over its second. Text further right, such as "Attributes" above columns
' 5 to 10, is a group heading and not the table's title.
Private Function title_of(ByVal i As Long, ByRef at As String) As String
    Dim r As Long, c As Long, n As Long, b As Box, first As Long, reach As Long
    b = blocks(i).area
    If blocks(i).head_row > 0 Then b.r0 = blocks(i).head_row
    first = IIf(b.c0 > 1, b.c0 - 1, 1)
    If blocks(i).labels > 0 Then first = b.c0 + blocks(i).labels      ' what stands over the labels is not it
    With grids(blocks(i).sheet)
        For reach = 0 To 1
            For r = b.r0 - 1 To IIf(b.r0 > 3, b.r0 - 3, 1) Step -1
                n = 0
                For c = b.c1 To first Step -1
                    If .kind(r, c) Then n = n + 1
                Next c
                For c = first To b.c0 + blocks(i).labels + reach
                    If .kind(r, c) = 1 Then
                        If n > 1 Or Len(.txt(r, c)) > LONGEST_TITLE Or in_other_block(i, r, c) Then Exit For
                        at = column_name(c) & r
                        title_of = .txt(r, c)
                        Exit Function
                    End If
                Next c
            Next r
        Next reach
    End With
End Function

Private Function in_other_block(ByVal i As Long, ByVal r As Long, ByVal c As Long) As Boolean
    Dim j As Long
    For j = 1 To block_count
        If j <> i And blocks(j).sheet = blocks(i).sheet And is_loaded(blocks(j)) And blocks(j).count = 0 Then
            With blocks(j).area
                If r >= .r0 And r <= .r1 And c >= .c0 And c <= .c1 Then in_other_block = True: Exit Function
            End With
        End If
    Next j
End Function

' True when a table on a sheet without questions has this text as one of its headers.
Public Function is_header_elsewhere(ByVal text As String) As Boolean
    Dim i As Long, c As Long
    text = LCase$(Trim$(text))
    If Not text Like "*[a-z]*" Then Exit Function
    For i = 1 To block_count
        With blocks(i)
            If .count = 0 And .headed And is_loaded(blocks(i)) And Not is_map(blocks(i)) And Not grids(.sheet).on_case Then
                For c = .area.c0 To .area.c1
                    If LCase$(Trim$(grids(.sheet).txt(.area.r0, c))) = text Then is_header_elsewhere = True: Exit Function
                Next c
            End If
        End With
    Next i
End Function

' === What to look at twice ====================================================

Public Sub note_all_doubts()
    Dim k As Long
    On Error GoTo ErrorHandler
    For k = 1 To order_count
        If is_loaded(blocks(order(k))) Then Call note_doubts(order(k))
    Next k
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "note_all_doubts")
End Sub

Private Sub note_doubts(ByVal i As Long)
    Dim parts() As Long, n As Long, k As Long, doubt As String
    Call list_parts(i, parts, n)
    With blocks(parts(1))
        If is_map(blocks(i)) Then
            doubt = blocks(i).note
        ElseIf .colour_key And blocks(i).copied = 0 Then
            doubt = "the keys are colours, which xl() does not read"
        ElseIf .labels > 0 Or .head_col > 0 Then
            doubt = "the row labels stand apart from the numbers"
        ElseIf Not .headed And .head_row = 0 And .heads_of = 0 And Not .field_names And (.kind = "Record table" Or .kind = "Lookup" Or .kind = "Cross-tab") Then
            doubt = "no header row was recognised"
        End If
    End With
    For k = 2 To n
        If Len(doubt) = 0 And blocks(i).kind = "Table collection" Then
            If blocks(parts(k)).headed <> blocks(parts(1)).headed Then doubt = "some of the tables have a header and some do not"
            If cols_of(blocks(parts(k)).area) <> cols_of(blocks(parts(1)).area) Then doubt = "the tables do not have the same number of columns"
        End If
    Next k
    If Len(doubt) = 0 Then doubt = blocks(i).note
    If Len(doubt) = 0 Or Left$(doubt, 11) = "the same on" Then Exit Sub
    blocks(i).unsure = doubt
    Call LogError(0, "Check " & blocks(i).name & ", " & range_text(i) & ": " & doubt & ".", "find_blocks")
End Sub

' The part of a block's cells that hold a value.
Private Function values_in(ByVal i As Long) As Double
    Dim r As Long, c As Long, n As Long
    With blocks(i)
        For c = .area.c0 To .area.c1
            For r = .area.r0 To .area.r1
                If grids(.sheet).kind(r, c) Then n = n + 1
            Next r
        Next c
        values_in = n / (CDbl(rows_of(.area)) * cols_of(.area))
    End With
End Function

' === References ===============================================================

Private Function column_name(ByVal c As Long) As String
    Do While c > 0
        column_name = Chr$(65 + (c - 1) Mod 26) & column_name
        c = (c - 1) \ 26
    Loop
End Function

Public Function address_of(ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long) As String
    address_of = column_name(c0) & r0 & ":" & column_name(c1) & r1
End Function

' A range as xl() wants it, in double quotes and absolute. The sheet the code is written
' on needs no sheet name.
Private Function xl_range(ByVal sheet As Long, ByVal address As String, Optional ByVal copied As Long = 0) As String
    xl_range = """" & Replace(sheet_prefix(sheet, copied), """", "\""") & absolute_ref(address) & """"
End Function

' What stands on the Case sheet is loaded on the Case sheet. With the levels on sheets
' of their own, a table on a level's sheet is loaded in that level's cell, and the Case
' sheet is read from the yellow cell on Level 1's sheet, so it needs its name.
Private Function is_home(ByVal sheet As Long) As Boolean
    If Not grids(sheet).on_case Then Exit Function
    is_home = Not split_case Or grids(sheet).title <> case_worksheet.name
End Function

Private Function sheet_prefix(ByVal sheet As Long, ByVal copied As Long) As String
    Dim name As String, quoted As Boolean
    If is_home(sheet) Then Exit Function
    name = copy_of(sheet, copied)
    quoted = name Like "*[!A-Za-z0-9_]*" Or name Like "#*" Or name Like "[A-Za-z]#*" Or name Like "[A-Za-z][A-Za-z]#*" _
             Or name Like "[A-Za-z][A-Za-z][A-Za-z]#*" Or name Like "[RrCc]"
    sheet_prefix = IIf(quoted, "'" & Replace(name, "'", "''") & "'", name) & "!"
End Function

Private Function block_range(ByVal i As Long, Optional ByVal copied As Long = 0) As String
    With blocks(i).area
        block_range = xl_range(blocks(i).sheet, address_of(.r0, .c0, .r1, .c1), copied)
    End With
End Function

Private Function range_text(ByVal i As Long) As String
    With blocks(i)
        range_text = grids(.sheet).title & "!" & address_of(.area.r0, .area.c0, .area.r1, .area.c1)
    End With
End Function

Private Function py_text(ByVal text As String) As String
    py_text = """" & Replace(Replace(Replace(text, "\", "\\"), """", "\"""), vbLf, " ") & """"
End Function

' === Python ===================================================================

' The lines for one block, ending with a print that says what it is.
Private Function load_code(ByVal i As Long) As String
    If is_map(blocks(i)) Then           ' a map that is all colour has nothing but its fills
        If Not blocks(i).no_values Then load_code = map_code(i, blocks(i).name, 0)
    Else
        load_code = table_code(i)
    End If
End Function

' The same for the fills of a map, which are loaded from the fills copy of its sheet.
Private Function fill_code(ByVal i As Long) As String
    If is_map(blocks(i)) And blocks(i).copied = FILLS_COPY Then fill_code = map_code(i, blocks(i).fill_name, FILLS_COPY)
End Function

' The print says what the map holds when that is a short list: each value with the
' number of cells it is in, most common first.
Private Function map_code(ByVal i As Long, ByVal name As String, ByVal copied As Long) As String
    Dim more As String
    If few_kinds(i, copied = FILLS_COPY) Then
        more = "\nValues: {" & IIf(blocks(i).kind = "Map", name & ".counts()", "xcounts(" & name & ")") & "}"
    End If
    If copied = 0 Then If has_selector(i) Then more = more & "\n" & SELECTOR_NOTE
    If blocks(i).kind = "Map" Then
        map_code = name & " = " & map_call(i, copied) & vbLf & _
            "print(f""Map: " & name & " \nShape: {" & name & ".shape}" & more & "\n"")" & vbLf
    Else
        map_code = name & " = {" & vbLf & part_lines(i, copied) & "}" & vbLf & _
            "print(f""Maps: " & name & " \nKeys: {list(" & name & ")}" & more & "\n"")" & vbLf
    End If
End Function

' True when a map, or all the maps of a collection together, hold 1 to 12 different
' values, or that many different fills.
Private Function few_kinds(ByVal i As Long, ByVal fills As Boolean) As Boolean
    Dim parts() As Long, n As Long, p As Long, r As Long, c As Long, seen As Object, last As Long
    Set seen = CreateObject("Scripting.Dictionary")
    Call list_parts(i, parts, n)
    For p = 1 To n
        With blocks(parts(p))
            For c = .area.c0 To .area.c1
                For r = .area.r0 To .area.r1
                    If fills Then
                        If grids(.sheet).fill(r, c) <> last Then
                            last = grids(.sheet).fill(r, c)
                            If last <> 0 Then seen(last) = 1
                        End If
                    ElseIf grids(.sheet).kind(r, c) <> 0 Then
                        seen(grids(.sheet).kind(r, c) & grids(.sheet).txt(r, c)) = 1
                    End If
                Next r
                If seen.count > MOST_VALUES Then Exit Function
            Next c
        End With
    Next p
    few_kinds = seen.count > 0
End Function

Private Function has_selector(ByVal i As Long) As Boolean
    Dim parts() As Long, n As Long, p As Long, r As Long, c As Long
    Call list_parts(i, parts, n)
    For p = 1 To n
        With blocks(parts(p))
            For c = .area.c0 To .area.c1
                For r = .area.r0 To .area.r1
                    If grids(.sheet).kind(r, c) = 1 Then
                        If InStr(grids(.sheet).txt(r, c), ChrW$(&HFE0F)) > 0 Then has_selector = True: Exit Function
                    End If
                Next r
            Next c
        End With
    Next p
End Function

' A two-column table is looked up by its first column when the values there are all
' different. Two columns of the same thing are two columns of data: every row has a
' number in both or a text in both, and most rows a number ("59, 47" down to "120+, 84+").
' A first column that counts 0 or 1, 2, 3 is a key all the same: a rank with what it earns.
Private Function is_keyed(ByVal i As Long) As Boolean
    Dim r As Long, n As Long, both As Long, text As String, seen As Object, alike As Boolean, counting As Boolean, start As Double
    If blocks(i).colour_key Then is_keyed = True: Exit Function
    Set seen = CreateObject("Scripting.Dictionary")
    alike = True: counting = True
    With blocks(i)
        For r = .area.r0 + IIf(.headed, 1, 0) + .skip To .area.r1
            text = grids(.sheet).txt(r, .area.c0)
            If Len(text) > 0 Then
                If seen.Exists(text) Then Exit Function
                seen(text) = 1
                n = n + 1
                If grids(.sheet).kind(r, .area.c0) <> 2 Then
                    counting = False
                ElseIf counting Then
                    If n = 1 Then start = Val(text): counting = (start = 0 Or start = 1)
                    If Val(text) <> start + n - 1 Then counting = False
                End If
                If grids(.sheet).kind(r, .area.c1) <> 0 Then
                    If grids(.sheet).kind(r, .area.c1) <> grids(.sheet).kind(r, .area.c0) Then alike = False
                    If grids(.sheet).kind(r, .area.c1) = 2 And grids(.sheet).kind(r, .area.c0) = 2 Then both = both + 1
                End If
            End If
        Next r
    End With
    is_keyed = counting Or Not alike Or both * 2 < n Or n = 0
End Function

Private Function table_code(ByVal i As Long) As String
    Dim name As String, code As String, read As String, c As Long, b As Box
    name = blocks(i).name: b = blocks(i).area
    read = read_call(i, blocks(i).copied)
    Select Case blocks(i).kind
        Case "Table collection"
            table_code = collection_code(i)
        Case "Long text"
            table_code = name & " = xl(" & xl_range(blocks(i).sheet, column_name(b.c0) & b.r0) & ")" & vbLf & _
                "print(f""Text: " & name & " \nLength: {len(" & name & ")}\n"")" & vbLf
        Case "Value collection"
            table_code = name & " = pd.Series({" & vbLf & part_lines(i) & "}, name=" & py_text(blocks(i).heading) & ")" & vbLf & series_print(name)
        Case "List"
            If blocks(i).sideways Then
                code = "xl(" & xl_range(blocks(i).sheet, address_of(b.r1, b.c0, b.r1, b.c1)) & ").iloc[0]"
            Else
                code = read & IIf(blocks(i).headed, ".iloc[:, 0]", "[0]")
            End If
            table_code = name & " = " & code & vbLf & series_print(name)
        Case "Text"
            table_code = name & " = xl(" & block_range(i) & ")[0].dropna()" & vbLf & series_print(name)
        Case "Cross-tab"
            If blocks(i).head_col > 0 Then
                code = name & " = " & read_call(i) & vbLf & _
                    name & ".index = xl(" & xl_range(blocks(i).sheet, address_of(b.r0, blocks(i).head_col, b.r1, blocks(i).head_col)) & ")[0]" & vbLf
            ElseIf blocks(i).labels > 0 Then
                c = b.c0 + blocks(i).labels
                code = name & " = xl(" & xl_range(blocks(i).sheet, address_of(b.r0, c, b.r1, b.c1)) & ", headers=True)" & vbLf & _
                    name & ".index = xl(" & xl_range(blocks(i).sheet, address_of(b.r0 + 1, b.c0, b.r1, b.c0)) & ")[0]" & vbLf
            Else
                If blocks(i).headed Then code = name & " = " & read Else code = name & " = " & Left$(read, Len(read) - 1) & ", headers=True)"
                code = code & vbLf & name & " = " & name & ".set_index(" & name & ".columns[0])" & vbLf
            End If
            table_code = code & "print(f""Dataframe: " & name & " \nHeaders: {" & name & ".columns.values}\nIndex: {" & name & ".index.values}\n"")" & vbLf
        Case "Lookup"
            If blocks(i).sideways Then
                table_code = name & " = " & read & ".T.set_index(0)[1]" & vbLf & series_print(name)
                Exit Function
            End If
            table_code = name & " = " & read & vbLf
            If cols_of(b) = 1 And blocks(i).headed Then
                table_code = name & " = " & read & ".iloc[:, 0]" & vbLf & series_print(name)
            ElseIf (blocks(i).colour_key And blocks(i).copied = 0) Or cols_of(b) <> 2 Or Not is_keyed(i) Or _
                   grids(blocks(i).sheet).txt(b.r0, b.c0) = grids(blocks(i).sheet).txt(b.r0, b.c1) Then
                table_code = table_code & frame_print(name)
            Else
                table_code = table_code & name & " = " & name & ".set_index(" & name & ".columns[0]).iloc[:, 0]" & vbLf & series_print(name)
            End If
        Case Else
            If blocks(i).sideways Then read = read & turned(i)
            table_code = name & " = " & read & vbLf & frame_print(name)
    End Select
End Function

' xl() for one table, with its column names.
Private Function read_call(ByVal i As Long, Optional ByVal copied As Long = 0) As String
    Dim names() As String, k As Long, b As Box
    b = blocks(i).area
    With blocks(i)
        If Len(.head_names) > 0 Then                    ' made from several rows
            names = Split(.head_names, vbTab)
            For k = 0 To UBound(names): names(k) = py_text(names(k)): Next k
            read_call = "xl(" & xl_range(.sheet, address_of(b.r0 + 1 + .skip, b.c0, b.r1, b.c1), copied) & ").set_axis([" & Join(names, ", ") & "], axis=1)"
        ElseIf .head_row > 0 Then                       ' in a row that stands apart
            read_call = "xl(" & block_range(i, copied) & ").set_axis(xl(" & xl_range(.sheet, address_of(.head_row, b.c0, .head_row, b.c1)) & ").values[0], axis=1)"
        Else
            read_call = "xl(" & block_range(i, copied) & IIf(.headed And Not .sideways, ", headers=True", "") & ")"
            If .skip > 0 Then read_call = read_call & ".iloc[" & .skip & ":].reset_index(drop=True).infer_objects()"
        End If
        If .loose_rows Then read_call = read_call & ".dropna(how=""all"")"
    End With
End Function

' Records side by side become rows.
Private Function turned(ByVal i As Long) As String
    If blocks(i).field_names Then turned = ".set_index(0).T" Else turned = ".T"
    turned = turned & ".infer_objects()"
End Function

Private Function frame_print(ByVal name As String) As String
    frame_print = "print(f""Dataframe: " & name & " \nHeaders: {" & name & ".columns.values}\n"")" & vbLf
End Function

Private Function series_print(ByVal name As String) As String
    series_print = "print(f""Series: " & name & " \nName: {" & name & ".name}\n"")" & vbLf
End Function

Private Function map_call(ByVal i As Long, ByVal copied As Long) As String
    map_call = "XMap(xl(" & block_range(i, copied) & "), """ & column_name(blocks(i).area.c0) & blocks(i).area.r0 & """)"
End Function

' One dict line per table or map of a collection.
Private Function part_lines(ByVal i As Long, Optional ByVal copied As Long = 0) As String
    Dim parts() As Long, n As Long, k As Long, keys() As String, read As String
    Call list_parts(i, parts, n)
    Call put_in_reading_order(parts, n)
    Call part_keys(parts, n, keys)
    For k = 1 To n
        With blocks(parts(k))
            If is_map(blocks(i)) Then
                read = map_call(parts(k), copied)
            ElseIf .kind = "List" Or .kind = "Text" Then
                read = "xl(" & block_range(parts(k)) & IIf(.headed, ", headers=True).iloc[:, 0]", ")[0]")
            ElseIf .kind = "Value" Then
                read = "xl(" & xl_range(.sheet, column_name(.area.c0) & .area.r0) & ")"
            Else
                read = read_call(parts(k))
            End If
        End With
        part_lines = part_lines & "    " & py_text(keys(k)) & ": " & read & "," & vbLf
    Next k
End Function

' Sheet by sheet, then left to right and down.
Private Sub put_in_reading_order(ByRef parts() As Long, ByVal n As Long)
    Dim k As Long, j As Long, hold As Long, a As Box, b As Box
    For k = 2 To n
        hold = parts(k): a = blocks(hold).area
        For j = k - 1 To 1 Step -1
            b = blocks(parts(j)).area
            If blocks(parts(j)).sheet <> blocks(hold).sheet Then Exit For
            If b.r0 < a.r0 Or (b.r0 = a.r0 And b.c0 <= a.c0) Then Exit For
            parts(j + 1) = parts(j)
        Next j
        parts(j + 1) = hold
    Next k
End Sub

' Sheet names when each sheet has one, otherwise the titles above, otherwise the texts
' right above the first column, otherwise the label in the first cell of each coloured
' map, otherwise numbers.
Private Sub part_keys(ByRef parts() As Long, ByVal n As Long, ByRef keys() As String)
    Dim turn As Long, k As Long, j As Long, at As String, ok As Boolean, sheets As Boolean
    ReDim keys(1 To n)
    For k = 2 To n
        If blocks(parts(k)).sheet <> blocks(parts(1)).sheet Then sheets = True
    Next k
    For turn = 1 To 5
        ok = True
        For k = 1 To n
            keys(k) = IIf(sheets, grids(blocks(parts(k)).sheet).title, "")
            If turn = 2 Then keys(k) = Trim$(keys(k) & " " & title_of(parts(k), at))
            If turn = 3 Then
                at = text_above(parts(k))
                If Len(at) = 0 Then ok = False
                keys(k) = Trim$(keys(k) & " " & at)
            ElseIf turn = 4 Then
                keys(k) = Trim$(keys(k) & " " & label_of(parts(k)))
            ElseIf turn = 5 Then
                ok = True
                at = IIf(sheets, keys(k) & " ", "")
                keys(k) = at & k
            End If
            If Len(keys(k)) = 0 Then ok = False
            For j = 1 To k - 1
                If keys(j) = keys(k) Then ok = False: Exit For
            Next j
            If Not ok Then Exit For
        Next k
        If ok Then Exit Sub
    Next turn
End Sub

Private Function text_above(ByVal i As Long) As String
    Dim r As Long
    With blocks(i)
        For r = .area.r0 - 1 To IIf(.area.r0 > 2, .area.r0 - 2, 1) Step -1
            If grids(.sheet).kind(r, .area.c0) = 1 Then
                If Len(grids(.sheet).txt(r, .area.c0)) <= LONGEST_TITLE And Not in_other_block(i, r, .area.c0) Then text_above = grids(.sheet).txt(r, .area.c0)
                Exit Function
            End If
        Next r
    End With
End Function

Private Function label_of(ByVal i As Long) As String
    With blocks(i)
        If .kind <> "Map" Or .area.r0 = .area.r1 Then Exit Function
        If values_in(i) < 0.05 Then label_of = grids(.sheet).txt(.area.r0, .area.c0)
    End With
End Function

Private Function collection_code(ByVal i As Long) As String
    Dim parts() As Long, n As Long, outer As String, inner As String, name As String, series As Boolean, c As Long, text As String, turn As String
    name = blocks(i).name
    Call list_parts(i, parts, n)
    series = blocks(parts(1)).kind = "List" Or blocks(parts(1)).kind = "Text"
    outer = shared_word(i, IIf(blocks(parts(n)).sheet = blocks(parts(1)).sheet, "group", "sheet")): inner = "row"
    If blocks(parts(1)).sideways Then turn = "{k: v" & turned(parts(1)) & " for k, v in " & name & ".items()}" Else turn = name
    With blocks(parts(1))                   ' pandas refuses a column name the table already has
        For c = .area.c0 To .area.c1
            text = grids(.sheet).txt(.area.r0, c)
            If text = outer Then outer = outer & "_key"
            If text = inner Then inner = inner & "_n"
        Next c
    End With
    collection_code = name & " = {" & vbLf & part_lines(i) & "}" & vbLf & _
        name & " = pd.concat(" & turn & ", names=[""" & outer & """, """ & inner & """])" & IIf(series, "", ".reset_index()") & vbLf & _
        IIf(series, series_print(name), frame_print(name))
End Function

' "Day 1", "Day 2", "Day 3" are days; without a word they share, the keys are what otherwise says.
Private Function shared_word(ByVal i As Long, ByVal otherwise As String) As String
    Dim parts() As Long, n As Long, k As Long, p As Long, keys() As String, word As String
    shared_word = otherwise
    Call list_parts(i, parts, n)
    Call put_in_reading_order(parts, n)
    Call part_keys(parts, n, keys)
    For k = 1 To n                              ' "Area 1" and "Area1" are both an area
        p = 1
        Do While p <= Len(keys(k)) And Not Mid$(keys(k), p, 1) Like "#": p = p + 1: Loop
        If p < 2 Or p > Len(keys(k)) Then Exit Function
        If k = 1 Then word = RTrim$(Left$(keys(k), p - 1))
        If RTrim$(Left$(keys(k), p - 1)) <> word Then Exit Function
    Next k
    word = LCase$(word)
    If Len(word) >= 3 And Not word Like "*[!a-z]*" And word <> otherwise And word <> "sheet" Then shared_word = word
End Function

' The last print of a cell has no blank line after it.
Private Function without_last_gap(ByVal code As String) As String
    Do While Right$(code, 1) = vbLf: code = Left$(code, Len(code) - 1): Loop
    If Right$(code, 4) = "\n"")" Then code = Left$(code, Len(code) - 4) & """)"
    without_last_gap = code
End Function

' === The cells ================================================================

' What is too long for one cell goes on in the next cell to the right. Python cells run
' left to right and then down, so it is ready before Level 1.
Public Sub write_setup_code(ByVal target As Range)
    Dim k As Long, i As Long, turn As Long, code As String, more As String, cell As Range, n As Long
    Set cell = target
    code = "#Setup Data" & vbLf
    For k = 1 To order_count
        i = order(k)
        If is_loaded(blocks(i)) And blocks(i).level <= 0 Then
            For turn = 1 To 2                       ' the block, and then the fills of a map
                If turn = 1 Then more = load_code(i) Else more = fill_code(i)
                If Len(more) > 0 Then
                    more = vbLf & more
                    If Len(Replace(code & more, """", """""")) > CELL_LIMIT And n > 0 Then
                        Call write_yellow_cell(cell, code)
                        Set cell = cell.Offset(0, 1)
                        code = "#Setup Data, continued" & vbLf
                    End If
                    code = code & more
                    n = n + 1
                    blocks(i).loaded_in = cell.Worksheet.name & "!" & cell.Address(False, False)
                End If
            Next turn
        End If
    Next k
    If n = 0 Then code = code & vbLf & "print(""No tables or maps found"")"
    more = nums_line(target.Worksheet.Parent)       ' a comment: the number words are loaded only when wanted
    If Len(more) > 0 Then code = without_last_gap(code) & vbLf & vbLf & more
    Call write_yellow_cell(cell, code)
End Sub

Private Sub write_yellow_cell(ByVal cell As Range, ByVal code As String)
    write_python_cell cell, without_last_gap(code), True
    cell.Interior.Color = RGB(255, 255, 0)
End Sub

Public Function inline_code(ByVal level As Long) As String
    Dim k As Long
    For k = 1 To order_count
        If blocks(order(k)).level = level And is_loaded(blocks(order(k))) Then
            If Len(load_code(order(k))) > 0 Then inline_code = inline_code & load_code(order(k)) & vbLf
            If Len(fill_code(order(k))) > 0 Then inline_code = inline_code & fill_code(order(k)) & vbLf
            blocks(order(k)).loaded_in = level_sheet_name(level) & "!" & level_cell(level)
        End If
    Next k
End Function

' === The _blocks sheet ========================================================

Public Sub write_blocks_sheet()
    Dim ws As Worksheet, rows() As Variant, n As Long, k As Long, b As Box, widths As Variant
    On Error GoTo ErrorHandler
    If SheetExists(attempt_workbook, own_name("_blocks")) Then attempt_workbook.Worksheets(own_name("_blocks")).Delete
    Set ws = attempt_workbook.Worksheets.Add(After:=attempt_workbook.Sheets(attempt_workbook.Sheets.count))
    ws.name = own_name("_blocks")
    ReDim rows(0 To number_of_levels + order_count, 1 To 9)
    Call put_row(rows, 0, "Sheet", "Range", "Type", "Scope", "Name", "Loaded in", "Attributes", "Name from", "Confidence")
    For k = 1 To number_of_levels
        b = level_box(k)
        If b.r0 > 0 And b.c1 > 0 Then
            n = n + 1
            Call put_row(rows, n, level_sheet_name(k), address_of(b.r0, b.c0, b.r1, b.c1), "Level table", "Level " & k, "", _
                         level_sheet_name(k) & "!" & level_cell(k), level_note(k), "input headers", "ok")
        End If
    Next k
    For k = 1 To order_count
        n = n + 1
        With blocks(order(k))
            Call put_row(rows, n, grids(.sheet).title, address_of(.area.r0, .area.c0, .area.r1, .area.c1), .kind, _
                Choose(Sgn(.level) + 2, "Intro", "Whole case", "In-line, Level " & .level), .name, .loaded_in, _
                details(order(k)), .name_from, IIf(Len(.unsure) > 0, "uncertain", "ok"))
        End With
    Next k
    ws.Range("A:I").NumberFormat = "@"              ' a sheet named 1 stays a name
    ws.Range("A1").Resize(UBound(rows, 1) + 1, 9).value = rows
    Call write_legend(ws, UBound(rows, 1) + 3)
    ws.Range("A1:I1").Font.Bold = True
    ws.Range("A1:I1").Interior.Color = RGB(217, 217, 217)
    widths = Array(16, 12, 16, 17, 16, 14, 86, 20, 12)
    For k = 0 To 8: ws.Columns(k + 1).ColumnWidth = widths(k): Next k
    ws.Visible = xlSheetHidden
    Exit Sub
ErrorHandler:
    Call LogError(Err.Number, Err.Description, "write_blocks_sheet")
End Sub

' What was written for each fill, under the blocks
Private Sub write_legend(ByVal ws As Worksheet, ByVal top As Long)
    Dim lines As Collection, rows() As Variant, k As Long, j As Long
    Set lines = legend_rows()
    If lines.count = 0 Then Exit Sub
    ReDim rows(1 To lines.count, 1 To 4)
    For k = 1 To lines.count
        For j = 0 To 3: rows(k, j + 1) = lines(k)(j): Next j
    Next k
    ws.Cells(top, 1).value = "Colour legend"
    ws.Cells(top + 1, 1).Resize(1, 4).value = Array("Map", "Fill", "Written in the copy", "Cells")
    ws.Cells(top, 1).Resize(2, 4).Font.Bold = True
    ws.Cells(top + 2, 4).Resize(lines.count, 1).NumberFormat = "General"
    ws.Cells(top + 2, 1).Resize(lines.count, 4).value = rows
End Sub

Private Sub put_row(ByRef rows() As Variant, ByVal n As Long, ParamArray items() As Variant)
    Dim k As Long
    For k = 0 To UBound(items): rows(n, k + 1) = items(k): Next k
End Sub

Private Function details(ByVal i As Long) As String
    Dim parts() As Long, n As Long, k As Long, text As String, fills As Long
    With blocks(i)
        text = rows_of(.area) - IIf(.headed, 1, 0) - .skip & " rows x " & cols_of(.area) & " columns"
        If .count > 0 Then
            Call list_parts(i, parts, n)
            text = n & " blocks: "
            For k = 1 To n
                If Len(text) < 8000 Then text = text & IIf(k > 1, ", ", "") & range_text(parts(k))
            Next k
            If Len(text) >= 8000 Then text = text & ", ..."
        ElseIf .kind = "Map" Then
            fills = fills_in(i)
            If values_in(i) < 0.05 Then
                text = "fill map, " & text & ", " & fills & " fills"
            Else
                text = "value map, " & text & IIf(fills > 0, ", " & fills & " fills", "")
            End If
        ElseIf is_loaded(blocks(i)) Then
            If .head_row > 0 Then k = .head_row Else k = .area.r0
            text = IIf(.headed Or .head_row > 0, "header row " & k, "no header row") & ", " & text
            If .skip > 0 Then text = text & ", " & .skip + 1 & " header rows"
            If .sideways Then text = text & ", the records stand side by side"
            If .head_col > 0 Then text = text & ", row labels in " & address_of(.area.r0, .head_col, .area.r1, .head_col)
            If .labels > 0 Then text = text & ", row labels in " & address_of(.area.r0 + 1, .area.c0, .area.r1, .area.c0)
        End If
        If Len(.fill_name) > 0 Then
            text = text & IIf(.no_values, "; no cell holds a value, so only its fills are loaded, as ", "; its fills are loaded as ") & .fill_name & _
                   ", from the fills copy of the sheet"
        ElseIf .copied > 0 Then
            text = text & "; from the fills copy of the sheet"
        End If
        If Len(.colours) > 0 Then text = text & "; " & .colours
        If Len(.note) > 0 Then text = text & "; " & .note
        If Len(.unsure) > 0 And .unsure <> .note Then text = text & "; " & .unsure
    End With
    details = text
End Function

Private Function fills_in(ByVal i As Long) As Long
    Dim kinds As Object, r As Long, c As Long, last As Long
    Set kinds = CreateObject("Scripting.Dictionary")
    With blocks(i)
        For c = .area.c0 To .area.c1
            For r = .area.r0 To .area.r1
                If grids(.sheet).fill(r, c) <> last Then
                    last = grids(.sheet).fill(r, c)
                    If last <> 0 Then kinds(last) = 1
                End If
            Next r
        Next c
    End With
    fills_in = kinds.count
End Function
