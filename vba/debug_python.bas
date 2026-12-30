Attribute VB_Name = "debug_python"
'==============================================================================
' debug_python  -  Ctrl+Shift+Q on a Python cell writes a debug copy of it above.
'
'   DebugPython   The macro. The copy goes in the first empty cell straight up, or
'                 replaces the debug copy it meets on the way.
'   debug_code    The copy as text: the code in a try block that prints the traceback,
'                 with a print after each assignment, before each return, and at the
'                 start of every turn of a for loop.
'
' Every line a copy prints starts with a symbol, so the output can be scanned: a person
' for the line as typed, a computer for the same line with its values, two arrows in a
' circle for a turn of a for loop, a no-entry sign for an error and a chequered flag for
' an answer. The kit's xdebug has print.t, print.v and print.f for the first three, and
' ANSWER_FLAG and ERROR_SIGN in python_cells are the other two. A typed line always has a
' values line: when no part of it can be shown as a value, an assignment still shows the
' new value of its target and a return shows what it returns.
'
' The prints go inside every function the cell defines, and nowhere else. The line that
' plays all the games is commented out.
' A bonus cell is one whole solve with no function around it, so there the prints go on
' every line, as if the cell were the body of a level function, and its last line, which
' is its answer, is printed the way a level prints its example. Nothing is commented out
' in a bonus: it has no example to fall back on, and it may need every game of a level
' function pasted into it. xdebug keeps such a function from using up the prints.
' The rules are in REQUIREMENTS.md, "Debug copies".
'
' The kit's xdebug gives the copy a print that stops after 500 lines and goes quiet for a
' helper that prints very often, and it puts every variable back when the copy is done.
'
' An added print must never fail or change an answer. So a part of a line is only
' evaluated again when the line itself always evaluates it, and a call never is.
'
' The shortcut is the VB_Invoke_Func line under "Public Sub DebugPython". The VBA
' editor hides that line and keeps it. A capital Q means Ctrl+Shift+Q.
'==============================================================================
Option Explicit

Private Const COPY_MARK As String = "#Debug copy of "
Private Const STEP_IN As String = "    "

Private Enum TokenKind
    IS_NAME = 1
    IS_NUMBER
    IS_TEXT
    IS_SIGN
    IS_COMMENT
    IS_LINE_END
End Enum

Private Type Token
    kind As TokenKind
    txt As String
    first As Long           ' position in source
    last As Long
    depth As Long           ' open brackets around it; a bracket has the depth outside it
End Type

Private Const KEYWORDS As String = " and as assert async await break class continue def del elif else except finally for from global if import in is lambda nonlocal not or pass raise return try while with yield True False None "
Private Const BLOCK_WORDS As String = " if elif else for while with try except finally def class async "
Private Const MODULES As String = " np pd math re itertools functools collections heapq random datetime string statistics fractions operator bisect sys time copy json "
Private Const BUILT_IN As String = " abs all any bool chr dict divmod enumerate filter float frozenset hash hex int isinstance iter len list map max min next object ord pow print range repr reversed round set sorted str sum tuple type zip Exception ValueError "
Private Const SAFE_CALLS As String = " abs bool chr float int len max min ord pow round str xround xcol "
Private Const TAKING_CALLS As String = " next pop popitem popleft heappop heappushpop heapreplace "
Private Const STATEMENT_WORDS As String = " assert async break class continue def del elif else except finally for from global if import nonlocal pass raise return try while with yield "
Private Const NOT_A_BONUS As String = "|setup|solve|example|game|othergames|debugcopy|"   ' how the other cells' headings start
Private Const ANSWER_NAME As String = "bonus_answer"
Private Const RETURN_NAME As String = "_ret"            ' what a return is about to give back

Private source As String
Private tokens() As Token
Private token_count As Long
Private result As String
Private only_results As Boolean         ' the short form, for code that gets too long
Private own_functions As String         ' names of the functions in the cell
Private bound_names As String           ' names that exist only inside a comprehension or lambda
Private shown_parts As Long             ' what the last call of with_values put in curly brackets
Private shown_lookups As Long

Public Sub DebugPython()
Attribute DebugPython.VB_Description = "Writes a debug copy of the selected Python cell above it"
Attribute DebugPython.VB_ProcData.VB_Invoke_Func = "Q\n14"
    Dim home As Range, place As Range, code As String, told As String

    On Error GoTo failed
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set home = ActiveCell
    If Len(read_python_cell(home)) = 0 Then
        If home.HasSpill Then Set home = home.SpillParent      ' one of its answers is selected
    End If
    code = read_python_cell(home)
    If Len(code) = 0 Then
        told = "Select a cell with Python first."
    ElseIf Left$(code, Len(COPY_MARK)) = COPY_MARK Then
        told = "This is a debug copy. Select the cell with your own code."
    Else
        Set place = place_above(home)
        If place Is Nothing Then
            told = "There is no empty cell above " & home.Address(False, False) & "."
        Else
            If place.NumberFormat = "@" Then place.NumberFormat = "General"
            write_python_cell place, debug_code(code, home.Address(False, False))
        End If
    End If
    If Len(told) > 0 Then MsgBox told, vbInformation, "DebugPython"
    Exit Sub
failed:
    MsgBox "No debug copy was made. " & Err.Description, vbExclamation, "DebugPython"
End Sub

Private Function place_above(ByVal home As Range) As Range
    Dim r As Long, cell As Range
    For r = home.Row - 1 To 1 Step -1
        Set cell = home.Worksheet.Cells(r, home.Column)
        If Left$(read_python_cell(cell), Len(COPY_MARK)) = COPY_MARK Then
            Set place_above = cell
            Exit Function
        End If
        If Len(cell.Formula2) = 0 And Not cell.MergeCells Then
            If Not cell.HasSpill Then
                Set place_above = cell
                Exit Function
            End If
        End If
    Next r
End Function

Public Function debug_code(ByVal code As String, Optional ByVal home As String = "") As String
    Dim made As String
    made = build_copy(code, home, False)
    If Len(made) + Len(made) - Len(Replace(made, """", "")) > PY_FORMULA_LIMIT - 20 Then
        made = build_copy(code, home, True)
    End If
    debug_code = made
End Function

Private Function build_copy(ByVal code As String, ByVal home As String, ByVal short_form As Boolean) As String
    Dim t As Long, line_end As Long, indent As String, inside As Boolean, inside_width As Long
    Dim level_only As Boolean, dropped As String, text As String, games_off As Boolean
    Dim whole As Boolean, label As String, answer_at As Long, plays As Boolean

    source = Replace(code, vbCrLf, vbLf)
    Do While Right$(source, 1) = vbLf
        source = Left$(source, Len(source) - 1)
    Loop
    only_results = short_form
    read_tokens
    level_only = find_functions()
    whole = is_bonus_cell(label)
    If whole Then answer_at = answer_line()

    result = COPY_MARK & home & IIf(short_form, " (only results, the full copy is too long)", "") & vbLf & _
             "import traceback" & vbLf & vbLf & "print = xdebug(globals()" & IIf(whole, ", True", "") & ")" & vbLf & "try:" & vbLf
    t = 1
    Do While t <= token_count
        line_end = t
        Do While tokens(line_end).kind <> IS_LINE_END
            line_end = line_end + 1
        Loop
        If line_end = t Then
            result = result & vbLf
        Else
            indent = indent_of(tokens(t).first)
            If inside And tokens(t).kind <> IS_COMMENT And Len(indent) <= inside_width Then inside = False
            If Not inside And tokens(t).txt = "def" Then
                inside = True
                inside_width = Len(indent)
            End If
            If tokens(t).kind = IS_COMMENT And Len(indent) = 0 And Not whole Then
                If LCase$(Replace(tokens(t).txt, " ", "")) = LCase$(Replace(OTHER_GAMES, " ", "")) Then games_off = True
            End If
            plays = False
            If Not whole And Not ((inside Or games_off) And tokens(t).kind <> IS_COMMENT) Then
                plays = plays_all_games(t, line_end - 1, level_only, dropped) And Len(indent) = 0
            End If
            If inside And tokens(t).kind <> IS_COMMENT Then
                write_statements t, line_end - 1, indent
            ElseIf games_off And tokens(t).kind <> IS_COMMENT Then
                ' the part of a level cell that plays the games: a debug copy shows the example only
                text = source_text(tokens(t).first, tokens(line_end).first - 1, "")
                result = result & STEP_IN & "# " & indent & Replace(text, vbLf, vbLf & STEP_IN & "# ") & vbLf
            ElseIf plays Then
                text = source_text(tokens(t).first, tokens(line_end).first - 1, "")
                result = result & STEP_IN & "# " & Replace(text, vbLf, vbLf & STEP_IN & "# ") & vbLf
            ElseIf whole And t = answer_at Then
                write_answer t, line_end - 1, label
            ElseIf whole And tokens(t).kind <> IS_COMMENT Then
                write_statements t, line_end - 1, indent
            Else
                result = result & STEP_IN & indent & source_text(tokens(t).first, tokens(line_end).first - 1, STEP_IN) & vbLf
            End If
        End If
        t = line_end + 1
    Loop
    If Not has_statement() Then result = result & STEP_IN & "pass" & vbLf
    build_copy = result & vbLf & "except Exception:" & vbLf & _
                 STEP_IN & "err_msg = traceback.format_exc()" & vbLf & STEP_IN & "print('" & ERROR_SIGN & " ' + err_msg)" & vbLf & _
                 "finally:" & vbLf & STEP_IN & "print.restore()"
End Function

'------------------------------------------------------------------------------
' Reading the code
'------------------------------------------------------------------------------
Private Sub read_tokens()
    Dim p As Long, e As Long, n As Long, c As String, depth As Long

    n = Len(source)
    token_count = 0
    ReDim tokens(1 To n + 2)
    p = 1
    Do While p <= n
        c = Mid$(source, p, 1)
        e = p
        If c = vbLf Then
            If depth = 0 Then add_token IS_LINE_END, p, p, 0
        ElseIf c = "\" And Mid$(source, p + 1, 1) = vbLf Then
            e = p + 1
        ElseIf c = " " Or c = vbTab Or c = vbCr Or c = ChrW$(160) Then
        ElseIf c = "#" Then
            e = InStr(p, source, vbLf) - 1
            If e < p Then e = n
            add_token IS_COMMENT, p, e, depth
        ElseIf text_start(p) > 0 Then
            e = text_end(text_start(p), is_format_text(p))
            add_token IS_TEXT, p, e, depth
        ElseIf c Like "#" Or (c = "." And Mid$(source, p + 1, 1) Like "#") Then
            Do While e < n
                If Mid$(source, e + 1, 1) Like "[0-9A-Za-z_.]" Then
                    e = e + 1
                ElseIf Mid$(source, e + 1, 1) Like "[+-]" And Mid$(source, e, 1) Like "[eE]" _
                       And Not LCase$(Mid$(source, p, 2)) = "0x" Then
                    e = e + 1
                Else
                    Exit Do
                End If
            Loop
            add_token IS_NUMBER, p, e, depth
        ElseIf is_name_letter(c) Then
            Do While e < n
                If Not is_name_letter(Mid$(source, e + 1, 1)) Then Exit Do
                e = e + 1
            Loop
            add_token IS_NAME, p, e, depth
        Else
            e = p + sign_length(p) - 1
            If InStr(")]}", c) > 0 And depth > 0 Then depth = depth - 1
            add_token IS_SIGN, p, e, depth
            If InStr("([{", c) > 0 Then depth = depth + 1
        End If
        p = e + 1
    Loop
    add_token IS_LINE_END, n + 1, n + 1, 0
End Sub

Private Sub add_token(ByVal kind As TokenKind, ByVal first As Long, ByVal last As Long, ByVal depth As Long)
    token_count = token_count + 1
    With tokens(token_count)
        .kind = kind
        .first = first
        .last = last
        .depth = depth
        .txt = Mid$(source, first, last - first + 1)
    End With
End Sub

Private Function is_name_letter(ByVal c As String) As Boolean
    is_name_letter = c Like "[0-9A-Za-z_]" Or AscW(c) > 160 Or AscW(c) < 0
End Function

Private Function sign_length(ByVal p As Long) As Long
    Select Case Mid$(source, p, 3)
        Case "**=", "//=", ">>=", "<<=", "...": sign_length = 3: Exit Function
    End Select
    Select Case Mid$(source, p, 2)
        Case "==", "!=", "<=", ">=", "->", ":=", "+=", "-=", "*=", "/=", "%=", "&=", "|=", "^=", "@=", "**", "//", "<<", ">>"
            sign_length = 2
        Case Else
            sign_length = 1
    End Select
End Function

' Where the opening quote is, when a text starts at p: "..", r"..", f'..', rb"..". 0 when none does.
Private Function text_start(ByVal p As Long) As Long
    Dim i As Long, c As String
    For i = p To p + 2
        c = Mid$(source, i, 1)
        If c = """" Or c = "'" Then
            text_start = i
            Exit Function
        End If
        If Len(c) = 0 Then Exit Function
        If InStr("rbfuRBFU", c) = 0 Then Exit Function
    Next i
End Function

Private Function is_format_text(ByVal p As Long) As Boolean
    is_format_text = InStr(LCase$(Mid$(source, p, text_start(p) - p)), "f") > 0
End Function

' The closing quote of the text that opens at p. In an f-string the curly brackets can
' hold texts of their own, with the same quotes.
Private Function text_end(ByVal p As Long, ByVal formatted As Boolean) As Long
    Dim quote As String, i As Long, n As Long, c As String, curly As Long
    n = Len(source)
    quote = Mid$(source, p, 1)
    If Mid$(source, p, 3) = String$(3, quote) Then quote = String$(3, quote)
    i = p + Len(quote)
    Do While i <= n
        c = Mid$(source, i, 1)
        If curly > 0 Then
            If c = """" Or c = "'" Then
                i = text_end(i, False)
            ElseIf c = "{" Then
                curly = curly + 1
            ElseIf c = "}" Then
                curly = curly - 1
            End If
        ElseIf c = "\" Then
            i = i + 1
        ElseIf Mid$(source, i, Len(quote)) = quote Then
            text_end = i + Len(quote) - 1
            Exit Function
        ElseIf c = vbLf And Len(quote) = 1 Then
            text_end = i - 1                            ' a quote that is never closed
            Exit Function
        ElseIf formatted And c = "{" Then
            If Mid$(source, i + 1, 1) = "{" Then i = i + 1 Else curly = 1
        End If
        i = i + 1
    Loop
    text_end = n
End Function

' Lists the cell's own functions. True when one of them is a level function.
Private Function find_functions() As Boolean
    Dim t As Long
    own_functions = " "
    For t = 1 To token_count - 1
        If tokens(t).txt = "def" And tokens(t + 1).kind = IS_NAME Then
            own_functions = own_functions & tokens(t + 1).txt & " "
            If is_level_name(tokens(t + 1).txt) Then find_functions = True
        End If
    Next t
End Function

Private Function is_level_name(ByVal word As String) As Boolean
    is_level_name = word Like "l#" Or word Like "l##"
End Function

'------------------------------------------------------------------------------
' Bonus cells
'------------------------------------------------------------------------------
' A bonus cell starts with its name as a comment, the way Setup writes it: #Bonus A,
' #Trivia 3, #Side Quest 1. So a cell is a bonus when its first line is a comment that
' is not the heading of another kind of cell. A heading with "bonus" or "trivia" in it
' is always one, and one with "level" in it, such as #Better Level 1, never is. label
' gets the name.
Private Function is_bonus_cell(ByRef label As String) As Boolean
    Dim t As Long, text As String, words() As String, i As Long
    t = 1
    Do While t < token_count And tokens(t).kind = IS_LINE_END
        t = t + 1
    Loop
    If tokens(t).kind <> IS_COMMENT Then Exit Function
    If Len(indent_of(tokens(t).first)) > 0 Then Exit Function
    label = tokens(t).txt
    Do While Left$(label, 1) = "#" Or Left$(label, 1) = " "
        label = Mid$(label, 2)
    Loop
    label = Trim$(label)
    If Len(label) = 0 Then Exit Function
    text = LCase$(Replace(label, " ", ""))
    words = Split(Mid$(NOT_A_BONUS, 2, Len(NOT_A_BONUS) - 2), "|")
    For i = 0 To UBound(words)
        If Left$(text, Len(words(i))) = words(i) Then Exit Function
    Next i
    is_bonus_cell = InStr(text, "bonus") > 0 Or InStr(text, "trivia") > 0 Or InStr(text, "level") = 0
End Function

' The first token of the bonus's last line, when that line is its answer: an expression
' on its own. 0 when there is none.
Private Function answer_line() As Long
    Dim t As Long, line_end As Long, last As Long, last_end As Long
    t = 1
    Do While t <= token_count
        line_end = t
        Do While tokens(line_end).kind <> IS_LINE_END
            line_end = line_end + 1
        Loop
        If line_end > t And tokens(t).kind <> IS_COMMENT Then
            last = t
            last_end = line_end - 1
        End If
        t = line_end + 1
    Loop
    If last = 0 Then Exit Function
    If Len(indent_of(tokens(last).first)) > 0 Then Exit Function
    If is_expression(last, last_end) Then answer_line = last
End Function

' True for a line that is only a value, such as total or max(scores) - 1. Not for an
' assignment, a statement such as import or del, the start of a block, or a print.
Private Function is_expression(ByVal t1 As Long, ByVal t2 As Long) As Boolean
    Dim t As Long, sign As String
    If tokens(t2).kind = IS_COMMENT Then t2 = t2 - 1
    If t2 < t1 Then Exit Function
    If tokens(t1).kind = IS_NAME Then
        If has(STATEMENT_WORDS, tokens(t1).txt) Then Exit Function
        If tokens(t1).txt = "print" And t1 < t2 Then
            If tokens(t1 + 1).txt = "(" Then Exit Function
        End If
    End If
    If tokens(t1).txt = "@" Or (tokens(t2).txt = ":" And tokens(t2).kind = IS_SIGN) Then Exit Function
    For t = t1 To t2
        If tokens(t).depth = 0 And tokens(t).kind = IS_SIGN Then
            sign = tokens(t).txt
            If sign = "=" Or sign = ";" Then Exit Function
            If Len(sign) > 1 And Right$(sign, 1) = "=" And InStr("== != <= >= :=", sign) = 0 Then Exit Function
        End If
    Next t
    is_expression = True
End Function

' The bonus's answer line. The copy runs inside try, where a value on a line of its own
' shows nowhere, so the value gets a name and a print, like the example of a level.
Private Sub write_answer(ByVal t1 As Long, ByVal t2 As Long, ByVal label As String)
    Dim last As Long, values As String
    last = t2
    If tokens(last).kind = IS_COMMENT Then last = last - 1
    If Not only_results Then
        write_line "", typed_print(code_text(t1, last))
        find_bound_names t1, last
        values = with_values(t1, last, is_conditional(t1, last), True)
        If shown_parts > 0 Then write_line "", values_print(values)
    End If
    write_line "", ANSWER_NAME & " = " & source_text(tokens(t1).first, tokens(t2).last, STEP_IN)
    write_line "", "print(f'" & ANSWER_FLAG & " " & quoted(label, True) & " Answer: {" & ANSWER_NAME & "}')"
End Sub

Private Function has_statement() As Boolean
    Dim lines() As String, i As Long, text As String, body As Boolean
    lines = Split(result, vbLf)
    For i = 0 To UBound(lines)
        text = Trim$(lines(i))
        If body And Len(text) > 0 And Left$(text, 1) <> "#" Then has_statement = True
        If lines(i) = "try:" Then body = True
    Next i
End Function

Private Function indent_of(ByVal p As Long) As String
    Dim start As Long
    If p > 1 Then start = InStrRev(source, vbLf, p - 1)
    indent_of = Mid$(source, start + 1, p - start - 1)
End Function

' The code from one position to another, with its next lines moved in. Lines inside a
' text stay where they are, because their spaces are part of the text.
Private Function source_text(ByVal first As Long, ByVal last As Long, ByVal move_in As String) As String
    Dim t As Long, p As Long, text As String, found As Long
    If InStr(Mid$(source, first, last - first + 1), vbLf) = 0 Or Len(move_in) = 0 Then
        source_text = Mid$(source, first, last - first + 1)
        Exit Function
    End If
    p = first
    For t = 1 To token_count
        If tokens(t).kind = IS_TEXT And tokens(t).first >= first And tokens(t).last <= last Then
            found = tokens(t).first
            text = text & Replace(Mid$(source, p, found - p), vbLf, vbLf & move_in) & tokens(t).txt
            p = tokens(t).last + 1
        End If
    Next t
    source_text = text & Replace(Mid$(source, p, last - p + 1), vbLf, vbLf & move_in)
End Function

'------------------------------------------------------------------------------
' The line that plays all the games
'------------------------------------------------------------------------------
' True for a line such as ans5 = [l5(x) for x in games5], and for a later line that
' uses its result. Names it makes are added to dropped. Not for a line that prepares
' something for the level, such as goods["Cost"] = [cost(x) for x in goods["Name"]].
Private Function plays_all_games(ByVal t1 As Long, ByVal t2 As Long, ByVal level_only As Boolean, _
                                 ByRef dropped As String) As Boolean
    Dim t As Long, loops As Boolean, plays As Boolean, equals As Long, word As String
    If Len(Trim$(own_functions)) = 0 Or tokens(t1).kind = IS_COMMENT Then Exit Function
    If has(BLOCK_WORDS, tokens(t1).txt) Or tokens(t1).txt = "@" Then Exit Function
    For t = t1 To t2
        word = tokens(t).txt
        If tokens(t).kind = IS_NAME Then
            If has(dropped, word) Then plays_all_games = True
            If word = "for" And tokens(t).depth > 0 Then loops = True
            If has(own_functions, word) And tokens(t + 1).txt = "(" Then
                If is_level_name(word) Or Not level_only Then plays = True
            End If
        ElseIf word = "=" And tokens(t).depth = 0 Then
            equals = t
        End If
    Next t
    If equals > t1 And Not level_only Then
        If tokens(equals - 1).txt = "]" Then plays = False
    End If
    If tokens(t1).txt <> "print" And loops Then
        If plays Or (tokens(t1).txt = "[" And t2 + 1 = token_count) Then plays_all_games = True
    End If
    If plays_all_games Then
        For t = t1 To equals - 1
            If tokens(t).kind = IS_NAME Then dropped = dropped & " " & tokens(t).txt & " "
        Next t
    End If
End Function

Private Function has(ByVal words As String, ByVal word As String) As Boolean
    has = InStr(1, words, " " & word & " ", vbBinaryCompare) > 0
End Function

'------------------------------------------------------------------------------
' The prints
'------------------------------------------------------------------------------
' Writes one line of the code. "if x: y = 1" and "a = 1; b = 2" are split, so that each
' print stands under the same condition as its statement.
Private Sub write_statements(ByVal t1 As Long, ByVal t2 As Long, ByVal indent As String)
    Dim t As Long, start As Long, lambdas As Long, is_block As Boolean, after_case As String

    is_block = has(BLOCK_WORDS, tokens(t1).txt)
    If tokens(t1).txt = "case" And t2 > t1 Then
        after_case = tokens(t1 + 1).txt
        is_block = Not (after_case Like "*=" Or after_case = "." Or after_case = "," Or after_case = ":")
    End If
    start = t1
    For t = t1 To t2
        If tokens(t).depth = 0 And tokens(t).kind <> IS_TEXT And tokens(t).kind <> IS_COMMENT Then
            Select Case tokens(t).txt
                Case "lambda"
                    lambdas = lambdas + 1
                Case ":"
                    If lambdas > 0 Then
                        lambdas = lambdas - 1
                    ElseIf is_block Then
                        is_block = False
                        If t < t2 Then
                            If tokens(t + 1).kind <> IS_COMMENT Then
                                write_line indent, source_text(tokens(start).first, tokens(t).last, STEP_IN)
                                indent = indent & STEP_IN
                                If start = t1 Then write_loop_prints t1, t, indent
                                start = t + 1
                            End If
                        End If
                    End If
                Case ";"
                    If t > start Then write_statement start, t - 1, indent
                    start = t + 1
            End Select
        End If
    Next t
    If start <= t2 Then write_statement start, t2, indent
End Sub

' The print of a line as typed, and of a line with its values. values is ready for an
' f-string: what with_values and quoted(, True) give.
Private Function typed_print(ByVal code As String) As String
    typed_print = "print.t('" & quoted(code, False) & "')"
End Function

Private Function values_print(ByVal values As String) As String
    values_print = "print.v(f'" & values & "')"
End Function

Private Sub write_line(ByVal indent As String, ByVal text As String)
    If Len(text) > 0 Then result = result & STEP_IN & indent & text & vbLf
End Sub

Private Sub write_statement(ByVal t1 As Long, ByVal t2 As Long, ByVal indent As String)
    Dim last As Long, t As Long, equals As Long, changes As Long, colon As Long, target_end As Long
    Dim code As String, text As String, values As String, target As String, target_value As String
    Dim sign As String, before1 As String, before2 As String, after1 As String, after2 As String, can_fail As Boolean

    last = t2
    If tokens(last).kind = IS_COMMENT Then last = last - 1
    text = source_text(tokens(t1).first, tokens(t2).last, STEP_IN)
    If last >= t1 Then
        code = typed_print(code_text(t1, last))
        find_bound_names t1, last
        If tokens(t1).txt = "return" Then
            If last > t1 Then values = with_values(t1 + 1, last, is_conditional(t1 + 1, last), True)
            If only_results Then
                before1 = IIf(shown_parts > 0 And last > t1, values_print("return " & values), "")
            Else
                before1 = code
                If last = t1 Then
                    before2 = values_print("return None")
                ElseIf shown_parts > 0 Then
                    before2 = values_print(values)
                Else
                    ' No part of the line can be shown before it runs, so show what it gives back
                    text = RETURN_NAME & " = " & source_text(tokens(t1 + 1).first, tokens(t2).last, STEP_IN)
                    after1 = values_print("return {" & RETURN_NAME & "}")
                    after2 = "return " & RETURN_NAME
                End If
            End If
        ElseIf Not has(BLOCK_WORDS, tokens(t1).txt) Then
            For t = t1 To last
                If tokens(t).depth = 0 And tokens(t).kind <> IS_TEXT Then
                    sign = tokens(t).txt
                    If sign = "lambda" Then Exit For
                    If sign = ":" And equals = 0 And colon = 0 Then colon = t
                    If sign = "=" Then equals = t
                    If Len(sign) > 1 And Right$(sign, 1) = "=" And InStr("== != <= >= :=", sign) = 0 Then
                        equals = t
                        changes = t
                    End If
                End If
            Next t
        End If
    End If

    If equals > t1 And equals < last Then
        target_end = IIf(colon > 0, colon, equals) - 1
        target = quoted(code_text(t1, target_end), True)
        target_value = with_values(t1, target_end, False, False)
        values = with_values(equals + 1, last, is_conditional(equals + 1, last), False)
        can_fail = shown_lookups > 0 And calls(equals + 1, last, False)
        If only_results Then
            after1 = values_print(target & " = " & target_value)
        ElseIf changes > 0 Or can_fail Or calls(equals + 1, last, True) Or uses_target(t1, target_end, equals + 1, last) Then
            ' The old values are gone, or may be, once the line has run
            before1 = code
            If changes > 0 Then
                sign = tokens(changes).txt
                sign = Left$(sign, Len(sign) - 1)
                If has_sign(equals + 1, last) Then values = "(" & values & ")"
                before2 = values_print(target & " = " & target_value & " " & sign & " " & values)
            ElseIf shown_parts > 0 Then
                before2 = values_print(target & " = " & values)
            End If
            after1 = values_print(target & " = " & target_value)
        Else
            ' Always a values line: with nothing else to show, the right-hand side stays
            ' code and the line still gives the new value of the target
            after1 = code
            after2 = values_print(target_value & " = " & values)
        End If
    End If

    write_line indent, before1
    write_line indent, before2
    write_line indent, text
    write_line indent, after1
    write_line indent, after2
    If last > t1 Then
        If tokens(last).txt = ":" And tokens(last).kind = IS_SIGN Then
            text = body_indent(t2)
            If Len(text) > Len(indent) Then write_loop_prints t1, last, text
        End If
    End If
End Sub

' The indent of the first statement after token t, which ends a line such as "for x in y:"
Private Function body_indent(ByVal t As Long) As String
    For t = t + 1 To token_count
        If tokens(t).kind <> IS_LINE_END And tokens(t).kind <> IS_COMMENT Then
            body_indent = indent_of(tokens(t).first)
            Exit Function
        End If
    Next t
End Function

' The prints at the start of every turn of a for loop: the for line, then the same line
' with the value of each loop variable. What is looped over stays code, because it is
' seldom one value and it is the same on every turn. Only the arguments of range( )
' are shown as values: they are whole numbers.
Private Sub write_loop_prints(ByVal t1 As Long, ByVal colon As Long, ByVal indent As String)
    Dim t As Long, word As Long
    If only_results Or tokens(t1).txt <> "for" Or tokens(t1).kind <> IS_NAME Then Exit Sub
    For t = t1 + 1 To colon - 1
        If tokens(t).txt = "in" And tokens(t).kind = IS_NAME And tokens(t).depth = tokens(t1).depth Then
            word = t
            Exit For
        End If
    Next t
    If word < t1 + 2 Or word > colon - 2 Then Exit Sub
    write_line indent, "print.f('" & quoted(code_text(t1, colon - 1), False) & "')"
    If InStr(Mid$(source, tokens(t1).first, tokens(word).first - tokens(t1).first), vbLf) > 0 Then Exit Sub
    find_bound_names word + 1, colon - 1
    write_line indent, values_print("for " & target_values(t1 + 1, word - 1) & " in " & range_values(word + 1, colon - 1))
End Sub

' The loop variables, each as its value: {i}, ({name}, {cost})
Private Function target_values(ByVal t1 As Long, ByVal t2 As Long) As String
    Dim t As Long, e As Long, p As Long, text As String
    p = tokens(t1).first
    t = t1
    Do While t <= t2
        text = text & Mid$(source, p, tokens(t).first - p)
        e = t
        If tokens(t).kind = IS_NAME Then
            Do While e < t2
                If tokens(e + 1).txt = "." And e + 2 <= t2 Then
                    e = e + 2
                ElseIf tokens(e + 1).txt = "[" Then
                    e = closing(e + 1, t2)
                Else
                    Exit Do
                End If
            Loop
            text = text & "{" & Mid$(source, tokens(t).first, tokens(e).last - tokens(t).first + 1) & "}"
        Else
            text = text & quoted(tokens(t).txt, True)
        End If
        p = tokens(e).last + 1
        t = e + 1
    Loop
    target_values = text
End Function

' What a for line loops over, as the inside of an f-string. It stays code, except for
' the arguments of range( ).
Private Function range_values(ByVal t1 As Long, ByVal t2 As Long) As String
    Dim t As Long, e As Long, a As Long, start As Long, p As Long, text As String
    p = tokens(t1).first
    t = t1
    Do While t <= t2
        e = 0
        If tokens(t).txt = "range" And tokens(t).kind = IS_NAME And t < t2 Then
            If tokens(t + 1).txt = "(" And tokens(t + 1).kind = IS_SIGN Then e = closing(t + 1, t2)
            If t > t1 Then
                If tokens(t - 1).txt = "." Then e = 0
            End If
        End If
        If e > t + 1 Then
            start = t + 2
            For a = t + 2 To e
                If a = e Or (tokens(a).txt = "," And tokens(a).depth = tokens(t + 1).depth + 1) Then
                    If a > start Then
                        text = text & quoted(one_line(Mid$(source, p, tokens(start).first - p)), True) & shown_argument(start, a - 1)
                        p = tokens(a - 1).last + 1
                    End If
                    start = a + 1
                End If
            Next a
            t = e
        End If
        t = t + 1
    Loop
    range_values = text & quoted(one_line(Mid$(source, p, tokens(t2).last - p + 1)), True)
End Function

' One argument of range( ) with its values. An argument that calls len( ) or the like
' is shown as one number. One that calls anything else stays code, because a print
' must not call it a second time.
Private Function shown_argument(ByVal t1 As Long, ByVal t2 As Long) As String
    Dim t As Long, code As String, has_call As Boolean, stays As Boolean
    code = Mid$(source, tokens(t1).first, tokens(t2).last - tokens(t1).first + 1)
    stays = InStr(code, vbLf) > 0
    For t = t1 To t2
        Select Case tokens(t).txt
            Case ":=", "lambda", "for", "await", "yield": stays = True
        End Select
        If tokens(t).kind = IS_COMMENT Then stays = True
        If tokens(t).txt = "(" And tokens(t).kind = IS_SIGN And t > t1 Then
            If tokens(t - 1).kind = IS_NAME And Not has(KEYWORDS, tokens(t - 1).txt) Then
                has_call = True
                If Not has(SAFE_CALLS, tokens(t - 1).txt) Then stays = True
                If t - 2 >= t1 Then
                    If tokens(t - 2).txt = "." Then stays = True
                End If
            ElseIf tokens(t - 1).txt = ")" Or tokens(t - 1).txt = "]" Then
                stays = True
            End If
        End If
    Next t
    If stays Then
        shown_argument = quoted(one_line(code), True)
    ElseIf has_call Then
        shown_argument = "{" & code & "}"
    Else
        shown_argument = with_values(t1, t2, is_conditional(t1, t2), False)
    End If
End Function

' Code that runs over more lines, on one line
Private Function one_line(ByVal text As String) As String
    Dim parts() As String, i As Long
    one_line = text
    If InStr(text, vbLf) = 0 Then Exit Function
    parts = Split(text, vbLf)
    one_line = RTrim$(parts(0))
    For i = 1 To UBound(parts)
        one_line = one_line & " " & Trim$(parts(i))
    Next i
End Function

' The code without its comments, for showing
Private Function code_text(ByVal t1 As Long, ByVal t2 As Long) As String
    Dim t As Long, p As Long, text As String
    p = tokens(t1).first
    For t = t1 To t2
        If tokens(t).kind = IS_COMMENT Then
            text = text & RTrim$(Mid$(source, p, tokens(t).first - p))
            p = tokens(t).last + 1
        End If
    Next t
    code_text = text & Mid$(source, p, tokens(t2).last - p + 1)
End Function

Private Function quoted(ByVal text As String, ByVal formatted As Boolean) As String
    text = Replace(Replace(Replace(text, "\", "\\"), "'", "\'"), vbLf, "\n")
    If formatted Then text = Replace(Replace(text, "{", "{{"), "}", "}}")
    quoted = text
End Function

' The code as the inside of an f-string, with each variable in curly brackets. A lookup
' such as costs[town] is shown as one value. When the line may skip it, as in
' "costs[town] if town else 0", it stays code and only the names inside it are shown.
Private Function with_values(ByVal t1 As Long, ByVal t2 As Long, ByVal conditional As Boolean, _
                             ByVal returning As Boolean) As String
    Dim t As Long, chain_end As Long, text As String, p As Long, shown As Boolean, gap As String

    shown_parts = 0
    shown_lookups = 0
    p = tokens(t1).first
    t = t1
    Do While t <= t2
        gap = Mid$(source, p, tokens(t).first - p)
        If InStr(gap, vbLf) > 0 Then gap = " "
        text = text & gap
        chain_end = t
        shown = False
        If tokens(t).kind = IS_NAME Then
            shown = is_shown(t, t2, conditional, chain_end)
        ElseIf returning And Not conditional And tokens(t).txt = "(" Then
            shown = is_small_sum(t, t1, t2, chain_end)
        End If
        If shown Then
            text = text & "{" & Mid$(source, tokens(t).first, tokens(chain_end).last - tokens(t).first + 1) & "}"
            shown_parts = shown_parts + 1
        Else
            chain_end = t
            If tokens(t).kind <> IS_COMMENT Then text = text & quoted(tokens(t).txt, True)
        End If
        p = tokens(chain_end).last + 1
        t = chain_end + 1
    Loop
    with_values = text
End Function

' Whether the name at t is a variable to show, and where the part to show ends
Private Function is_shown(ByVal t As Long, ByVal t2 As Long, ByVal conditional As Boolean, ByRef chain_end As Long) As Boolean
    Dim word As String, e As Long, before_method As Long, i As Long, lookup As Boolean

    word = tokens(t).txt
    If has(KEYWORDS, word) Or has(bound_names, word) Or has(MODULES, word) Or has(BUILT_IN, word) Or has(own_functions, word) Then Exit Function
    If t > 1 Then
        If tokens(t - 1).txt = "." Then Exit Function
    End If
    If t < t2 Then
        If tokens(t + 1).txt = "(" Or tokens(t + 1).txt = ":=" Then Exit Function
        If tokens(t + 1).txt = "=" And tokens(t).depth > 0 Then Exit Function        ' a named argument
    End If

    e = t
    Do While e < t2
        If tokens(e + 1).txt = "." And e + 2 <= t2 Then
            before_method = e
            e = e + 2
        ElseIf tokens(e + 1).txt = "[" Then
            before_method = 0
            lookup = True
            e = closing(e + 1, t2)
        Else
            Exit Do
        End If
    Loop
    If e < t2 Then
        If tokens(e + 1).txt = "(" Then
            If before_method = 0 Then Exit Function
            e = before_method                       ' names.index(x): show names
            If e - 2 >= t And has(" str dt ", tokens(e).txt) Then e = e - 2      ' names.str.upper(): show names
            lookup = False
            For i = t To e
                If tokens(i).txt = "[" Then lookup = True
            Next i
        End If
    End If
    chain_end = e
    If e > t Then
        If conditional Then Exit Function
        If InStr(Mid$(source, tokens(t).first, tokens(e).last - tokens(t).first), vbLf) > 0 Then Exit Function
        For i = t To e
            If tokens(i).kind = IS_NAME And has(bound_names, tokens(i).txt) Then Exit Function
            If tokens(i).txt = ":=" Then Exit Function
            If tokens(i).txt = "(" And i > t Then
                If tokens(i - 1).txt = "]" Or tokens(i - 1).txt = ")" Then Exit Function
                If tokens(i - 1).kind = IS_NAME And Not has(KEYWORDS, tokens(i - 1).txt) Then
                    If Not has(SAFE_CALLS, tokens(i - 1).txt) Or tokens(i - 2).txt = "." Then Exit Function
                End If
            End If
        Next i
        If lookup Then shown_lookups = shown_lookups + 1
    End If
    is_shown = True
End Function

' In a return, (1 + extra) is shown as its value. Not when it is all that is returned.
Private Function is_small_sum(ByVal t As Long, ByVal t1 As Long, ByVal t2 As Long, ByRef chain_end As Long) As Boolean
    Dim e As Long, i As Long, names As Long
    If t > t1 Then
        If tokens(t - 1).txt = ")" Or tokens(t - 1).txt = "]" Then Exit Function
        If tokens(t - 1).kind = IS_NAME And Not has(KEYWORDS, tokens(t - 1).txt) Then Exit Function
    End If
    e = closing(t, t2)
    If tokens(e).txt <> ")" Or (t = t1 And e = t2) Or e = t + 1 Then Exit Function
    If InStr(Mid$(source, tokens(t).first, tokens(e).last - tokens(t).first), vbLf) > 0 Then Exit Function
    For i = t + 1 To e - 1
        Select Case tokens(i).txt
            Case "(", ",", ":=": Exit Function
        End Select
        If tokens(i).kind = IS_NAME Then
            If Not has(KEYWORDS, tokens(i).txt) Then names = names + 1
        End If
    Next i
    chain_end = e
    is_small_sum = names > 0
End Function

Private Function closing(ByVal t As Long, ByVal t2 As Long) As Long
    Dim e As Long
    For e = t + 1 To t2
        If tokens(e).depth = tokens(t).depth And InStr(")]}", tokens(e).txt) > 0 And tokens(e).kind = IS_SIGN Then Exit For
    Next e
    closing = IIf(e > t2, t2, e)
End Function

' Whether the line can skip a part of itself
Private Function is_conditional(ByVal t1 As Long, ByVal t2 As Long) As Boolean
    Dim t As Long
    For t = t1 To t2
        Select Case tokens(t).txt
            Case "if", "and", "or", "for", "lambda": is_conditional = True
        End Select
    Next t
End Function

' Whether the code is a sum or the like, and not one value such as costs[town]
Private Function has_sign(ByVal t1 As Long, ByVal t2 As Long) As Boolean
    Dim t As Long
    For t = t1 To t2
        If tokens(t).depth = 0 Then
            If tokens(t).kind = IS_SIGN Then
                If InStr(".()[]{}", tokens(t).txt) = 0 Then has_sign = True
            ElseIf has(KEYWORDS, tokens(t).txt) Then
                has_sign = True
            End If
        End If
    Next t
End Function

Private Sub find_bound_names(ByVal t1 As Long, ByVal t2 As Long)
    Dim t As Long, i As Long, stop_word As String
    bound_names = " "
    For t = t1 To t2
        If tokens(t).kind = IS_NAME Then
            stop_word = ""
            If tokens(t).txt = "for" Then stop_word = "in"
            If tokens(t).txt = "lambda" Then stop_word = ":"
            If Len(stop_word) > 0 Then
                For i = t + 1 To t2
                    If tokens(i).txt = stop_word And tokens(i).depth = tokens(t).depth Then Exit For
                    If tokens(i).kind = IS_NAME Then bound_names = bound_names & tokens(i).txt & " "
                Next i
            ElseIf t < t2 Then
                If tokens(t + 1).txt = ":=" Then bound_names = bound_names & tokens(t).txt & " "
            End If
        End If
    Next t
End Sub

' Whether the code calls something that could change a variable. With only_taking, whether
' it calls something that surely does, such as pop.
Private Function calls(ByVal t1 As Long, ByVal t2 As Long, ByVal only_taking As Boolean) As Boolean
    Dim t As Long, root As Long
    For t = t1 + 1 To t2
        If tokens(t).txt = "(" And tokens(t).kind = IS_SIGN Then
            If tokens(t - 1).kind = IS_NAME And Not has(KEYWORDS, tokens(t - 1).txt) Then
                If has(TAKING_CALLS, tokens(t - 1).txt) Then
                    calls = True
                ElseIf Not only_taking Then
                    root = t - 1
                    Do While root - 2 >= t1
                        If tokens(root - 1).txt <> "." Then Exit Do
                        root = root - 2
                    Loop
                    If root < t - 1 Then
                        If Not has(MODULES, tokens(root).txt) Then calls = True
                    ElseIf Not has(BUILT_IN, tokens(root).txt) And Not has(SAFE_CALLS, tokens(root).txt) Then
                        calls = True
                    End If
                End If
            ElseIf Not only_taking And (tokens(t - 1).txt = ")" Or tokens(t - 1).txt = "]") Then
                calls = True
            End If
        End If
    Next t
End Function

' Whether a variable that the line sets is also used in its value, as in n = n + 1
Private Function uses_target(ByVal t1 As Long, ByVal target_end As Long, ByVal value_start As Long, ByVal t2 As Long) As Boolean
    Dim t As Long, i As Long
    t = t1
    Do While t <= target_end
        If tokens(t).txt = "[" And t > t1 Then
            If tokens(t - 1).kind = IS_NAME Or tokens(t - 1).txt = "]" Then t = closing(t, target_end)
        ElseIf tokens(t).kind = IS_NAME And Not has(bound_names, tokens(t).txt) Then
            For i = value_start To t2
                If tokens(i).kind = IS_NAME And tokens(i).txt = tokens(t).txt And tokens(i - 1).txt <> "." Then uses_target = True
            Next i
        End If
        t = t + 1
    Loop
End Function
