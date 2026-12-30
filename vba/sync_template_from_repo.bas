Attribute VB_Name = "sync_template_from_repo"
Option Private Module
'==============================================================================
' sync_template_from_repo  -  bring the template up to date with the repo.
'
'   sync_all        The macro. Gets the repo folder, syncs, and says what changed.
'   sync_template   The same without questions, for a script. Returns the report.
'
' The repo's text files are the source of truth, and this only writes into the
' template:
'   VBA   Every vba\*.bas whose text differs is imported again. A module that the
'         repo does not have is removed only if you say yes.
'   Kit   The Python cells on Prep, from A36 down, get the text of kit\*.py.
'   Diagram   The kit's class diagram, docs\python-kit-diagram.html, is stored in the
'         workbook for the Python Kit Diagram button of the ribbon.
'
' It saves nothing. If the result is not what you want, close without saving.
' It cannot replace itself while it runs, so it tells you when it is out of date.
'
' Run "git pull" in the repo first. The repo folder is the one the template is in
' (it is built in <repo>\template). Anywhere else it asks once, and Windows
' remembers the folder for you: no path is stored in the workbook.
'
' Option Private Module keeps sync_all out of the Alt+F8 list during a competition.
' Run it from the VBA editor with F5. It needs File > Options > Trust Center >
' Macro Settings > "Trust access to the VBA project object model".
'==============================================================================
Option Explicit

Private Const MODULE_ID As String = "sync_template_from_repo"
Private Const SETTING_APP As String = "MEWC PiE Template"
Private Const STOPPED As String = "The sync stopped: "
Private Const OUT_OF_DATE As String = " itself is out of date."
Private Const STANDARD_MODULE As Long = 1

Private did_change As Boolean

Public Sub sync_all()
    Dim repo As String, report As String
    repo = find_repo()
    If Len(repo) = 0 Then Exit Sub
    report = sync_template(repo)
    MsgBox report, IIf(Left$(report, Len(STOPPED)) = STOPPED, vbExclamation, vbInformation), MODULE_ID
End Sub

' remove_old: what to do with modules the repo does not have. Left out, it asks.
Public Function sync_template(ByVal repo As String, Optional ByVal remove_old As Variant) As String
    Dim calc As XlCalculation, report As String
    calc = Application.Calculation
    did_change = False
    On Error GoTo failed
    If Not is_repo(repo) Then Err.Raise vbObjectError + 513, , "There is no vba and kit folder in " & repo
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual       ' or every kit cell runs the whole kit
    report = "From " & repo & branch_note(repo) & vbLf & vbLf
    report = report & sync_vba(repo & "\vba\", remove_old) & vbLf
    report = report & sync_kit(repo & "\kit\") & vbLf
    report = report & sync_nums() & vbLf
    report = report & sync_diagram(repo & "\docs\python-kit-diagram.html") & vbLf & vbLf
    If did_change Then
        report = report & "Nothing is saved yet. Save the template and open it again, so that its shortcuts work."
    ElseIf InStr(report, OUT_OF_DATE) = 0 Then
        report = report & "The template was up to date already."
    End If
    sync_template = report
    Application.Calculation = calc
    Application.ScreenUpdating = True
    Exit Function
failed:
    sync_template = STOPPED & Err.Description & vbLf & vbLf & _
                    "Close the template without saving, so that it stays as it was."
    Application.Calculation = calc
    Application.ScreenUpdating = True
End Function

' ---- the repo folder ---------------------------------------------------------

Private Function find_repo() As String
    Dim folder As String
    folder = ThisWorkbook.path
    If InStrRev(folder, "\") > 0 Then folder = Left$(folder, InStrRev(folder, "\") - 1)
    If Not is_repo(folder) Then folder = GetSetting(SETTING_APP, "Sync", "Repo", "")
    If Not is_repo(folder) Then
        With Application.FileDialog(4)                  ' the folder picker
            .Title = "Choose your mewc-pie-template folder"
            If .Show <> -1 Then Exit Function
            folder = .SelectedItems(1)
        End With
        If Not is_repo(folder) Then
            MsgBox "There is no vba and kit folder in " & folder, vbExclamation, MODULE_ID
            Exit Function
        End If
        SaveSetting SETTING_APP, "Sync", "Repo", folder
    End If
    find_repo = folder
End Function

Private Function is_repo(ByVal folder As String) As Boolean
    If Len(folder) = 0 Or folder Like "http*" Then Exit Function       ' OneDrive gives a web address
    On Error Resume Next                                ' Dir fails on a drive that is gone
    is_repo = Len(Dir$(folder & "\vba\*.bas")) > 0
    If is_repo Then is_repo = Len(Dir$(folder & "\kit\*.py")) > 0
End Function

' Says so when the repo folder is not on main, because its files may be unfinished
Private Function branch_note(ByVal repo As String) As String
    Dim head As String
    On Error Resume Next
    head = Trim$(Replace(Replace(read_file(repo & "\.git\HEAD"), vbLf, ""), vbCr, ""))
    If Len(head) > 0 And head <> "ref: refs/heads/main" Then
        branch_note = vbLf & "Note: this folder is not on the main branch, but on " & Replace(head, "ref: refs/heads/", "")
    End If
End Function

' ---- VBA ---------------------------------------------------------------------

Private Function sync_vba(ByVal folder As String, ByVal remove_old As Variant) As String
    Dim project As Object, part As Object, names As Collection, name As Variant
    Dim file_name As String, text As String, changed As String, added As String, same As Long, own As String
    Dim listed As String, old As Collection

    On Error Resume Next
    Set project = ThisWorkbook.VBProject
    On Error GoTo 0
    If project Is Nothing Then
        Err.Raise vbObjectError + 514, , "Excel does not allow changes to the VBA. Turn on File > Options > " & _
            "Trust Center > Macro Settings > Trust access to the VBA project object model."
    End If

    Set names = New Collection
    file_name = Dir$(folder & "*.bas")
    Do While Len(file_name) > 0
        names.Add Left$(file_name, Len(file_name) - 4), LCase$(Left$(file_name, Len(file_name) - 4))
        file_name = Dir$
    Loop

    For Each name In names
        text = read_file(folder & name & ".bas")
        Set part = find_part(project, name)
        If part Is Nothing Then
            import_module project, name, text
            added = added & ", " & name
        ElseIf same_text(module_text(part), text) Then
            same = same + 1
        ElseIf StrComp(name, MODULE_ID, vbTextCompare) = 0 Then
            own = vbLf & "  " & MODULE_ID & OUT_OF_DATE & " Remove it in the VBA editor and import its file from the repo."
        Else
            project.VBComponents.Remove part
            import_module project, name, text
            changed = changed & ", " & name
        End If
    Next name
    sync_vba = "VBA: " & list_or_none("updated", changed) & list_or_none("new", added) & same & " unchanged" & own

    Set old = New Collection
    For Each part In project.VBComponents
        If part.Type = STANDARD_MODULE And Not is_in(names, part.name) Then old.Add part.name
    Next part
    If old.count = 0 Then Exit Function
    For Each name In old
        listed = listed & ", " & name
    Next name
    If IsMissing(remove_old) Then
        remove_old = False
        If Application.Visible Then
            remove_old = (MsgBox("The repo does not have these modules of the template. Remove them?" & vbLf & vbLf & _
                          Mid$(listed, 3), vbYesNo + vbQuestion + vbDefaultButton2, MODULE_ID) = vbYes)
        End If
    End If
    If remove_old Then
        did_change = True
        For Each name In old
            project.VBComponents.Remove project.VBComponents(name)
        Next name
    End If
    sync_vba = sync_vba & vbLf & "  Not in the repo, " & IIf(remove_old, "removed", "kept") & ": " & Mid$(listed, 3)
End Function

' Through a copy with Windows line ends, which the VBA editor needs whatever Git made
Private Sub import_module(ByVal project As Object, ByVal name As String, ByVal text As String)
    Dim path As String, part As Object
    did_change = True
    path = temp_file()
    write_file path, Replace(Replace(text, vbCrLf, vbLf), vbLf, vbCrLf)
    Set part = project.VBComponents.Import(path)
    Kill path
    If StrComp(part.name, name, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 515, , name & " was imported as " & part.name & ", because the old one is in use."
    End If
End Sub

Private Function module_text(ByVal part As Object) As String
    Dim path As String
    path = temp_file()
    part.Export path
    module_text = read_file(path, "windows-1252")
    Kill path
End Function

Private Function find_part(ByVal project As Object, ByVal name As String) As Object
    On Error Resume Next
    Set find_part = project.VBComponents(name)
End Function

Private Function is_in(ByVal names As Collection, ByVal name As String) As Boolean
    Dim found As String
    On Error Resume Next
    found = names(LCase$(name))
    is_in = Len(found) > 0
End Function

' The VBA editor changes capitals in names and blank lines at the end. That is no difference.
Private Function same_text(ByVal one As String, ByVal other As String) As Boolean
    same_text = (StrComp(plain_text(one), plain_text(other), vbTextCompare) = 0)
End Function

Private Function plain_text(ByVal text As String) As String
    text = Replace(text, vbCrLf, vbLf)
    Do While Len(text) > 0 And (Right$(text, 1) = vbLf Or Right$(text, 1) = " ")
        text = Left$(text, Len(text) - 1)
    Loop
    plain_text = text
End Function

Private Function list_or_none(ByVal what As String, ByVal names As String) As String
    Dim count As Long
    count = Len(names) - Len(Replace(names, ",", ""))
    list_or_none = count & " " & what & IIf(count > 0, " (" & Mid$(names, 3) & ")", "") & ", "
End Function

' ---- the number sheet --------------------------------------------------------

' Writes the hidden sheet _nums when the template has none. Through Application.Run,
' for the reason given at sync_kit.
Private Function sync_nums() As String
    Dim sheet As Object
    On Error Resume Next
    Set sheet = ThisWorkbook.Worksheets("_nums")
    On Error GoTo 0
    If Not sheet Is Nothing Then
        sync_nums = "Numbers: the sheet _nums is there"
    Else
        Application.Run "'" & Replace(ThisWorkbook.name, "'", "''") & "'!write_nums_sheet"
        did_change = True
        sync_nums = "Numbers: wrote the sheet _nums"
    End If
End Function

' ---- the Python kit ----------------------------------------------------------

' Uses python_cells through Application.Run, and only after sync_vba. A direct call
' would keep that module in use, and VBA then imports the new one under another name.
' The page behind the Python Kit Diagram button (jump_buttons). It is called by name,
' so that this module still compiles in a template whose jump_buttons is older.
Private Function sync_diagram(ByVal path As String) As String
    If Len(Dir$(path)) = 0 Then
        sync_diagram = "Diagram: there is no " & path
    ElseIf Application.Run("'" & Replace(ThisWorkbook.name, "'", "''") & "'!store_kit_diagram", read_file(path)) Then
        did_change = True
        sync_diagram = "Diagram: stored the kit diagram in the workbook"
    Else
        sync_diagram = "Diagram: the kit diagram is there"
    End If
End Function

Private Function sync_kit(ByVal folder As String) As String
    Dim prep As Worksheet, cell As Range, book As String, file_name As String, changed As String
    Dim names As Collection, name As Variant, i As Long, same As Long, extra As Long

    Set prep = ThisWorkbook.Worksheets("Prep")
    book = "'" & Replace(ThisWorkbook.name, "'", "''") & "'!"
    Set names = New Collection
    file_name = Dir$(folder & "*.py")
    Do While Len(file_name) > 0                         ' in name order, which is the run order
        For i = names.count To 1 Step -1
            If StrComp(names(i), file_name, vbTextCompare) < 0 Then Exit For
        Next i
        If i = names.count Then names.Add file_name Else names.Add file_name, before:=i + 1
        file_name = Dir$
    Loop

    Set cell = prep.Range("A36")
    For Each name In names
        If StrComp(plain_text(Application.Run(book & "read_python_cell", cell)), _
                   plain_text(read_file(folder & name)), vbBinaryCompare) = 0 Then
            same = same + 1
        Else
            changed = changed & ", " & Left$(name, Len(name) - 3)
        End If
        Set cell = cell.Offset(1, 0)
    Next name
    Do While Len(Application.Run(book & "read_python_cell", cell)) > 0
        extra = extra + 1
        Set cell = cell.Offset(1, 0)
    Loop
    If Len(changed) > 0 Or extra > 0 Then
        did_change = True
        Application.Run book & "load_kit", Left$(folder, Len(folder) - 1), prep
    End If
    sync_kit = "Kit: " & list_or_none("updated", changed) & same & " unchanged" & _
               IIf(extra > 0, ", " & extra & " removed", "")
End Function

' ---- files -------------------------------------------------------------------

Private Function temp_file() As String
    temp_file = Environ$("TEMP") & "\sync_" & Format$(Now, "hhnnss") & "_" & CLng(Timer * 100) & ".bas"
End Function

Private Function read_file(ByVal path As String, Optional ByVal charset As String = "utf-8") As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.charset = charset
    stream.Open
    stream.LoadFromFile path
    read_file = stream.ReadText
    stream.Close
End Function

Private Sub write_file(ByVal path As String, ByVal text As String)
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.charset = "windows-1252"
    stream.Open
    stream.WriteText text
    stream.SaveToFile path, 2
    stream.Close
End Sub
