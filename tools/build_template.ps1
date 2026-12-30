# Builds the template workbook from the repo's text: the Prep sheet of one of the
# sample files, the Python kit, the VBA modules, the Setup button, the kit's class diagram
# and the MEWC PiE tab of the ribbon.
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools\build_template.ps1 -PrepFrom "<a template ready to solve>.xlsm"
# The template itself will do as the sample, if -Out is another file. Check the result with
# tools\check_template.py before you share it.
#
# Excel must allow it: File > Options > Trust Center > Macro Settings > Trust access
# to the VBA project object model. The sample is opened read-only and never saved.
param(
    [Parameter(Mandatory)] [string] $PrepFrom,
    [string] $Out
)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot
if (-not $Out) { $Out = Join-Path $repo 'template\MEWC PiE Template.xlsm' }
$Out = [IO.Path]::GetFullPath($Out)                     # Excel wants a full path with backslashes
$PrepFrom = [IO.Path]::GetFullPath($PrepFrom)
New-Item -ItemType Directory -Force (Split-Path $Out) | Out-Null

$excel = New-Object -ComObject Excel.Application
try {
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3                       # no macros from the sample
    $book = $excel.Workbooks.Open($PrepFrom, 0, $true)
    $excel.Calculation = -4135                          # manual while building
    $prep = $book.Worksheets.Item('Prep')
    $prep.Activate()
    for ($i = $book.Sheets.Count; $i -ge 1; $i--) {
        $sheet = $book.Sheets.Item($i)
        if ($sheet.Name -ne 'Prep') { $sheet.Visible = -1; [void]$sheet.Delete() }
    }
    for ($i = $book.Names.Count; $i -ge 1; $i--) {
        try { $book.Names.Item($i).Delete() } catch { }    # Excel keeps its own _xlfn names
    }
    foreach ($address in 'C1', 'C2', 'C3') { [void]$prep.Range($address).MergeArea.ClearContents() }

    # The last row of the box "What is this?": where the file comes from
    $link = 'https://github.com/Eric-Ashton/mewc-pie-template'
    $row = $prep.Range('A8:J8')
    [void]$row.Hyperlinks.Delete()
    $row.Merge()
    [void]$prep.Hyperlinks.Add($prep.Range('A8'), $link, '', '', "Link to this file and repo: $link")
    $row.Font.Name = $prep.Range('A7').Font.Name
    $row.Font.Size = $prep.Range('A7').Font.Size
    $row.Interior.Color = $prep.Range('A7').Interior.Color
    $row.HorizontalAlignment = $prep.Range('A7').HorizontalAlignment
    $row.Borders(8).LineStyle = -4142                   # no line inside the box
    [void]$prep.Range('A6:J8').BorderAround(1, 2)

    # The sample's properties: its author, and any sensitivity label of somebody's employer
    $book.RemoveDocumentInformation(8)
    $book.RemovePersonalInformation = $false            # or Excel warns about privacy at every save
    $book.Author = 'Eric Ashton'

    foreach ($component in @($book.VBProject.VBComponents)) {
        if ($component.Type -eq 1) { $book.VBProject.VBComponents.Remove($component) }
    }
    # Only the sync module goes in here. It brings in the others and the kit below.
    [void]$book.VBProject.VBComponents.Import((Join-Path $repo 'vba\sync_template_from_repo.bas'))

    $book.SaveAs($Out, 52)
    $book.Close($false)
    $excel.AutomationSecurity = 1                       # our own macros from here on
    $book = $excel.Workbooks.Open($Out)
    $excel.Calculation = -4135
    $prep = $book.Worksheets.Item('Prep')
    $report = $excel.Run("'$($book.Name)'!sync_template", $repo, $true)
    if (-not $report -or $report -like 'The sync stopped*') { throw "$report" }
    foreach ($shape in $prep.Shapes) {
        if ($shape.Type -eq 8) { $shape.OnAction = 'setup_workbook' }      # a form control
    }
    $prep.Activate()
    [void]$prep.Range('C1').Select()
    $excel.Calculation = -4105                          # it opens in automatic
    $book.Save()
    $book.Close($false)
    $report -split "`n" | Where-Object { $_ -match '^(VBA|Kit|Numbers|Diagram):' }
    "Built $Out"
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}

# The MEWC PiE tab of the ribbon. Excel has no command that adds a ribbon to a file, so
# the saved workbook is opened as a zip: the XML goes in as customUI/customUI14.xml, and
# _rels/.rels gets the line that tells Excel to load it. Excel keeps both at every save.
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$part = 'customUI/customUI14.xml'
$link = '<Relationship Id="rIdMewcPie" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="' + $part + '"/>'
$plain = New-Object Text.UTF8Encoding($false)
$ribbon = [IO.File]::ReadAllText((Join-Path $repo 'ribbon\customUI14.xml'), $plain)
[void][xml]$ribbon                                      # stops here when the XML is not well formed
$zip = [IO.Compression.ZipFile]::Open($Out, 'Update')
try {
    function Read-Part($name) {
        $reader = New-Object IO.StreamReader($zip.GetEntry($name).Open(), $plain)
        try { $reader.ReadToEnd() } finally { $reader.Dispose() }
    }
    function Write-Part($name, $text) {
        $old = $zip.GetEntry($name)
        if ($old) { $old.Delete() }
        $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), $plain)
        try { $writer.Write($text) } finally { $writer.Dispose() }
    }
    $rels = Read-Part '_rels/.rels'
    if ($rels -notmatch 'ui/extensibility') { Write-Part '_rels/.rels' ($rels -replace '</Relationships>', "$link</Relationships>") }
    $types = Read-Part '[Content_Types].xml'
    if ($types -notmatch 'Extension="xml"') { throw 'The workbook has no content type for .xml parts.' }
    Write-Part $part $ribbon
}
finally { $zip.Dispose() }
"Ribbon: the MEWC PiE tab is in $part"
