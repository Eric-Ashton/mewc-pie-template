# Builds the template workbook from the repo's text: the Prep sheet of one of the
# sample files, the Python kit, the VBA modules and the Setup button.
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools\build_template.ps1 -PrepFrom "<a template ready to solve>.xlsm"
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

    foreach ($component in @($book.VBProject.VBComponents)) {
        if ($component.Type -eq 1) { $book.VBProject.VBComponents.Remove($component) }
    }
    $modules = Join-Path $env:TEMP ('pie_vba_' + [guid]::NewGuid())
    New-Item -ItemType Directory $modules | Out-Null
    foreach ($file in Get-ChildItem (Join-Path $repo 'vba') -Filter *.bas) {
        # The VBA editor needs CRLF line ends, whatever Git checked out
        $text = [IO.File]::ReadAllText($file.FullName) -replace "`r?`n", "`r`n"
        $copy = Join-Path $modules $file.Name
        [IO.File]::WriteAllText($copy, $text, [Text.Encoding]::GetEncoding(1252))
        [void]$book.VBProject.VBComponents.Import($copy)
    }
    Remove-Item -Recurse -Force $modules

    $book.SaveAs($Out, 52)
    $book.Close($false)
    $excel.AutomationSecurity = 1                       # our own macros from here on
    $book = $excel.Workbooks.Open($Out)
    $excel.Calculation = -4135
    $prep = $book.Worksheets.Item('Prep')
    [void]$excel.Run("'$($book.Name)'!load_kit", (Join-Path $repo 'kit'), $prep)
    foreach ($shape in $prep.Shapes) {
        if ($shape.Type -eq 8) { $shape.OnAction = 'setup_workbook' }      # a form control
    }
    $prep.Activate()
    [void]$prep.Range('C1').Select()
    $excel.Calculation = -4105                          # it opens in automatic
    $book.Save()
    $book.Close($false)
    "Built $Out"
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
