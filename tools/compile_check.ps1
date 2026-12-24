# Compiles the VBA of a workbook in a hidden Excel, as Debug > Compile does.
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools\compile_check.ps1 -Book "<built template>.xlsm"
#
# Run it on a fresh build before tools\run_setup.ps1. VBA is compiled when it first runs,
# and a compile error then shows as a dialog. In a hidden Excel nobody sees it, and the
# run waits until it is stopped. This script prints "compiled", or the module and the line
# where the compiler stopped. The workbook is opened read-only.
#
# Excel must allow it: File > Options > Trust Center > Macro Settings > Trust access
# to the VBA project object model.
param([Parameter(Mandatory)] [string] $Book)
$ErrorActionPreference = 'Stop'
$Book = [IO.Path]::GetFullPath($Book)
$out = Join-Path $env:TEMP 'compile_check_out.txt'
$err = Join-Path $env:TEMP 'compile_check_err.txt'
# In a process of its own, with a time limit, in case Excel does stop on a dialog
$child = Join-Path $env:TEMP 'compile_check_child.ps1'
@'
param($Book)
$excel = New-Object -ComObject Excel.Application
try {
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($Book, 0, $true)
    $compile = $excel.VBE.CommandBars.FindControl(1, 578)      # Debug > Compile
    if ($compile.Enabled) { $compile.Execute() }
    # The command is greyed out once the project is compiled. With the editor hidden, a
    # compile error shows no dialog: the command stays available and the editor selects the place.
    if ($excel.VBE.CommandBars.FindControl(1, 578).Enabled) {
        $pane = $excel.VBE.ActiveCodePane
        $top = 0; $left = 0; $bottom = 0; $right = 0
        $pane.GetSelection([ref]$top, [ref]$left, [ref]$bottom, [ref]$right)
        "compile error in $($pane.CodeModule.Parent.Name), line ${top}: $($pane.CodeModule.Lines($top, 1).Trim())"
    }
    else { 'compiled' }
    $book.Close($false)
}
finally { $excel.Quit() }
'@ | Set-Content -Encoding UTF8 $child
$run = Start-Process powershell -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$child`"", "`"$Book`"" `
    -PassThru -WindowStyle Hidden -RedirectStandardOutput $out -RedirectStandardError $err
if (-not $run.WaitForExit(180000)) {
    Stop-Process -Id $run.Id -Force
    'No answer after 3 minutes: Excel may be waiting on a dialog. Look for a hidden EXCEL.EXE that this script started.'
    exit 1
}
$result = @(Get-Content $out -ErrorAction SilentlyContinue)
$result
Get-Content $err -ErrorAction SilentlyContinue | Select-Object -First 6
if ($result -notcontains 'compiled') { exit 1 }
