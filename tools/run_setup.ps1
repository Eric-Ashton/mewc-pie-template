# Runs the template's Setup on a list of case files, with Excel hidden, and prints the
# time and anything in ErrorLog. Each case file is copied to -Out first, so nothing is
# written in the case folders.
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools\run_setup.ps1 -List cases.txt -Out C:\temp\runs
#
# -List holds one "<case file path>|<short name>" per line (tools\compare_setup.py makes it).
param(
    [Parameter(Mandatory)] [string] $List,
    [Parameter(Mandatory)] [string] $Out,
    [string] $Template
)
$ErrorActionPreference = 'Stop'
if (-not $Template) { $Template = Join-Path (Split-Path $PSScriptRoot) 'template\MEWC PiE Template.xlsm' }
$excel = New-Object -ComObject Excel.Application
try {
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    foreach ($line in Get-Content $List -Encoding UTF8) {
        $case, $short = $line.Split('|')
        $folder = Join-Path $Out $short
        $model = "$short - vba.xlsm"
        New-Item -ItemType Directory -Force $folder | Out-Null
        Copy-Item -LiteralPath $case $folder -Force
        # A model file left from an earlier run would bring up the overwrite question
        if (Test-Path -LiteralPath "$folder\$model") { Remove-Item -LiteralPath "$folder\$model" }

        $book = $excel.Workbooks.Open($Template)
        $prep = $book.Worksheets.Item('Prep')
        $prep.Range('C1').Value2 = $folder
        $prep.Range('C2').Value2 = [IO.Path]::GetFileName($case)
        $prep.Range('C3').Value2 = $model
        $problem = $excel.Run("'$($book.Name)'!prep_input_problem")
        if ($problem) { "${short}: $problem"; $book.Close($false); continue }

        $watch = [Diagnostics.Stopwatch]::StartNew()
        [void]$excel.Run("'$($book.Name)'!setup_workbook")
        $seconds = $watch.Elapsed.TotalSeconds
        $log = $book.Worksheets.Item('ErrorLog')
        $last = $log.Cells.Item($log.Rows.Count, 1).End(-4162).Row
        $messages = for ($r = 2; $r -le $last; $r++) { "$($log.Cells.Item($r, 2).Text): $($log.Cells.Item($r, 4).Text)" }
        '{0}: {1:n1}s | {2}' -f $short, $seconds, ($messages -join ' ; ')
        $book.Close($false)
    }
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
