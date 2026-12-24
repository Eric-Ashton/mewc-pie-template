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
# Excel refuses calls for a moment while it is busy starting or saving. Try again then.
function Wait-Excel([scriptblock] $Action) {
    for ($try = 1; ; $try++) {
        try {
            $result = & $Action
            if ($null -ne $result) { return $result }
        }
        catch { if ($try -ge 20) { throw } }
        if ($try -ge 20) { throw 'Excel did not answer.' }
        Start-Sleep -Milliseconds 500
    }
}
# Setup saves the template with its inputs filled in, so it runs on a copy
New-Item -ItemType Directory -Force $Out | Out-Null
$used = Join-Path ([IO.Path]::GetFullPath($Out)) 'template used.xlsm'
Copy-Item -LiteralPath $Template $used -Force
$excel = New-Object -ComObject Excel.Application
try {
    [void](Wait-Excel { $excel.DisplayAlerts = $false; $excel.AutomationSecurity = 1; $excel.Version })
    foreach ($line in Get-Content $List -Encoding UTF8) {
        $case, $short = $line.Split('|')
        $folder = Join-Path $Out $short
        $model = "$short - vba.xlsm"
        New-Item -ItemType Directory -Force $folder | Out-Null
        Copy-Item -LiteralPath $case $folder -Force
        # A model file left from an earlier run would bring up the overwrite question
        if (Test-Path -LiteralPath "$folder\$model") { Remove-Item -LiteralPath "$folder\$model" }

        $book = Wait-Excel { $excel.Workbooks.Open($used) }
        $prep = Wait-Excel { $book.Worksheets.Item('Prep') }
        $prep.Range('C1').Value2 = $folder
        $prep.Range('C2').Value2 = [IO.Path]::GetFileName($case)
        $prep.Range('C3').Value2 = $model
        $problem = $excel.Run("'$($book.Name)'!prep_input_problem")
        if ($problem) { "${short}: $problem"; $book.Close($false); continue }

        $watch = [Diagnostics.Stopwatch]::StartNew()
        [void]$excel.Run("'$($book.Name)'!setup_workbook")
        $seconds = $watch.Elapsed.TotalSeconds
        # _ErrorLog when the case has an ErrorLog sheet of its own: the template's has the most underscores
        $log = Wait-Excel { @($book.Worksheets | Where-Object { $_.Name.TrimStart('_') -eq 'ErrorLog' } | Sort-Object { $_.Name.Length })[-1] }
        $last = $log.Cells.Item($log.Rows.Count, 1).End(-4162).Row
        $messages = for ($r = 2; $r -le $last; $r++) { "$($log.Cells.Item($r, 2).Text): $($log.Cells.Item($r, 4).Text)" }
        '{0}: {1:n1}s | {2}' -f $short, $seconds, ($messages -join ' ; ')
        $book.Close($false)
    }
}
finally {
    [void](Wait-Excel { $excel.Quit(); 1 })
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
