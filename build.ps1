# Build the Excel workbook from the VBA sources in .\src
#   powershell -ExecutionPolicy Bypass -File build.ps1 [-Force]
# Requires: Excel, and "Trust access to the VBA project object model" enabled.
param([switch]$Force)

$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$src = Join-Path $dir 'src'

$existing = Get-ChildItem -Path $dir -Filter '*.xlsm' -File | Where-Object { $_.Name -notlike '~$*' }
if ($existing -and -not $Force) {
    Write-Host "An .xlsm already exists in $dir. Re-run with -Force to overwrite (your data in it will be lost)."
    exit 1
}
$existing | ForEach-Object { Remove-Item $_.FullName -Force }

# VBA import needs Shift_JIS (cp932) + CRLF
$tmp = Join-Path $env:TEMP ('shisaku_build_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmp | Out-Null
$sjis = [Text.Encoding]::GetEncoding(932)
$files = Get-ChildItem -Path $src -Filter '*.bas'
foreach ($f in $files) {
    $text = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8)
    $text = $text -replace "`r?`n", "`r`n"
    [IO.File]::WriteAllText((Join-Path $tmp $f.Name), $text, $sjis)
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Add()
    foreach ($f in $files) {
        [void]$wb.VBProject.VBComponents.Import((Join-Path $tmp $f.Name))
    }
    $code = "Private Sub Workbook_Open()`r`n    OnOpenCheck`r`nEnd Sub`r`n"
    $wb.VBProject.VBComponents.Item('ThisWorkbook').CodeModule.AddFromString($code)

    $xl.Run('SetQuiet', $true)
    $xl.Run('SetupWorkbook', $dir)
    $xl.Run('RunSchedule')
    $xl.Run('CreateRequestTemplate')
    $xl.Run('SetQuiet', $false)
    $xl.Run('GoMenu')
    $wb.Save()
    Write-Host "Built: $($wb.FullName)"
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
