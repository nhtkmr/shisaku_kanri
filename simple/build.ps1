# Build the simplified workbook from the VBA sources in .\src
#   powershell -ExecutionPolicy Bypass -File build.ps1 [-Force]
# Requires: Excel, and "Trust access to the VBA project object model" enabled.
param([switch]$Force)

$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$src = Join-Path $dir 'src'
$name = -join ([char[]](0x8A66,0x4F5C,0x65E5,0x7A0B,0x005F,0x7C21,0x6613,0x7248)) + '.xlsm'  # shisaku nittei _ kan'i ban
$out = Join-Path $dir $name

if ((Test-Path $out) -and -not $Force) {
    Write-Host "$out already exists. Re-run with -Force to overwrite (your data in it will be lost)."
    exit 1
}
if (Test-Path $out) { Remove-Item $out -Force }

# VBA import needs Shift_JIS (cp932) + CRLF
$tmp = Join-Path $env:TEMP ('shisaku_simple_' + [guid]::NewGuid().ToString('N'))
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
    $xl.Run('SetQuiet', $true)
    $xl.Run('SetupSimple', $out)
    $xl.Run('AutoSchedule')
    Write-Host ($xl.Run('LastMessage'))
    $xl.Run('SetQuiet', $false)
    # the setup module is only needed once
    $wb.VBProject.VBComponents.Remove($wb.VBProject.VBComponents.Item('modSetup'))
    $wb.Worksheets.Item(1).Activate()
    $wb.Save()
    Write-Host "Built: $($wb.FullName)"
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
