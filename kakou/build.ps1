# Build the metal-processing workbook (lines + equipment, manual start, check only) from the VBA sources in .\src
#   powershell -ExecutionPolicy Bypass -File build.ps1 [-Force]
# Requires: Excel, and "Trust access to the VBA project object model" enabled.
param([switch]$Force)

$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$src = Join-Path $dir 'src'
$name = -join ([char[]](0x8A66,0x4F5C,0x65E5,0x7A0B,0x005F,0x91D1,0x5C5E,0x52A0,0x5DE5)) + '.xlsm'  # shisaku nittei _ kinzoku kakou
$out = Join-Path $dir $name

if ((Test-Path $out) -and -not $Force) {
    Write-Host "$out already exists. Re-run with -Force to overwrite (your data in it will be lost)."
    exit 1
}
if (Test-Path $out) { Remove-Item $out -Force }

# VBA import needs Shift_JIS (cp932) + CRLF
$tmp = Join-Path $env:TEMP ('shisaku_kakou_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmp | Out-Null
$sjis = [Text.Encoding]::GetEncoding(932)
$files = @(Get-ChildItem -Path $src -Filter '*.cls') + @(Get-ChildItem -Path $src -Filter '*.bas')
foreach ($f in $files) {
    $text = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8)
    $text = $text -replace "`r?`n", "`r`n"
    [IO.File]::WriteAllText((Join-Path $tmp $f.Name), $text, $sjis)
}

# replace the whole code of a VBA component
function Set-ModuleCode($comp, [string]$code) {
    $cm = $comp.CodeModule
    if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
    $cm.AddFromString(($code -replace "`r?`n", "`r`n"))
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Add()
    $vbp = $wb.VBProject
    # calendar UserForm: controls are created in code, so only the code is needed (no .frx)
    $form = $vbp.VBComponents.Add(3)
    $form.Name = 'frmCalendar'
    Set-ModuleCode $form (Get-Content -Raw -Encoding UTF8 (Join-Path $src 'frmCalendar.txt'))
    foreach ($f in $files) {
        [void]$wb.VBProject.VBComponents.Import((Join-Path $tmp $f.Name))
    }
    $xl.Run('SetQuiet', $true)
    $xl.Run('SetupSimple', $out)
    $xl.Run('CheckAndDraw')
    Write-Host ($xl.Run('LastMessage'))
    $xl.Run('SetQuiet', $false)
    # the setup module is only needed once
    $wb.VBProject.VBComponents.Remove($wb.VBProject.VBComponents.Item('modSetup'))
    # double-click on a date cell opens the calendar; typing the gantt start date / days redraws (all 5 sheets)
    $ev = "Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)`r`n" +
          "    If OnDateDoubleClick(Me, Target) Then Cancel = True`r`n" +
          "End Sub`r`n" +
          "`r`n" +
          "Private Sub Worksheet_Change(ByVal Target As Range)`r`n" +
          "    OnSheetChange Me, Target`r`n" +
          "End Sub`r`n"
    foreach ($ws in $wb.Worksheets) {
        Set-ModuleCode $vbp.VBComponents.Item($ws.CodeName) $ev
    }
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
