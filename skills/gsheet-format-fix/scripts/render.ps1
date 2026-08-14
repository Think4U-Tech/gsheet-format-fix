# Export every worksheet to its own PDF using the workbook's own page setup.
# ASCII-only: Windows PowerShell reads .ps1 as ANSI, so no CJK literals here.
#
# Usage:
#   pwsh -File render.ps1 -Xlsx <path> -Out <dir> [-FitWide]
#
# -FitWide forces "1 page wide" before exporting. Leave it off when you want to
# measure what the file actually does when the user hits Print.

param(
  [Parameter(Mandatory = $true)][string]$Xlsx,
  [Parameter(Mandatory = $true)][string]$Out,
  [switch]$FitWide
)

$ErrorActionPreference = 'Stop'
if (Test-Path $Out) { Remove-Item $Out -Recurse -Force }
New-Item -ItemType Directory -Path $Out | Out-Null

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Open($Xlsx, $false, $true)

$i = 0
foreach ($ws in $wb.Worksheets) {
  $i++
  $n = '{0:d2}' -f $i
  if ($FitWide) {
    $ws.PageSetup.Zoom = $false
    $ws.PageSetup.FitToPagesWide = 1
    $ws.PageSetup.FitToPagesTall = $false
    $ws.PageSetup.Orientation = 2
    $ws.PageSetup.PaperSize = 8
  }
  try {
    $ws.ExportAsFixedFormat(0, (Join-Path $Out "sheet$n.pdf"))
    Write-Output "OK`t$n"
  } catch {
    Write-Output "FAIL`t$n`t$($_.Exception.Message)"
  }
}
$wb.Close($false)
$xl.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
Write-Output "DONE"
