# Mode B - repair a Google-Sheets-exported .xlsx so nothing is clipped in Excel.
# ASCII-only on purpose: Windows PowerShell reads .ps1 as ANSI and would corrupt CJK literals.
# All sheet names arrive through UTF-8 CSV files, never as literals in this file.
#
# Usage:
#   pwsh -File fix_excel.ps1 -Work <workdir> -Xlsx <path-to-xlsx-to-modify-in-place>
#
# Expects in <workdir>:  wrap_targets.csv, sheetinfo.csv
# Modifies <Xlsx> in place. Caller is responsible for keeping the original untouched.

param(
  [Parameter(Mandatory = $true)][string]$Work,
  [Parameter(Mandatory = $true)][string]$Xlsx,
  [int]$OnePageMaxRows = 50
)

$ErrorActionPreference = 'Stop'
$SCRATCH_ROW = 5000

$targets = @(Import-Csv -LiteralPath (Join-Path $Work 'wrap_targets.csv'))
$info    = @(Import-Csv -LiteralPath (Join-Path $Work 'sheetinfo.csv'))

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false
$xl.EnableEvents = $false
$prevCalc = $xl.Calculation
try { $xl.Calculation = -4135 } catch { }   # xlCalculationManual

$wb = $xl.Workbooks.Open($Xlsx)

$stat = [ordered]@{ wrap = 0; autofitRows = 0; mergedBumped = 0; tightBumped = 0; sheetsCleaned = 0 }

# ---------------------------------------------------------------- helpers
function Get-ScratchCol($ws) {
  $u = $ws.UsedRange
  if ($null -eq $u) { return 8 }
  return $u.Column + $u.Columns.Count + 3
}

# Measure how tall a cell's text needs to be at a given width, using Excel's own
# AutoFit engine. Mixed font sizes inside one cell (rich text) make Font.Size
# return DBNull, and only a real copy preserves them - so take the slow path
# only in that case.
function Measure-Height($ws, $cell, $widthUnits, $scratchCol, $xlApp) {
  $sc = $ws.Cells.Item($SCRATCH_ROW, $scratchCol)
  $sc.EntireRow.RowHeight = 15
  $size = $cell.Font.Size
  if ($size -is [double] -or $size -is [int]) {
    $sc.Value2 = $cell.Value2
    $sc.Font.Name = $cell.Font.Name
    $sc.Font.Size = $size
    $b = $cell.Font.Bold
    $sc.Font.Bold = $(if ($b -is [bool]) { $b } else { $true })
  } else {
    $cell.Copy() | Out-Null
    $sc.PasteSpecial(-4104) | Out-Null
    $xlApp.CutCopyMode = 0
    if ($sc.MergeCells) { $sc.MergeArea.UnMerge() | Out-Null }
    $sc = $ws.Cells.Item($SCRATCH_ROW, $scratchCol)
  }
  $sc.WrapText = $true
  $ws.Columns.Item($scratchCol).ColumnWidth = [math]::Max($widthUnits, 4)
  $sc.EntireRow.AutoFit() | Out-Null
  $h = [double]$ws.Rows.Item($SCRATCH_ROW).RowHeight
  $ws.Range($ws.Cells.Item($SCRATCH_ROW, $scratchCol),
            $ws.Cells.Item($SCRATCH_ROW, $scratchCol + 3)).Clear() | Out-Null
  $ws.Columns.Item($scratchCol).ColumnWidth = $ws.StandardWidth
  return $h
}

# ---------------------------------------------------------------- 1. wrap
foreach ($grp in ($targets | Group-Object Sheet)) {
  $ws = $wb.Worksheets.Item($grp.Name)
  foreach ($t in $grp.Group) {
    $ws.Range($t.Cell).WrapText = $true
    $stat.wrap++
  }
  Write-Output "wrap`t$($grp.Name)`t$($grp.Count)"
}

# ------------------------------------------------- 2..4 row heights per sheet
foreach ($inf in $info) {
  $ws = $wb.Worksheets.Item($inf.Sheet)
  $lastR = [int]$inf.LastRow
  $lastC = [int]$inf.LastCol
  if ($lastR -le 0 -or $lastC -le 0) { continue }
  $sCol = Get-ScratchCol $ws
  $mergedBefore = $stat.mergedBumped
  $tightBefore  = $stat.tightBumped

  # rows covered by any merged range - Excel's AutoFit is a no-op for those
  $mergedRows = New-Object 'System.Collections.Generic.HashSet[int]'
  $anchors = New-Object System.Collections.ArrayList
  for ($r = 1; $r -le $lastR; $r++) {
    for ($c = 1; $c -le $lastC; $c++) {
      $cell = $ws.Cells.Item($r, $c)
      if (-not $cell.MergeCells) { continue }
      $mr = $cell.MergeArea
      for ($k = $mr.Row; $k -lt ($mr.Row + $mr.Rows.Count); $k++) { [void]$mergedRows.Add($k) }
      if ($mr.Row -eq $r -and $mr.Column -eq $c) { [void]$anchors.Add(@($r, $c)) }
    }
  }

  # 2. plain rows: Excel AutoFit is exact and cheap
  for ($r = 1; $r -le $lastR; $r++) {
    if ($mergedRows.Contains($r)) { continue }
    $ws.Rows.Item($r).AutoFit() | Out-Null
    $stat.autofitRows++
  }

  # 3. merged anchors: Excel never auto-fits these, so measure and grow
  foreach ($a in $anchors) {
    $cell = $ws.Cells.Item($a[0], $a[1])
    $v = $cell.Value2
    if ($null -eq $v -or "$v".Trim() -eq '') { continue }
    if (-not $cell.WrapText) { continue }
    $mr = $cell.MergeArea
    $w = 0.0
    for ($k = $mr.Column; $k -lt ($mr.Column + $mr.Columns.Count); $k++) {
      $w += [double]$ws.Columns.Item($k).ColumnWidth
    }
    $need = (Measure-Height $ws $cell ($w - 2.0) $sCol $xl) + 8
    $rowsIn = $mr.Rows.Count
    $cur = 0.0
    for ($k = $mr.Row; $k -lt ($mr.Row + $rowsIn); $k++) { $cur += [double]$ws.Rows.Item($k).RowHeight }
    if ($cur -lt $need) {
      $add = [math]::Ceiling(($need - $cur) / $rowsIn)
      for ($k = $mr.Row; $k -lt ($mr.Row + $rowsIn); $k++) {
        $ws.Rows.Item($k).RowHeight = [double]$ws.Rows.Item($k).RowHeight + $add
      }
      $stat.mergedBumped++
    }
  }

  # 4. every wrapped cell, re-measured with a safety margin.
  #
  # AutoFit in step 2 sizes rows using Excel's PRINT metrics. Excel's on-screen
  # layout engine breaks lines slightly differently, so text that ends within
  # ~1.5 width units of the column edge prints on one line but wraps to two on
  # screen - and then the row is one line too short and the user sees it clipped.
  # Rendering to PDF cannot catch this, because the PDF is the print layout.
  # Measuring at (width - SCREEN_MARGIN) buys that extra line up front.
  #
  # Real case: A9 = "[standard rollout]\n(one company only)" at column width
  # 24.36 measured 30pt, but 44.5pt once the width dropped to 22.9. The row was
  # set to 31pt and clipped on screen while printing perfectly.
  $SCREEN_MARGIN = 1.5
  for ($r = 1; $r -le $lastR; $r++) {
    for ($c = 1; $c -le $lastC; $c++) {
      $cell = $ws.Cells.Item($r, $c)
      if ($cell.MergeCells) { continue }          # merged anchors handled in step 3
      if (-not $cell.WrapText) { continue }
      $v = $cell.Value2
      # only text wraps - numbers and dates always occupy a single line
      if ($v -isnot [string]) { continue }
      if ($v.Trim() -eq '') { continue }
      $w = [double]$ws.Columns.Item($c).ColumnWidth
      # cheap skip: short single-line text is never near the column edge
      if ($v -notmatch "`n" -and $v.Length * 2 -lt ($w - 4)) { continue }
      $need = (Measure-Height $ws $cell ($w - $SCREEN_MARGIN) $sCol $xl) + 4
      if ([double]$ws.Rows.Item($r).RowHeight -lt $need) {
        $ws.Rows.Item($r).RowHeight = $need
        $stat.tightBumped++
      }
    }
  }
  Write-Output ("heights`t{0}`tmerged=+{1}`ttight=+{2}" -f $inf.Sheet,
                ($stat.mergedBumped - $mergedBefore), ($stat.tightBumped - $tightBefore))
}

# ------------------------------------------- 5. cleanup + print setup
foreach ($inf in $info) {
  $ws = $wb.Worksheets.Item($inf.Sheet)
  $lastR = [int]$inf.LastRow
  $lastC = [int]$inf.LastCol

  $ws.PageSetup.Zoom = $false
  $ws.PageSetup.FitToPagesWide = 1
  $ws.PageSetup.Orientation = 2          # xlLandscape
  $ws.PageSetup.PaperSize = 8            # A3

  if ($inf.HasImage -eq '1' -or $lastR -le 0) {
    # picture-only sheet: never delete rows, just keep the image on one page
    $ws.PageSetup.FitToPagesTall = 1
    Write-Output "pagesetup`t$($inf.Sheet)`timage-only"
    continue
  }

  $ws.Range($ws.Rows.Item($lastR + 1), $ws.Rows.Item(1100)).Delete() | Out-Null
  $ws.Range($ws.Columns.Item($lastC + 1), $ws.Columns.Item(40)).Delete() | Out-Null

  $ws.PageSetup.PrintArea = "A1:$($inf.LastColLetter)$lastR"
  if ($lastR -le $OnePageMaxRows) {
    $ws.PageSetup.FitToPagesTall = 1
  } else {
    $ws.PageSetup.FitToPagesTall = $false
    try { $ws.PageSetup.PrintTitleRows = '$1:$2' } catch { }
  }
  $stat.sheetsCleaned++
  Write-Output "cleanup`t$($inf.Sheet)`tA1:$($inf.LastColLetter)$lastR"
}

$wb.Save()
$wb.Close($false)
try { $xl.Calculation = $prevCalc } catch { }
$xl.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null

Write-Output "SUMMARY`twrap=$($stat.wrap)`tautofitRows=$($stat.autofitRows)`tmerged=$($stat.mergedBumped)`ttight=$($stat.tightBumped)`tsheets=$($stat.sheetsCleaned)"
Write-Output "DONE"
