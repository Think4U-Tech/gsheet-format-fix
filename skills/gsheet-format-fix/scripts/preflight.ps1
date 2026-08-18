# Environment preflight for gsheet-format-fix.
# ASCII-only on purpose: Windows PowerShell reads .ps1 as ANSI.
#
#   pwsh -File preflight.ps1            full report
#        -Quiet                          stay silent when everything is already fine
#        -Force                          ignore the "already checked" marker
#        -NoInstall                      report only, never run pip
#
# Exit 0 = ready to run.  Exit 1 = blocked, do not attempt a repair.

param(
  [switch]$Quiet,
  [switch]$Force,
  [switch]$NoInstall
)

$VERSION   = '1.0.3'
$markerDir = Join-Path $env:LOCALAPPDATA 'gsheet-format-fix'
$marker    = Join-Path $markerDir "preflight-$VERSION.ok"

if ($Quiet -and -not $Force -and (Test-Path $marker)) { exit 0 }

$lines = New-Object System.Collections.ArrayList
$blocked = $false
$changed = $false

function Say($tag, $msg) {
  [void]$lines.Add(("[{0,-5}] {1}" -f $tag, $msg))
}

# ---------------------------------------------------------------- OS
if ($env:OS -ne 'Windows_NT') {
  Say 'FAIL' 'This plugin needs Windows. Excel COM is the only accurate source of font metrics.'
  $blocked = $true
} else {
  $os = (Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue).Caption
  Say 'OK' "Windows detected$(if ($os) { " - $os" })"
}

# ---------------------------------------------------------------- Excel
if (-not $blocked) {
  try {
    $xl = New-Object -ComObject Excel.Application
    $v = $xl.Version
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
    Say 'OK' "Microsoft Excel $v"
  } catch {
    Say 'FAIL' 'Microsoft Excel not found. Row heights would have to be guessed (~13% error) and the output could not be trusted.'
    $blocked = $true
  }
}

# ---------------------------------------------------------------- Python
$py = $null
foreach ($cand in @('python', 'python3', 'py')) {
  $c = Get-Command $cand -ErrorAction SilentlyContinue
  if ($c) {
    try {
      $ver = & $cand -c "import sys; print('%d.%d' % sys.version_info[:2])" 2>$null
      if ($LASTEXITCODE -eq 0 -and $ver) { $py = $cand; Say 'OK' "Python $ver ($cand)"; break }
    } catch { }
  }
}
if (-not $py) {
  Say 'FAIL' 'Python 3 not found. Install from https://www.python.org/downloads/ and tick "Add python.exe to PATH".'
  $blocked = $true
}

# ---------------------------------------------------------------- Python packages
if ($py) {
  foreach ($pkg in @(@('openpyxl', 'openpyxl'), @('pymupdf', 'pymupdf'))) {
    $import = $pkg[0]; $install = $pkg[1]
    & $py -c "import $import" 2>$null
    if ($LASTEXITCODE -eq 0) {
      Say 'OK' "python package: $import"
      continue
    }
    if ($NoInstall) {
      Say 'MISS' "python package missing: $install  (run: $py -m pip install $install)"
      $blocked = $true
      continue
    }
    Say 'FIX' "installing $install ..."
    # always -m pip: a bare `pip` often points at a different interpreter
    & $py -m pip install --quiet --disable-pip-version-check $install 2>&1 | Out-Null
    & $py -c "import $import" 2>$null
    if ($LASTEXITCODE -eq 0) {
      Say 'OK' "python package: $import (installed just now)"
      $changed = $true
    } else {
      Say 'FAIL' "could not install $install. Run manually: $py -m pip install $install"
      $blocked = $true
    }
  }
}

# ---------------------------------------------------------------- optional
$soffice = Get-Command soffice -ErrorAction SilentlyContinue
if ($soffice) { Say 'INFO' 'LibreOffice present but unused - Excel COM takes priority.' }

Say 'INFO' 'Google Sheets download: any Drive MCP that writes to disk, else the public export URL, else a base64 connector (small files only), else you download it yourself. All four work.'

# ---------------------------------------------------------------- result
if (-not $blocked) {
  New-Item -ItemType Directory -Force -Path $markerDir | Out-Null
  Set-Content -LiteralPath $marker -Value (Get-Date -Format o) -Encoding ascii
}

$mustSpeak = $blocked -or $changed -or -not $Quiet
if ($mustSpeak) {
  Write-Output "gsheet-format-fix preflight v$VERSION"
  $lines | ForEach-Object { Write-Output $_ }
  if ($blocked) {
    Write-Output ''
    Write-Output 'RESULT: BLOCKED - do not run the repair, the output would not be trustworthy.'
  } else {
    Write-Output ''
    Write-Output 'RESULT: READY'
  }
}

exit $(if ($blocked) { 1 } else { 0 })
