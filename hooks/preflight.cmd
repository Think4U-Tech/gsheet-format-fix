: << 'CMDBLOCK'
@echo off
REM Polyglot wrapper. CMD reads the block above; POSIX shells skip to the bottom.
REM Windows: run the preflight quietly. It self-suppresses once the environment
REM checks out, so this only speaks up on the first run after install or when
REM something is actually missing.
where pwsh >nul 2>nul
if %ERRORLEVEL%==0 (
  pwsh -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\skills\gsheet-format-fix\scripts\preflight.ps1" -Quiet
) else (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\skills\gsheet-format-fix\scripts\preflight.ps1" -Quiet
)
exit /b 0
CMDBLOCK

# POSIX shells land here. This plugin drives Microsoft Excel through COM, which
# exists only on Windows, so say so once instead of failing every session.
MARK="${HOME}/.cache/gsheet-format-fix/unsupported-notice"
if [ ! -f "$MARK" ]; then
  mkdir -p "$(dirname "$MARK")" 2>/dev/null
  : > "$MARK"
  printf 'gsheet-format-fix: this plugin requires Windows with Microsoft Excel installed.\n'
  printf 'It cannot run on this platform. Nothing else will be reported.\n'
fi
exit 0
