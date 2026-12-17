@echo off
rem Laptop heat / freeze diagnostics.
rem Double-click: opens the window (ui.ps1) with two tabs:
rem   - one-off check: asks for admin rights, runs ~40-50 min and offers to e-mail the report;
rem   - background monitor: runs hidden at every logon and e-mails a daily report via Gmail.
rem The window starts through a headless console, so no console window flashes
rem (also when Windows Terminal is the default terminal).
rem With parameters the one-off check runs in this console instead, e.g. a long run to catch a freeze:
rem   run.cmd -Minutes 240 -IntervalSec 15 -NoStress
if "%~1"=="" (
    start "" "%SystemRoot%\System32\conhost.exe" --headless powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0ui.ps1"
    exit /b 0
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0heat-diag.ps1" %*
if errorlevel 1 pause
