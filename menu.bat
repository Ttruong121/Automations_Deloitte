@echo off
REM Double-click to open the Script Menu.
REM -ExecutionPolicy Bypass lets the menu run the local .ps1 scripts without changing your system policy.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Script Menu.ps1"
