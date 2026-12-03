@echo off
REM Double-click to open the automation menu.
REM -ExecutionPolicy Bypass lets the menu run local .ps1 scripts without changing your system policy.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0menu.ps1"
