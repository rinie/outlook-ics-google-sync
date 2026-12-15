@echo off
rem Gebruik: sync.cmd [pad\naar\export.ics] [--dry-run] [--force]
cd /d "%~dp0"
node sync.js %*
if errorlevel 1 pause
