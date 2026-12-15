@echo off
rem Usage: sync.cmd [path\to\export.ics] [--dry-run] [--force] [--cleanup-import]
cd /d "%~dp0"
node sync.js %*
if errorlevel 1 pause
