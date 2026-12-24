@echo off
rem Start case_export.exe with --settings: use settings.json for the first row position
rem (measure and record it if settings.json does not exist; delete settings.json to measure again).
rem start: return at once so that this console window does not stay open.
cd /d "%~dp0"
start "" case_export.exe --settings
