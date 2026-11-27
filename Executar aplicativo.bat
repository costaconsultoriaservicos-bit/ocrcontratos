@echo off
cd /d "%~dp0"
".venv\Scripts\python.exe" "Untitled-1.py"
if errorlevel 1 pause
