@echo off
cd /d "%~dp0"
start "ExcelReceiptTest" "%~dp0.venv\Scripts\pythonw.exe" "%~dp0run_app.py"
