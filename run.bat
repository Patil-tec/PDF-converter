@echo off
echo Starting Document Converter...
cd /d "%~dp0"
start "" .\.venv\Scripts\python.exe manage.py runserver
timeout /t 3 /nobreak > nul
start http://127.0.0.1:8000
echo Server started. Opening browser...
pause