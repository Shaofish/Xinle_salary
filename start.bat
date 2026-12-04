@echo off
chcp 65001 >nul

REM Activate virtual environment
call venv\Scripts\activate

REM Configure Flask settings
set FLASK_APP=app.py
set FLASK_ENV=development

REM Open browser
start "" http://127.0.0.1:5000

REM Start Flask server
python -m flask run

pause