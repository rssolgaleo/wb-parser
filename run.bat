@echo off

:: detect python
where python >nul 2>&1 && set PY=python
where python3 >nul 2>&1 && set PY=python3

if not defined PY (
    echo Python not found. Install Python 3.10+
    exit /b 1
)

if not exist ".venv" (
    echo Creating virtual environment...
    %PY% -m venv .venv
    call .venv\Scripts\activate.bat
    pip install -q -r requirements.txt
    python -m playwright install chromium
) else (
    call .venv\Scripts\activate.bat
)

del /q output\*.xlsx 2>nul

python wb_parser.py
