@echo off
rem Auto Typer - Windows launcher.
rem First run installs the dependencies, every run starts the app.
rem Needs Python 3 from https://www.python.org/downloads/windows/
rem (tick "Add python.exe to PATH" in the installer).
cd /d "%~dp0"

where py >nul 2>nul
if %errorlevel%==0 (set "PY=py -3") else (set "PY=python")

%PY% -c "import customtkinter, pynput" >nul 2>nul
if not %errorlevel%==0 (
    echo Installing dependencies ^(first run only^)...
    %PY% -m pip install -r requirements.txt
    if not %errorlevel%==0 (
        echo.
        echo Could not install the dependencies. Is Python installed and on PATH?
        echo Download it from https://www.python.org/downloads/windows/
        pause
        exit /b 1
    )
)

%PY% auto_typer.py
if not %errorlevel%==0 pause
