@echo off
cd /d "%~dp0"

REM ==== Check if venv exists; if not, set it up ====
if not exist "venv\Scripts\python.exe" (
    echo.
    echo First-time setup detected. This will take 1-2 minutes.
    echo.
    echo Creating virtual environment...
    py -m venv venv
    if errorlevel 1 (
        echo.
        echo ERROR: Could not create venv. Is Python installed?
        echo Try running "py --version" in PowerShell to check.
        pause
        exit /b 1
    )

    echo Installing dependencies...
    venv\Scripts\python.exe -m pip install --upgrade pip
    venv\Scripts\python.exe -m pip install -r requirements.txt
    if errorlevel 1 (
        echo.
        echo ERROR: pip install failed. Check your internet connection
        echo or corporate proxy settings.
        pause
        exit /b 1
    )

    echo.
    echo Setup complete.
    echo.
)

REM ==== Launch the app ====
echo Starting Excel Cleaner...
echo Browser will open at http://localhost:8501
echo Press Ctrl+C in this window to stop the app.
echo.
venv\Scripts\python.exe -m streamlit run app.py
pause
