@echo off
echo.
echo ============================================================
echo   Job Search + Apply Combo — Setup
echo ============================================================
echo.

REM Check Python version
python --version 2>nul
if errorlevel 1 (
    echo [ERROR] Python not found. Please install Python 3.8+ from python.org
    pause
    exit /b 1
)

REM Create virtual environment
echo [1/4] Creating virtual environment...
if not exist venv (
    python -m venv venv
    if errorlevel 1 (
        echo [ERROR] Failed to create virtual environment
        pause
        exit /b 1
    )
) else (
    echo [INFO] Virtual environment already exists
)

REM Activate and install dependencies
echo [2/4] Installing Python dependencies...
call venv\Scripts\activate.bat
pip install --upgrade pip
pip install -r requirements.txt
if errorlevel 1 (
    echo [ERROR] Failed to install dependencies
    pause
    exit /b 1
)

REM Install Playwright Chromium
echo [3/4] Installing Playwright Chromium...
python -m playwright install chromium
if errorlevel 1 (
    echo [ERROR] Failed to install Playwright Chromium
    pause
    exit /b 1
)

REM Check config
echo [4/4] Checking configuration...
if not exist config.yaml (
    echo [WARN] config.yaml not found. Copy config.example.yaml to config.yaml and edit it.
) else (
    echo [OK] config.yaml found
)

echo.
echo ============================================================
echo   Setup complete!
echo ============================================================
echo.
echo Next steps:
echo   1. Edit config.yaml with your personal details and resume path
echo   2. Run: run.bat
echo.
pause