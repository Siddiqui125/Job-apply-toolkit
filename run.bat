@echo off
echo.
echo ============================================================
echo   Job Search + Apply Combo
echo   JobSpy Search + Playwright Apply
echo ============================================================
echo.

REM Activate virtual environment
if not exist venv (
    echo [ERROR] Virtual environment not found. Run setup.bat first.
    pause
    exit /b 1
)

call venv\Scripts\activate.bat

REM Check config
if not exist config.yaml (
    echo [ERROR] config.yaml not found. Copy config.example.yaml and edit it.
    pause
    exit /b 1
)

echo [INFO] Starting job search and application...
echo.

python main.py

echo.
echo ============================================================
echo   Session complete. Check logs/ for details.
echo ============================================================
pause