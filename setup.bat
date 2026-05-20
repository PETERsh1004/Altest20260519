@echo off
echo === AItest20260519 - 内控月末核对整车数据 Agent ===
echo.
echo Step 1: Creating virtual environment...
python -m venv .venv
if errorlevel 1 (
    echo [ERROR] Python not found. Please install Python 3.11+ first.
    echo Download: https://www.python.org/downloads/
    pause
    exit /b 1
)
echo.
echo Step 2: Activating virtual environment...
call .venv\Scripts\activate.bat
echo.
echo Step 3: Installing dependencies...
pip install -r requirements.txt
if errorlevel 1 (
    echo [ERROR] pip install failed.
    pause
    exit /b 1
)
echo.
echo === Setup complete! ===
echo.
echo To run the agent:
echo   .venv\Scripts\activate
echo   python -c "from agents.vehicle_reconciliation import graph; print('Graph loaded successfully')"
echo.
pause
