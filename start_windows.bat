@echo off
echo =====================================
echo   CloudBus - Bus Pass System
echo =====================================
echo.

:: Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python is not installed or not in PATH.
    echo Please install Python 3.9+ from https://www.python.org
    pause
    exit /b 1
)

echo Installing Python dependencies...
cd backend
pip install flask openpyxl pandas PyJWT xlsxwriter --quiet --break-system-packages 2>nul || pip install flask openpyxl pandas PyJWT xlsxwriter --quiet
echo.
echo Starting CloudBus Server...
echo.
echo  Open your browser at: http://localhost:5000
echo  Admin Login: admin@buspass.com / admin@123
echo.
echo  Press Ctrl+C to stop the server
echo =====================================
python app.py
pause
