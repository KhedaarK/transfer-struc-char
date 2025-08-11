@echo off
REM Excel to PowerPoint Organizational Chart Converter Startup Script for Windows

echo Starting Excel to PowerPoint Organizational Chart Converter...
echo.

REM Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo Error: Python is not installed or not in PATH
    pause
    exit /b 1
)

REM Check if required packages are installed
echo Checking dependencies...
python -c "import flask, pandas, openpyxl, pptx" >nul 2>&1
if errorlevel 1 (
    echo Installing required packages...
    pip install -r requirements.txt
)

REM Create necessary directories
if not exist uploads mkdir uploads
if not exist outputs mkdir outputs

REM Start the Flask application
echo Starting web server...
echo Access the application at: http://localhost:5001
echo Press Ctrl+C to stop the server
echo.

python app.py
pause 