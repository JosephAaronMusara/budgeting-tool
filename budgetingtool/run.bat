@echo off
REM Budget Tool Startup Script

echo.
echo ========================================
echo   Django Budgeting Tool
echo ========================================
echo.

REM Check if we're in the right directory
if not exist manage.py (
    echo Error: manage.py not found. Please run this script from the project root.
    exit /b 1
)

REM Start the development server
echo Starting Django development server...
echo The application will be available at: http://localhost:8000
echo.
echo Admin Panel: http://localhost:8000/admin
echo Dashboard: http://localhost:8000/
echo.
echo Press Ctrl+C to stop the server.
echo.

python manage.py runserver
