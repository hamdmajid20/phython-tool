@echo off
REM Start the Tracking Pro server (API + admin dashboard).
cd /d "%~dp0server"
python app.py
pause
