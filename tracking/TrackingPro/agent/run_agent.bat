@echo off
REM Start the Tracking Pro agent on this employee PC (per company policy, staff informed).
cd /d "%~dp0"
python agent.py
pause
