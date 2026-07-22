@echo off
REM Launch DataMigrator (GUI only - pythonw.exe = NO console window)
start "" "%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe" "%~dp0DataMigrator.py"
