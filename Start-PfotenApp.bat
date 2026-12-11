@echo off
cd /d "%~dp0"
start "" ".venv\Scripts\pythonw.exe" pfoten_app.py %*
