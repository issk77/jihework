@echo off
setlocal
cd /d "%~dp0"
if exist ".deps\" set "PYTHONPATH=%~dp0.deps;%PYTHONPATH%"
python -B server.py --open
if errorlevel 1 pause
