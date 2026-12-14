@echo off
setlocal
cd /d "%~dp0"
if exist ".deps\" set "PYTHONPATH=%~dp0.deps;%PYTHONPATH%"
if not defined METRIC_AUDIT_DEFAULT_AGENT set "METRIC_AUDIT_DEFAULT_AGENT=workbuddy"
python -B server.py --open
if errorlevel 1 pause
