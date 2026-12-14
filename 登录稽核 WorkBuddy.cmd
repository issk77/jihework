@echo off
setlocal
cd /d "%~dp0"
if exist ".deps\openpyxl" set "PYTHONPATH=%~dp0.deps"
python -B agent_adapters.py --workbuddy
pause
