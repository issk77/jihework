@echo off
setlocal
cd /d "%~dp0"
if not exist "data\temp" mkdir "data\temp"
if not exist "data\temp" goto failed
set "TEMP=%~dp0data\temp"
set "TMP=%TEMP%"
set "APP_PY=python"
if exist "runtime\" (
  set "APP_PY=%~dp0runtime\python.exe"
) else (
  if exist ".deps\" set "PYTHONPATH=%~dp0.deps;%PYTHONPATH%"
)
"%APP_PY%" -B agent_adapters.py
if not errorlevel 1 exit /b 0
:failed
echo Cannot start MetricAudit. Extract the complete ZIP to a writable folder.
pause
exit /b 1
