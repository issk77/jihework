rem Windows 启动入口：隔离临时目录、选择便携运行时或 `.deps`，运行 `server.py --open`，支持 `--self-test`。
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
if /I "%~1"=="--self-test" (
  "%APP_PY%" -B -X utf8 self_test.py
  if errorlevel 1 exit /b 1
  exit /b 0
)
"%APP_PY%" -B server.py --open
if not errorlevel 1 exit /b 0
:failed
echo Cannot start MetricAudit. Extract the complete ZIP to a writable folder.
pause
exit /b 1
