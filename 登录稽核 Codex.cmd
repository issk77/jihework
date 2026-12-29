rem Windows 入口：以相同运行时环境调用 `agent_adapters.py` 完成 Codex 登录与本地适配器检查。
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
