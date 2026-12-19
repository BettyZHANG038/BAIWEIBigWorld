@echo off
rem BAIWEIBigWorld one-command setup for Windows (double-click friendly)
chcp 65001 >nul
cd /d "%~dp0"

set "PY="
where py >nul 2>nul
if %errorlevel%==0 set "PY=py -3"

if not defined PY (
  where python >nul 2>nul
  if %errorlevel%==0 set "PY=python"
)

if not defined PY if exist "%USERPROFILE%\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe" set "PY=%USERPROFILE%\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"

if not defined PY (
  echo.
  echo 未找到 Python 3。请先安装 Python 3.9 或更高版本，再双击本文件。
  echo 也可以把这条提示截图发给 AI 助手，它会帮你处理。
  echo.
  if "%~1"=="" pause
  exit /b 1
)

%PY% tools\setup.py %*
set "CODE=%ERRORLEVEL%"

if "%~1"=="" (
  echo.
  if "%CODE%"=="0" (echo 配置完成，可以关闭这个窗口。) else (echo 配置没有完全成功，请把上面的提示截图发给 AI 助手。)
  pause
)
exit /b %CODE%
