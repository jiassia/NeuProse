@echo off
setlocal
if exist "%~dp0..\..\Neuprose.exe" (
  set ELECTRON_RUN_AS_NODE=1
  "%~dp0..\..\Neuprose.exe" "%~dp0neuprose.cjs" %*
) else (
  node "%~dp0..\dist\neuprose.cjs" %*
)
exit /b %ERRORLEVEL%
