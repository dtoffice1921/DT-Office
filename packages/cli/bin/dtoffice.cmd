@echo off
rem dtoffice launcher for the packaged Windows app: <install>\resources\cli\dtoffice.cmd
setlocal
set ELECTRON_RUN_AS_NODE=1
set "APP_EXE=%~dp0..\..\DTOffice.exe"
if not exist "%APP_EXE%" set "APP_EXE=%~dp0..\..\DT Office.exe"
if not exist "%APP_EXE%" set "APP_EXE=%~dp0..\..\GenOffice.exe"
"%APP_EXE%" "%~dp0dtoffice.cjs" %*
endlocal
