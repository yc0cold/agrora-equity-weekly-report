@echo off
setlocal
set "NODE_EXE=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe"
if not exist "%NODE_EXE%" set "NODE_EXE=node"
echo Node: %NODE_EXE%
"%NODE_EXE%" "%~dp0update_ppt.mjs"
if errorlevel 1 exit /b %errorlevel%
echo Completed: %~dp0output\equity_weekly_updated.pptx
endlocal
