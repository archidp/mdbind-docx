@echo off
setlocal
set "PYTHONSAFEPATH=1"
set "PYTHONPATH=%~dp0"
set "pythonExe=%~dp0.venv\Scripts\python.exe"
if not exist "%pythonExe%" set "pythonExe=python"
"%pythonExe%" -m cam_editor %*
exit /b %errorlevel%
