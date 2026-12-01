@echo off
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (py combine_workbooks.py %*) else (python combine_workbooks.py %*)
pause
