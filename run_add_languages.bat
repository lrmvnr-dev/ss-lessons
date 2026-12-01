@echo off
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (py add_languages.py %*) else (python add_languages.py %*)
pause
