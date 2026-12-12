@echo off
setlocal
cd /d "%~dp0"
python scripts\package_release.py "%~1"
exit /b %errorlevel%
