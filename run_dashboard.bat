@echo off
echo Starting Amazon India Management Dashboard (pure Python, no installs needed)...
cd /d "%~dp0"
python dashboard_server.py 8500
pause
