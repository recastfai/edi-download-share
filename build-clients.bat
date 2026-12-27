@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (echo setup.bat을 먼저 실행하세요.) else ".venv\Scripts\python.exe" build_clients_comwel.py --write
pause
