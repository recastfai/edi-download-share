@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist ".venv\Scripts\pythonw.exe" goto notready
".venv\Scripts\python.exe" setup_runtime.py --check-packages
if errorlevel 1 goto broken
start "" ".venv\Scripts\pythonw.exe" gui.py
exit /b 0

:notready
echo 아직 설치하지 않았습니다. setup.bat을 먼저 실행하세요.
pause
exit /b 1

:broken
echo 설치가 덜 됐습니다. setup.bat을 다시 실행하세요.
pause
exit /b 1
