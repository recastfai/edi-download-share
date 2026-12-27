@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY="
py -3.12 -c "import sys" >nul 2>nul && set "PY=py -3.12"
if not defined PY python -c "import sys; sys.exit(sys.version_info[:2] != (3, 12))" >nul 2>nul && set "PY=python"
if not defined PY goto nopython
echo 설치를 시작합니다. 몇 분 걸립니다. 이 창을 닫지 마세요.
%PY% setup_runtime.py
pause
exit /b

:nopython
echo Python 3.12가 없습니다. 아래 주소에서 받아 설치한 뒤 setup.bat을 다시 실행하세요.
echo https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe
pause
exit /b 1
