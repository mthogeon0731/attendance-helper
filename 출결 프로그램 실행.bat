@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
set "VENV=%USERPROFILE%\.attendance-helper\venv"
if not exist "%VENV%\Scripts\python.exe" (
  echo [처음 실행] 필요한 구성 요소를 설치합니다. 1~2분 걸릴 수 있습니다...
  py -3 -m venv "%VENV%" 2>nul || python -m venv "%VENV%"
  if not exist "%VENV%\Scripts\python.exe" (
    echo Python을 찾을 수 없습니다. https://www.python.org 에서 Python 3.11 이상을 설치한 뒤 다시 실행하세요.
    pause
    exit /b 1
  )
)
fc /b requirements.txt "%VENV%\installed-requirements.txt" >nul 2>&1
if errorlevel 1 (
  "%VENV%\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements.txt
  if errorlevel 1 (
    echo 구성 요소 설치에 실패했습니다. 인터넷 연결을 확인한 뒤 다시 실행하세요.
    pause
    exit /b 1
  )
  copy /y requirements.txt "%VENV%\installed-requirements.txt" >nul
)
"%VENV%\Scripts\python.exe" app.py %*
if errorlevel 1 pause
