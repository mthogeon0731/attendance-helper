@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
set "VENV=%USERPROFILE%\.attendance-helper\venv"
set "CHECK=import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)"

rem 기존 실행 환경이 깨졌거나(Python 삭제·업그레이드) 3.11 미만이면 다시 만든다
if exist "%VENV%\Scripts\python.exe" (
  "%VENV%\Scripts\python.exe" -c "%CHECK%" >nul 2>&1
  if errorlevel 1 (
    echo 실행 환경을 다시 만듭니다...
    rmdir /s /q "%VENV%"
  )
)
if not exist "%VENV%\Scripts\python.exe" (
  echo [처음 실행] 필요한 구성 요소를 설치합니다. 1~2분 걸릴 수 있습니다...
  py -3 -c "%CHECK%" >nul 2>&1 && py -3 -m venv "%VENV%"
  if not exist "%VENV%\Scripts\python.exe" python -c "%CHECK%" >nul 2>&1 && python -m venv "%VENV%"
  if not exist "%VENV%\Scripts\python.exe" (
    echo Python 3.11 이상을 찾을 수 없습니다.
    echo https://www.python.org 에서 Python을 설치할 때 "Add python.exe to PATH"를 체크한 뒤 다시 실행하세요.
    pause
    exit /b 1
  )
  del "%VENV%\installed-requirements.txt" >nul 2>&1
)
fc /b requirements.txt "%VENV%\installed-requirements.txt" >nul 2>&1
if errorlevel 1 (
  "%VENV%\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements.txt
  if errorlevel 1 (
    echo 구성 요소 설치에 실패했습니다. 인터넷 연결을 확인하세요.
    echo 계속 실패하면 Python 버전(3.11~3.14에서 확인됨)을 확인하거나 "%VENV%" 폴더를 지우고 다시 실행하세요.
    pause
    exit /b 1
  )
  copy /y requirements.txt "%VENV%\installed-requirements.txt" >nul
)
"%VENV%\Scripts\python.exe" app.py %*
if errorlevel 1 pause
