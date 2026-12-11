@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "VENV=%USERPROFILE%\.attendance-helper\venv"
if not exist "%VENV%\Scripts\python.exe" (
  echo 먼저 "출결 프로그램 실행.bat"을 한 번 실행해 구성 요소를 설치하세요.
  pause
  exit /b 1
)
"%VENV%\Scripts\python.exe" -m unittest discover -s tests -v
pause
