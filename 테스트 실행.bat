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
echo.
echo 결과의 skipped(건너뜀)는 이 컴퓨터에서 확인하지 못한 항목입니다. 위 목록에서 이유를 확인하세요.
echo (Excel이 없거나, 출결 원본 양식·특강 결과 파일이 없으면 해당 테스트를 건너뜁니다.)
pause
