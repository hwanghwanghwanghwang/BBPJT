@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Python 가상환경이 없습니다. README.md의 설치 방법을 먼저 진행해 주세요.
  pause
  exit /b 1
)
".venv\Scripts\python.exe" batch.py
if errorlevel 1 (
  echo.
  echo 처리 중 오류가 발생했습니다. 위 메시지를 확인해 주세요.
  pause
  exit /b 1
)
echo.
echo 결과 파일이 output 폴더에 저장되었습니다.
pause
