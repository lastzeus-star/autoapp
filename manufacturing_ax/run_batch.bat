@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  py -3.13 -m venv .venv
  if errorlevel 1 (
    echo Python 3.13을 찾지 못했습니다. Python 3.13 설치 후 다시 실행하세요.
    pause
    exit /b 1
  )
)
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
  echo 라이브러리 설치에 실패했습니다.
  pause
  exit /b 1
)
".venv\Scripts\python.exe" batch.py
if errorlevel 1 (
  echo 일괄 처리를 완료하지 못했습니다.
  pause
  exit /b 1
)
pause
