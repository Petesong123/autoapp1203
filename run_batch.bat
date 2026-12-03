@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Python 가상환경을 생성합니다...
  py -3.13 -m venv .venv
  if errorlevel 1 goto failed
  call ".venv\Scripts\activate.bat"
  python -m pip install --upgrade pip
  python -m pip install -r requirements.txt
  if errorlevel 1 goto failed
)
call ".venv\Scripts\activate.bat"
python batch.py
if errorlevel 1 goto failed
echo.
echo 작업이 완료되었습니다. output 폴더를 확인하세요.
pause
goto end
:failed
echo 실행에 실패했습니다. input 폴더와 오류 메시지를 확인하세요.
pause
:end
endlocal
