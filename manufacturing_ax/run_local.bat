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
set MANUFACTURING_LOCAL_MODE=1
python -m streamlit run app.py
if errorlevel 1 goto failed
goto end
:failed
echo 실행에 실패했습니다. Python 3.13 설치와 오류 메시지를 확인하세요.
pause
:end
endlocal
