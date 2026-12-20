@echo off
rem Builds TDSDetective.exe on a Windows PC that has Python 3.11 or later (python.org) and internet access.
cd /d "%~dp0"
set PY=py -3
%PY% --version >nul 2>&1 || set PY=python
%PY% -m venv .venv || goto fail
call .venv\Scripts\activate.bat || goto fail
python -m pip install -r requirements.txt pyinstaller || goto fail
python -m unittest discover -s tests || goto fail
pyinstaller --noconfirm --clean --onefile --console --name TDSDetective --collect-all reportlab tds_detective.py || goto fail
dist\TDSDetective.exe --selftest || goto fail
echo.
echo DONE. Your program is dist\TDSDetective.exe
pause
exit /b 0
:fail
echo.
echo BUILD FAILED. Copy the messages above and send them for fixing.
pause
exit /b 1
