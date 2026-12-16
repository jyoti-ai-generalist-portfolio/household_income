@echo off
cd /d "%~dp0"
where py >nul 2>nul && (set "PY=py -3") || (set "PY=python")

%PY% -m venv venv
if errorlevel 1 goto fail
"venv\Scripts\python.exe" -m pip install --upgrade pip
"venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto fail

echo Setup complete. You can now use run_app.bat.
pause
exit /b 0

:fail
echo Setup failed. See the messages above.
pause
exit /b 1