@echo off
title Income Consolidator
cd /d "%~dp0"
set PYTHONUTF8=1

if not exist "venv\Scripts\python.exe" (
    echo Run setup.bat once first.
    pause
    exit /b 1
)
if not exist "service_account.json" (
    echo service_account.json is missing from this folder.
    pause
    exit /b 1
)

rem If the app is already running, just open it in the browser.
netstat -ano | findstr /c:"127.0.0.1:8501 " | findstr /c:"LISTENING" >nul
if not errorlevel 1 (
    start "" "http://127.0.0.1:8501"
    exit /b 0
)

"venv\Scripts\python.exe" -m streamlit run app.py --server.address 127.0.0.1 --server.port 8501 --server.headless false --server.showEmailPrompt false --browser.gatherUsageStats false
if errorlevel 1 (
    echo The app stopped with an error. See the messages above.
    pause
)