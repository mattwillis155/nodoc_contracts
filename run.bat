@echo off
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe (
    py -3 -m venv .venv || python -m venv .venv
)
if not exist .venv\Scripts\python.exe (
    echo Python was not found. Install it from python.org and run this again.
    pause
    exit /b 1
)
.venv\Scripts\python.exe -m pip install --quiet -r requirements.txt || (pause & exit /b 1)
.venv\Scripts\python.exe -m streamlit run app.py --server.address localhost
pause
