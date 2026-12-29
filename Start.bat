@echo off
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" goto install
python -m venv .venv || goto fail
:install
if exist ".venv\ready" goto run
.venv\Scripts\python.exe -m pip install -r requirements.txt || goto fail
echo ok > .venv\ready
:run
.venv\Scripts\python.exe -m streamlit run app.py --server.address localhost --browser.gatherUsageStats false
if not errorlevel 1 exit /b
:fail
echo Check that Python 3.12 is on PATH and that you are online for first setup.
pause
