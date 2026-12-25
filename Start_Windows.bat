@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  py -3 -m venv .venv || python -m venv .venv || goto fail
)
if not exist ".venv\ready.txt" (
  .venv\Scripts\python.exe -m pip install -r requirements.txt || goto fail
  echo ready>.venv\ready.txt
)
.venv\Scripts\python.exe -m streamlit run app.py --server.address=127.0.0.1 --browser.gatherUsageStats=false
:fail
pause
