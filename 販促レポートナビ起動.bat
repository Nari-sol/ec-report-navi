@echo off
pushd "%~dp0"
set "PYTHONPATH=%CD%;%PYTHONPATH%"

echo Starting Hansoku Report Navi...
echo Close this window to stop the app.
python -m streamlit run "%CD%\app.py"
if errorlevel 1 (
    echo.
    echo Failed to start Streamlit. Run: pip install -r requirements.txt
    pause
)
popd
