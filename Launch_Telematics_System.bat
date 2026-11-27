@echo off
title Fleet Telematics Reporting Automation Engine
cd /d "C:\Users\USER\Desktop\AIBrain"
echo ===================================================================
echo       FLEET TELEMATICS LOCAL REPORTING AUTOMATION SYSTEM
echo ===================================================================
echo [1/2] Verifying Python Environment...
python -c "import streamlit, openpyxl, pandas, requests; print('All core modules verified OK.')"
if %ERRORLEVEL% NEQ 0 (
    echo [ERROR] Required packages not found. Running pip install...
    pip install streamlit requests pandas python-dotenv openpyxl xlrd lxml
)
echo [2/2] Launching Streamlit Dashboard...
echo Opening in default browser at http://localhost:8501 ...
python -m streamlit run telematics_system/ui/app.py --server.headless false --browser.gatherUsageStats false
pause
