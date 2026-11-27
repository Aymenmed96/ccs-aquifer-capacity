@echo off
cd /d "%~dp0"
echo Starting CCS Analytical Capacity Web App...
".venv\Scripts\streamlit.exe" run app.py --browser.gatherUsageStats false
pause
