@echo off
chcp 65001 >nul
cd /d "%~dp0"
python -c "import streamlit, plotly" 2>nul || python -m pip install -r requirements.txt
python -m streamlit run app.py
pause
