@echo off
echo Installing Streamlit dependencies (first run only)...
cd /d "%~dp0"
python -m pip install -r requirements.txt
python -m streamlit run app.py
pause
