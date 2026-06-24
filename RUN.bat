@echo off
cd /d "%~dp0"
echo Installing packages if needed...
pip install -q pandas openpyxl xlsxwriter streamlit
echo.
echo Starting Purchase Analytics...
echo Your browser will open. If not, go to: http://localhost:8501
echo.
streamlit run app.py --server.headless true
pause
