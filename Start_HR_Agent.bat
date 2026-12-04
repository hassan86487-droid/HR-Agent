@echo off
cd /d %~dp0
echo Installing requirements (first time only)...
pip install -r requirements.txt
echo.
echo Starting HR Agent... Browser khud khulega.
start http://localhost:5000
python app.py
pause
