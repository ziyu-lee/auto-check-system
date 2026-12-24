@echo off
cd /d %~dp0
if not exist uploads mkdir uploads
pip install -r requirements.txt
python app.py
pause
