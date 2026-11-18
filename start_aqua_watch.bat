
@echo off
cd /d C:\Users\User\AQUA_WATCH
.venv\Scripts\python.exe -m uvicorn main:app --host 0.0.0.0 --port 8000 >> server.log 2>&1
