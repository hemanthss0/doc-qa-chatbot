@echo off
echo Starting FastAPI Backend...
cd backend
call venv\Scripts\activate.bat
uvicorn app.main:app --reload --port 8001
pause
