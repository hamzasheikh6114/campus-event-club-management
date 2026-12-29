@echo off
setlocal
title Campus Event ^& Club Management System - Launcher
set "ROOT_DIR=%~dp0"

echo ============================================================
echo   Campus Event ^& Club Management System
echo   Starting PostgreSQL, FastAPI Backend, and React Frontend
echo ============================================================
echo.

:: 1. Check PostgreSQL 16 Windows service
echo [1/3] Checking PostgreSQL 16 service (postgresql-x64-16)...
sc query postgresql-x64-16 | find "RUNNING" >nul 2>&1
if %errorlevel% neq 0 (
    echo PostgreSQL service is not running. Attempting to start...
    net start postgresql-x64-16 >nul 2>&1
    if %errorlevel% neq 0 (
        echo [WARN] Could not start postgresql-x64-16 automatically ^(may require Administrator privileges^).
        echo        If needed, start it from Services ^(services.msc^) or an elevated terminal.
    ) else (
        echo [OK] PostgreSQL 16 started.
    )
) else (
    echo [OK] PostgreSQL 16 is already running on port 5432.
)
echo.

:: 2. Start FastAPI Backend (port 8000)
echo [2/3] Starting FastAPI Backend on http://127.0.0.1:8000 ...
pushd "%ROOT_DIR%backend"
start "CampusHub Backend (FastAPI - Port 8000)" cmd /k python -m uvicorn app.main:app --host 127.0.0.1 --port 8000 --reload
popd

:: 3. Start React + Vite Frontend (port 5173)
echo [3/3] Starting React Frontend on http://localhost:5173 ...
pushd "%ROOT_DIR%frontend"
start "CampusHub Frontend (Vite - Port 5173)" cmd /k npm run dev
popd

echo.
echo Waiting 4 seconds for servers to initialize...
timeout /t 4 /nobreak >nul

echo Opening Frontend and Swagger API Docs in your browser...
start "" "http://localhost:5173"
start "" "http://127.0.0.1:8000/docs"

echo.
echo ============================================================
echo   Project is running!
echo   - Frontend UI  : http://localhost:5173
echo   - Backend API  : http://127.0.0.1:8000
echo   - Swagger Docs : http://127.0.0.1:8000/docs
echo   - Health Ready : http://127.0.0.1:8000/health/ready
echo ============================================================
echo Close the two server terminal windows to stop the servers.
echo.
pause
