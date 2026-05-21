@echo off
setlocal EnableDelayedExpansion
title Excel AI Assistant - Launcher

:: ============================================================
:: Excel AI Assistant - Launcher
:: Запускає Ollama (якщо не працює), backend і frontend.
:: Helper-скрипти _run_backend.bat і _run_frontend.bat мають
:: лежати поруч — вони утримують вікна відкритими навіть при
:: помилках, щоб було видно traceback.
:: ============================================================

set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"

set "BACKEND_DIR=%ROOT%\backend"
set "VENV_ACTIVATE=%BACKEND_DIR%\venv\Scripts\activate.bat"
set "RUN_BACKEND=%ROOT%\_run_backend.bat"
set "RUN_FRONTEND=%ROOT%\_run_frontend.bat"

echo.
echo ============================================================
echo  Excel AI Assistant - Starting...
echo ============================================================
echo  Root: %ROOT%
echo.

:: ---------- [1/4] Перевірка venv і helper-скриптів ----------
echo [1/4] Checking environment...
if not exist "%VENV_ACTIVATE%" (
    echo    ERROR: venv not found at:
    echo    %VENV_ACTIVATE%
    echo.
    echo    Create it first:
    echo      cd "%BACKEND_DIR%"
    echo      python -m venv venv
    echo      venv\Scripts\activate
    echo      pip install -r requirements.txt
    echo.
    pause
    exit /b 1
)
if not exist "%RUN_BACKEND%" (
    echo    ERROR: helper script not found: %RUN_BACKEND%
    pause
    exit /b 1
)
if not exist "%RUN_FRONTEND%" (
    echo    ERROR: helper script not found: %RUN_FRONTEND%
    pause
    exit /b 1
)
echo    venv and helpers OK
echo.

:: ---------- [2/4] Перевірка / запуск Ollama ----------
echo [2/4] Checking Ollama...
call :check_http 11434 /api/tags
if "!HTTP_CODE!"=="200" (
    echo    Ollama already running OK
) else (
    echo    Ollama not running - starting it...
    start "Ollama" /min cmd /c "ollama serve"
    echo    Waiting for Ollama to be ready...
    set /a TRIES=0
    :wait_ollama
    timeout /t 1 /nobreak >nul
    set /a TRIES+=1
    call :check_http 11434 /api/tags
    if "!HTTP_CODE!"=="200" (
        echo    Ollama is up OK
        goto after_ollama
    )
    if !TRIES! LSS 15 goto wait_ollama
    echo    WARNING: Ollama did not respond in 15 sec.
    echo    Backend will start anyway, but /health will be degraded.
)
:after_ollama
echo.

:: ---------- [3/4] Перевірка порту 8000 ----------
echo [3/4] Checking port 8000...
call :check_port_8000
echo.

:: ---------- [4/4] Запуск backend + frontend ----------
echo [4/4] Starting Backend and Frontend...
start "Backend - Excel AI Assistant" cmd /k call "%RUN_BACKEND%"

echo    Waiting for backend to be ready...
set /a TRIES=0
:wait_backend
timeout /t 1 /nobreak >nul
set /a TRIES+=1
call :check_http 8000 /health
if "!HTTP_CODE!"=="200" (
    echo    Backend is up OK
    goto start_frontend
)
if !TRIES! LSS 25 goto wait_backend
echo    WARNING: Backend did not respond in 25 sec.
echo    Check the "Backend - Excel AI Assistant" window for errors.

:start_frontend
start "Frontend - Excel AI Assistant" cmd /k call "%RUN_FRONTEND%"

echo.
echo ============================================================
echo  All services started. You can close this window.
echo    Backend:  http://localhost:8000/health
echo    Frontend: https://localhost:3000
echo ============================================================
echo.
pause >nul
endlocal
exit /b 0

:: ============================================================
:: Subroutine: HTTP GET http://localhost:PORT/PATH → HTTP_CODE
:: ============================================================
:check_http
set "HTTP_CODE=000"
curl -s -o nul -w "%%{http_code}" "http://localhost:%~1%~2" > "%TEMP%\http_check.txt" 2>nul
if exist "%TEMP%\http_check.txt" (
    set /p HTTP_CODE=<"%TEMP%\http_check.txt"
    del "%TEMP%\http_check.txt" >nul 2>nul
)
exit /b 0

:: ============================================================
:: Subroutine: перевірити чи порт 8000 зайнятий і запропонувати
:: вбити процес. Без вкладених if-блоків, щоб CMD не ламався.
:: ============================================================
:check_port_8000
set "PORT_PID="
for /f "tokens=5" %%P in ('netstat -ano ^| findstr "LISTENING" ^| findstr ":8000 "') do set "PORT_PID=%%P"
if not defined PORT_PID (
    echo    Port 8000 is free OK
    exit /b 0
)
echo    WARNING: port 8000 is in use by PID !PORT_PID!.
choice /C YN /M "    Kill existing process on port 8000"
if errorlevel 2 exit /b 0
echo    Killing PID !PORT_PID! ...
taskkill /PID !PORT_PID! /F >nul 2>nul
timeout /t 1 /nobreak >nul
exit /b 0
