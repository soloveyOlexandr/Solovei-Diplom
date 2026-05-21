@echo off
title Backend - Excel AI Assistant
setlocal

set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"
set "BACKEND_DIR=%ROOT%\backend"
set "VENV_ACTIVATE=%BACKEND_DIR%\venv\Scripts\activate.bat"

echo ============================================================
echo  Backend - Excel AI Assistant
echo ============================================================
echo  Backend dir: %BACKEND_DIR%
echo.

cd /d "%BACKEND_DIR%"
if errorlevel 1 (
    echo ERROR: cannot cd into "%BACKEND_DIR%"
    goto end
)

if not exist "%VENV_ACTIVATE%" (
    echo ERROR: venv activate script not found:
    echo   %VENV_ACTIVATE%
    goto end
)

call "%VENV_ACTIVATE%"
if errorlevel 1 (
    echo ERROR: failed to activate venv.
    goto end
)

echo Python:
where python
echo.
echo Starting: python -m app.main
echo ------------------------------------------------------------
python -m app.main
echo ------------------------------------------------------------
echo.
echo Backend process exited with code %ERRORLEVEL%.

:end
echo.
echo Press any key to close this window...
pause >nul
endlocal
