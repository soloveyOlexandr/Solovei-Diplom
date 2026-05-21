@echo off
title Frontend - Excel AI Assistant
setlocal

set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"

echo ============================================================
echo  Frontend - Excel AI Assistant
echo ============================================================
echo  Root: %ROOT%
echo.

cd /d "%ROOT%"
if errorlevel 1 (
    echo ERROR: cannot cd into "%ROOT%"
    goto end
)

echo Starting: npm start
echo ------------------------------------------------------------
call npm start
echo ------------------------------------------------------------
echo.
echo Frontend process exited with code %ERRORLEVEL%.

:end
echo.
echo Press any key to close this window...
pause >nul
endlocal
