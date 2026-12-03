@echo off
cd /d "%~dp0"
set "PY=python"
where py >nul 2>nul && set "PY=py -3"

:menu
cls
echo ===== Outlook Mail Digest =====
echo  1. Send digest to Telegram now  (mail since last run)
echo  2. Preview only, don't send     (mail since last run)
echo  3. Preview last 24 hours        (don't send)
echo  4. Exit
echo.
set "choice="
set /p choice=Choose 1-4: 

if not defined choice exit /b
if "%choice%"=="4" exit /b
echo.
if "%choice%"=="1" echo Sending to Telegram...& %PY% mail_digest.py
if "%choice%"=="2" %PY% mail_digest.py --dry-run
if "%choice%"=="3" %PY% mail_digest.py --dry-run --hours 24
echo.
pause
goto menu
