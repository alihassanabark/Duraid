@echo off
setlocal EnableDelayedExpansion

echo ============================================
echo   Word + Slack + Notepad Overlay Proofreader
echo ============================================
echo.
echo BEFORE RUNNING:
echo - Open Microsoft Word
echo - Open Slack Desktop App
echo - Open Notepad
echo.

:menu
cls
echo ============================================
echo   Word + Slack + Notepad Overlay Proofreader
echo ============================================
echo.
echo Options:
echo   1. Start All Services
echo   2. Stop All Services
echo   3. Exit
echo.
choice /c 123 /n /m "Select option (1-3): "

if errorlevel 3 goto exit
if errorlevel 2 goto stop_services
if errorlevel 1 goto start_services
goto menu

:start_services
echo.
echo [1/4] Starting Overlay Application (shared)...
start "Overlay" "src\WordOverlayProofreader.Overlay\bin\Debug\net8.0-windows\WordOverlayProofreader.Overlay.exe"
set /a OVERLAY_PID=!errorlevel!
timeout /t 2 /nobreak > nul

echo [2/4] Starting Word Service...
start "Word Service" "src\WordOverlayProofreader.Addin\bin\Debug\net48\WordOverlayProofreader.Addin.exe"
set /a WORD_PID=!errorlevel!
timeout /t 2 /nobreak > nul

echo [3/4] Starting Slack Service...
start "Slack Service" "src\SlackOverlayProofreader.Addin\bin\Debug\net8.0-windows\SlackOverlayProofreader.Addin.exe"
set /a SLACK_PID=!errorlevel!
timeout /t 2 /nobreak > nul

echo [4/4] Starting Notepad Service...
start "Notepad Service" "src\NotepadOverlayProofreader.Addin\bin\Debug\net8.0-windows\NotepadOverlayProofreader.Addin.exe"
set /a NOTEPAD_PID=!errorlevel!
timeout /t 2 /nobreak > nul

echo.
echo ============================================
echo   All Services Started!
echo ============================================
echo.
echo Services Running:
echo   - Overlay: Check the overlay window (shared by all)
echo   - Word Service: Press 's' to scan, 'a' for auto-scan, 'q' to quit
echo   - Slack Service: Auto-monitoring (check console for status)
echo   - Notepad Service: Auto-monitoring (check console for status)
echo.
echo Process IDs:
echo   - Overlay: !OVERLAY_PID!
echo   - Word Service: !WORD_PID!
echo   - Slack Service: !SLACK_PID!
echo   - Notepad Service: !NOTEPAD_PID!
echo.
echo All services are running in separate windows.
echo.
choice /c MR /n /m "Press M to return to Menu or R to Stop All Services and Return to Menu: "

if errorlevel 2 goto stop_services_menu
if errorlevel 1 goto menu
goto menu

:stop_services
echo.
echo [1/4] Stopping Overlay Application...
taskkill /f /fi "WindowTitle eq Overlay*" >nul 2>&1
taskkill /f /im "WordOverlayProofreader.Overlay.exe" >nul 2>&1
timeout /t 1 /nobreak > nul

echo [2/4] Stopping Word Service...
taskkill /f /fi "WindowTitle eq Word Service*" >nul 2>&1
taskkill /f /im "WordOverlayProofreader.Addin.exe" >nul 2>&1
timeout /t 1 /nobreak > nul

echo [3/4] Stopping Slack Service...
taskkill /f /fi "WindowTitle eq Slack Service*" >nul 2>&1
taskkill /f /im "SlackOverlayProofreader.Addin.exe" >nul 2>&1
timeout /t 1 /nobreak > nul

echo [4/4] Stopping Notepad Service...
taskkill /f /fi "WindowTitle eq Notepad Service*" >nul 2>&1
taskkill /f /im "NotepadOverlayProofreader.Addin.exe" >nul 2>&1
timeout /t 1 /nobreak > nul

echo.
echo ============================================
echo   All Services Stopped!
echo ============================================
echo.
timeout /t 2 /nobreak > nul
goto menu

:stop_services_menu
goto stop_services

:exit
echo.
echo Stopping all services before exit...
goto stop_services_exit

:stop_services_exit
echo.
echo [1/4] Stopping Overlay Application...
taskkill /f /fi "WindowTitle eq Overlay*" >nul 2>&1
taskkill /f /im "WordOverlayProofreader.Overlay.exe" >nul 2>&1
timeout /t 1 /nobreak > nul

echo [2/4] Stopping Word Service...
taskkill /f /fi "WindowTitle eq Word Service*" >nul 2>&1
taskkill /f /im "WordOverlayProofreader.Addin.exe" >nul 2>&1
timeout /t 1 /nobreak > nul

echo [3/4] Stopping Slack Service...
taskkill /f /fi "WindowTitle eq Slack Service*" >nul 2>&1
taskkill /f /im "SlackOverlayProofreader.Addin.exe" >nul 2>&1
timeout /t 1 /nobreak > nul

echo [4/4] Stopping Notepad Service...
taskkill /f /fi "WindowTitle eq Notepad Service*" >nul 2>&1
taskkill /f /im "NotepadOverlayProofreader.Addin.exe" >nul 2>&1
timeout /t 1 /nobreak > nul

echo.
echo All services have been stopped.
echo.
echo Goodbye!
timeout /t 2 /nobreak > nul
exit

:kill_by_pid
if "%1" neq "" (
    taskkill /pid %1 /f >nul 2>&1
)
exit /b