@echo off
echo ============================================
echo   Publishing Service Launcher
echo ============================================
echo.

REM Build all services first
echo [1/5] Building all services...
dotnet build WordOverlayProofreader.sln --configuration Release
if errorlevel 1 (
    echo Build failed!
    pause
    exit /b 1
)

echo.
echo [2/5] Publishing Service Launcher as single-file...
dotnet publish src/ServiceLauncher/ServiceLauncher.csproj ^
    --configuration Release ^
    --runtime win-x64 ^
    --self-contained true ^
    --output publish/Duraid ^
    /p:PublishSingleFile=true ^
    /p:IncludeNativeLibrariesForSelfExtract=true ^
    /p:PublishReadyToRun=true

if errorlevel 1 (
    echo Publish failed!
    pause
    exit /b 1
)

echo.
echo [3/5] Publishing services...
REM Publish Overlay
dotnet publish src/WordOverlayProofreader.Overlay/WordOverlayProofreader.Overlay.csproj ^
    --configuration Release ^
    --runtime win-x64 ^
    --self-contained true ^
    --output publish/Duraid/Services ^
    /p:PublishSingleFile=true

REM Publish Word Service (net48 doesn't support single-file, so publish as framework-dependent)
dotnet publish src/WordOverlayProofreader.Addin/WordOverlayProofreader.Addin.csproj ^
    --configuration Release ^
    --output publish/Duraid/Services

REM Publish Slack Service
dotnet publish src/SlackOverlayProofreader.Addin/SlackOverlayProofreader.Addin.csproj ^
    --configuration Release ^
    --runtime win-x64 ^
    --self-contained true ^
    --output publish/Duraid/Services ^
    /p:PublishSingleFile=true

REM Publish Notepad Service
dotnet publish src/NotepadOverlayProofreader.Addin/NotepadOverlayProofreader.Addin.csproj ^
    --configuration Release ^
    --runtime win-x64 ^
    --self-contained true ^
    --output publish/Duraid/Services ^
    /p:PublishSingleFile=true

echo.
echo [4/5] Renaming service executables...
cd publish\Duraid\Services
if exist WordOverlayProofreader.Overlay.exe ren WordOverlayProofreader.Overlay.exe Overlay.exe
if exist WordOverlayProofreader.Addin.exe ren WordOverlayProofreader.Addin.exe WordService.exe
if exist SlackOverlayProofreader.Addin.exe ren SlackOverlayProofreader.Addin.exe SlackService.exe
if exist NotepadOverlayProofreader.Addin.exe ren NotepadOverlayProofreader.Addin.exe NotepadService.exe
cd ..\..

echo.
echo [5/5] Creating README...
(
echo # Duraid Service Launcher Installation
echo.
echo ## Files
echo - Duraid.exe - Main launcher application
echo - Services\Overlay.exe - Overlay service
echo - Services\WordService.exe - Word service
echo - Services\SlackService.exe - Slack service
echo - Services\NotepadService.exe - Notepad service
echo.
echo ## Usage
echo 1. Run Duraid.exe
echo 2. Click "Start Services" button
echo 3. All services will start automatically in the background
echo.
echo ## Requirements
echo - Windows 10/11
echo - Microsoft Word (for Word service)
echo - Slack Desktop App (for Slack service)
echo - Notepad (for Notepad service)
) > publish\Duraid\README.txt

echo.
echo ============================================
echo   Publish Complete!
echo ============================================
echo.
echo Published files are in: publish\Duraid\
echo.
echo You can now distribute the entire "Duraid" folder.
echo.
pause

