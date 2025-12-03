# Publishing Service Launcher for Distribution

## Overview
This guide explains how to create a single installable EXE file that users can run to start all services without any command prompts.

## Changes Made

### 1. Services Run Without Console Windows
- All services (`WordService`, `SlackService`, `NotepadService`, `Overlay`) are now configured as `WinExe` instead of `Exe`
- Console allocation code removed from service `Program.cs` files
- Services run silently in the background

### 2. Launcher Starts Services Hidden
- Launcher uses `CreateNoWindow = true` and `WindowStyle = Hidden` when starting services
- No command prompts will appear when services start

### 3. Single-File Publishing
- Launcher can be published as a single-file EXE
- Services are published alongside the launcher in a `Services` folder

## Publishing Steps

### Option 1: Use the Batch Script (Recommended)
```batch
publish-launcher.bat
```

This script will:
1. Build all services in Release mode
2. Publish the launcher as a single-file EXE
3. Publish all services as single-file EXEs
4. Rename service EXEs to friendly names
5. Create a README.txt file

Output will be in: `publish/ServiceLauncher/`

### Option 2: Manual Publishing

#### Step 1: Build All Services
```batch
dotnet build WordOverlayProofreader.sln --configuration Release
```

#### Step 2: Publish Launcher
```batch
dotnet publish src/ServiceLauncher/ServiceLauncher.csproj ^
    --configuration Release ^
    --runtime win-x64 ^
    --self-contained true ^
    --output publish/ServiceLauncher ^
    /p:PublishSingleFile=true ^
    /p:IncludeNativeLibrariesForSelfExtract=true ^
    /p:PublishReadyToRun=true
```

#### Step 3: Publish Services
```batch
REM Create Services folder
mkdir publish\ServiceLauncher\Services

REM Publish each service
dotnet publish src/WordOverlayProofreader.Overlay/WordOverlayProofreader.Overlay.csproj --configuration Release --runtime win-x64 --self-contained true --output publish/ServiceLauncher/Services /p:PublishSingleFile=true

dotnet publish src/WordOverlayProofreader.Addin/WordOverlayProofreader.Addin.csproj --configuration Release --runtime win-x64 --self-contained true --output publish/ServiceLauncher/Services /p:PublishSingleFile=true

dotnet publish src/SlackOverlayProofreader.Addin/SlackOverlayProofreader.Addin.csproj --configuration Release --runtime win-x64 --self-contained true --output publish/ServiceLauncher/Services /p:PublishSingleFile=true

dotnet publish src/NotepadOverlayProofreader.Addin/NotepadOverlayProofreader.Addin.csproj --configuration Release --runtime win-x64 --self-contained true --output publish/ServiceLauncher/Services /p:PublishSingleFile=true
```

#### Step 4: Rename Service EXEs
```batch
cd publish\ServiceLauncher\Services
ren WordOverlayProofreader.Overlay.exe Overlay.exe
ren WordOverlayProofreader.Addin.exe WordService.exe
ren SlackOverlayProofreader.Addin.exe SlackService.exe
ren NotepadOverlayProofreader.Addin.exe NotepadService.exe
```

## Distribution Structure

After publishing, the `publish/ServiceLauncher` folder will contain:

```
ServiceLauncher/
├── ServiceLauncher.exe          (Main launcher - single file)
├── Services/
│   ├── Overlay.exe              (Overlay service - single file)
│   ├── WordService.exe          (Word service - single file)
│   ├── SlackService.exe         (Slack service - single file)
│   └── NotepadService.exe       (Notepad service - single file)
└── README.txt                   (Instructions)
```

## User Experience

1. User receives the `ServiceLauncher` folder
2. User runs `ServiceLauncher.exe`
3. Launcher window appears with "Start Services" button
4. User clicks "Start Services"
5. All services start silently in the background (no console windows)
6. Launcher closes automatically after 2 seconds
7. Services continue running in the background

## Requirements

- Windows 10/11 (64-bit)
- .NET 8.0 Runtime (included in self-contained deployment)
- Microsoft Word (for Word service)
- Slack Desktop App (for Slack service)
- Notepad (for Notepad service)

## Notes

- Services run as background processes - they won't show console windows
- To stop services, users need to close them via Task Manager or restart their computer
- The launcher automatically detects whether it's running from a published deployment or development environment

