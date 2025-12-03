# Slack Overlay Proofreader Service

A desktop service that provides Grammarly-style proofreading for Slack desktop application.

## Overview

This service monitors the Slack desktop application and provides real-time grammar and spelling suggestions as you type. It uses the same AI suggestion server as the Word integration.

## Architecture

The Slack service consists of:

1. **SlackService** - Main service that orchestrates text extraction, suggestion processing, and overlay communication
2. **SlackTextExtractor** - Uses UI Automation to extract text from Slack's message composer
3. **SlackCoordinateHelper** - Calculates screen coordinates for text ranges in Slack UI
4. **SuggestionClient** - Communicates with the AI suggestion server via WebSocket
5. **SuggestionOffsetCorrector** - Corrects suggestion offsets using fuzzy matching

## How It Works

1. **Text Monitoring**: The service monitors Slack desktop app every 2 seconds
2. **Text Extraction**: Uses Windows UI Automation to extract text from the active Slack composer
3. **AI Analysis**: Sends text to the AI suggestion server via WebSocket
4. **Coordinate Mapping**: Calculates screen coordinates for each suggestion
5. **Overlay Display**: Sends suggestions to the overlay window via named pipes
6. **User Interaction**: Handles accept/dismiss actions and applies corrections to Slack

## Prerequisites

- Windows 10/11
- .NET 8.0 Runtime
- Slack Desktop application installed and running
- Overlay application running (can reuse `WordOverlayProofreader.Overlay`)

## Running the Service

1. **Build the project**:
   ```powershell
   dotnet build src/SlackOverlayProofreader.Addin/SlackOverlayProofreader.Addin.csproj
   ```

2. **Run the service**:
   ```powershell
   dotnet run --project src/SlackOverlayProofreader.Addin/SlackOverlayProofreader.Addin.csproj
   ```

3. **Start the overlay** (if not already running):
   ```powershell
   dotnet run --project src/WordOverlayProofreader.Overlay/WordOverlayProofreader.Overlay.csproj
   ```

## Features

- ✅ **Auto-scan**: Automatically scans text as you type (3-second debounce)
- ✅ **Real-time suggestions**: Displays colored underlines for errors
- ✅ **One-click corrections**: Accept suggestions to replace text instantly
- ✅ **Dismiss suggestions**: Ignore suggestions you don't want
- ✅ **Multi-language support**: Works with Arabic and English text
- ✅ **Smart offset correction**: Handles text normalization and fuzzy matching

## Communication Channels

- **Service → Overlay**: Named Pipe (`SlackOverlayProofreaderPipe`)
- **Overlay → Service (Accept)**: Named Pipe (`SlackOverlayAcceptPipe`)
- **Overlay → Service (Dismiss)**: Named Pipe (`SlackOverlayDismissPipe`)
- **Service → AI Server**: WebSocket (`wss://arabicdemo.abark.tech/ws/analyze`)

## Limitations

- Text extraction relies on UI Automation, which may not work perfectly with all Slack versions
- Coordinate mapping is approximate (based on character width estimation)
- Text replacement uses UI Automation, which may have limitations with rich text

## Troubleshooting

### Service can't find Slack window
- Make sure Slack desktop app is running
- Check if Slack process name matches (try "Slack" or "slack")
- Verify Slack window is not minimized

### Text extraction fails
- Ensure Slack composer is focused/active
- Check if UI Automation is working (may require admin privileges)
- Try clicking in the composer field before typing

### Overlay not showing suggestions
- Verify overlay application is running
- Check named pipe connections in console logs
- Ensure overlay is listening on `SlackOverlayProofreaderPipe`

## Integration with Existing Overlay

The existing `WordOverlayProofreader.Overlay` can be modified to support both Word and Slack by:
1. Listening on both pipe names (`WordOverlayProofreaderPipe` and `SlackOverlayProofreaderPipe`)
2. Handling acceptance/dismissal for both services
3. Using the same UI components (floating button, sidebar, squiggles)

## Development Notes

- Uses .NET 8.0 (modern async/await patterns)
- UI Automation for Electron app interaction
- Named pipes for IPC (same pattern as Word integration)
- Reuses suggestion server and offset correction logic from Word version

