# NotepadOverlayProofreader.Addin

This project provides a proofreading service for Windows 11 Notepad, integrating with the shared WPF overlay.

## Features

- Monitors Notepad for text changes.
- Extracts text using UI Automation.
- Sends text to the AI suggestion server.
- Receives and processes suggestions.
- Displays suggestions via the `WordOverlayProofreader.Overlay` application.
- Applies corrections directly to Notepad.

## How to Run

1. **Build the solution**: Ensure `WordOverlayProofreader.sln` is built.
2. **Start the Overlay**: Run `WordOverlayProofreader.Overlay.exe` (from `src\WordOverlayProofreader.Overlay\bin\Debug\net8.0-windows\`).
3. **Start the Notepad Service**: Run `NotepadOverlayProofreader.Addin.exe` (from `src\NotepadOverlayProofreader.Addin\bin\Debug\net8.0-windows\`).
   - Make sure Notepad is open.

## Communication

- **Notepad Service → AI Server**: WebSocket (`wss://arabicdemo.abark.tech/ws/analyze`)
- **Notepad Service → Overlay**: Named Pipe (`NotepadOverlayProofreaderPipe`)
- **Overlay → Notepad Service (Accept)**: Named Pipe (`NotepadOverlayAcceptPipe`)
- **Overlay → Notepad Service (Dismiss)**: Named Pipe (`NotepadOverlayDismissPipe`)

## Architecture

- **NotepadTextExtractor**: Uses UI Automation to find and interact with Notepad's Edit control.
- **NotepadCoordinateHelper**: Calculates screen coordinates for text ranges using TextPattern.
- **NotepadService**: Main orchestrator that monitors text changes and manages suggestions.
- **SuggestionClient**: WebSocket client for AI server communication.
- **SuggestionOffsetCorrector**: Corrects suggestion offsets using fuzzy matching.

## Notes

- Notepad uses a standard Windows Edit control, making it easier to interact with than Slack.
- TextPattern is used for accurate coordinate calculation.
- Auto-scan is enabled by default (checks every 2 seconds).

