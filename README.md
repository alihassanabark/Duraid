# WordOverlayProofreader

A Grammarly-style proofreading overlay for Microsoft Word using VSTO and WPF.

## ✨ Features

✅ **Multi-Application Support** - Works with Microsoft Word and Slack Desktop  
✅ **Read Document & Highlight Errors** - Scans text and identifies mistakes via AI server  
✅ **Color-Coded Underlines** - Different colors for different error types (spelling, grammar, style, etc.)  
✅ **Interactive Tooltips** - Click on underlines to see suggestions  
✅ **One-Click Corrections** - Accept suggestions to replace words instantly  
✅ **Auto-Scan Mode** - Automatically checks as you type (Word & Slack)  
✅ **Manual Scan Button** - Scan on demand via ribbon button (Word)

## 🚀 Quick Start

See **[QUICKSTART.md](QUICKSTART.md)** for a 3-step guide to get started immediately!

Or read **[USAGE.md](USAGE.md)** for comprehensive documentation.

## Prerequisites
- Windows 10/11
- Visual Studio 2022 with "Office/SharePoint development" workload
- Word for Windows (Office 365 / 2019)

## Project Structure
- `src/WordOverlayProofreader.Addin`: VSTO Add-in for Word.
- `src/SlackOverlayProofreader.Addin`: Desktop service for Slack.
- `src/WordOverlayProofreader.Overlay`: WPF Topmost Overlay (shared by both services).
- `src/SuggestionServer`: Mock WebSocket server for suggestions.

## How to Run

### Quick Start (Word Only)
Use the batch file:
```batch
start-test.bat
```

### Run Both Word + Slack Services
Use the combined batch file:
```batch
start-all-services.bat
```

### Manual Setup
1. **Build the Solution**: Open `WordOverlayProofreader.sln` and Build All.
2. **Start Overlay**: Run `WordOverlayProofreader.Overlay` project (shared by both services).
3. **Start Word Service**: Run `WordOverlayProofreader.Addin` project.
4. **Start Slack Service**: Run `SlackOverlayProofreader.Addin` project.
5. **Test**:
   - **Word**: Open a Word document and type. Press 's' to scan or enable auto-scan with 'a'.
   - **Slack**: Open Slack desktop app and type in a message composer. Auto-scan is enabled by default.
   - See squiggles in the overlay and interact with them.

## Quick Run Commands

### Running Both Word + Slack Services

**Option 1: Use Batch File (Easiest)**
```batch
start-all-services.bat
```

**Option 2: Manual (3 Terminals)**

1. **Build**:
   ```powershell
   dotnet build WordOverlayProofreader.sln
   ```

2. **Terminal 1 - Overlay** (shared by both):
   ```powershell
   dotnet run --project src/WordOverlayProofreader.Overlay/WordOverlayProofreader.Overlay.csproj
   ```

3. **Terminal 2 - Word Service**:
   ```powershell
   dotnet run --project src/WordOverlayProofreader.Addin/WordOverlayProofreader.Addin.csproj
   ```
   - Press 's' to scan, 'a' to toggle auto-scan, 'q' to quit

4. **Terminal 3 - Slack Service**:
   ```powershell
   dotnet run --project src/SlackOverlayProofreader.Addin/SlackOverlayProofreader.Addin.csproj
   ```
   - Auto-monitoring enabled by default
   - Press 'q' to quit

### Running Word Only

Use the existing batch file:
```batch
start-test.bat
```

Or manually:
- Run Overlay
- Run Word Add-in

## Architecture
See [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md).

## License
MIT
