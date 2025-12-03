Tracing the flow from `start-test.bat`. Reading the batch file and related files:


[5 tools called]


# Complete project flow guide

## Step-by-step flow when running `start-test.bat`

### Phase 1: Batch script execution (`start-test.bat`)

1. Script starts
   - File: `start-test.bat`
   - Shows instructions and waits for user to press a key

2. Starts overlay application
   - File: `start-test.bat` (line 14)
   - Executes: `WordOverlayProofreader.Overlay.exe`
   - Location: `src\WordOverlayProofreader.Overlay\bin\Debug\net8.0-windows\`
   - Waits 2 seconds

3. Starts add-in test application
   - File: `start-test.bat` (line 26)
   - Executes: `WordOverlayProofreader.Addin.exe`
   - Location: `src\WordOverlayProofreader.Addin\bin\Debug\net48\`

---

### Phase 2: Overlay application startup

4. WPF application initialization
   - File: `src/WordOverlayProofreader.Overlay/App.xaml`
   - Entry point: `StartupUri="OverlayWindow.xaml"`

5. Application startup code
   - File: `src/WordOverlayProofreader.Overlay/App.xaml.cs`
   - Method: `OnStartup()`
   - Actions:
     - Allocates console window
     - Creates `FloatingButton` instance
     - Creates `SuggestionsSidebar` instance
     - Both start hidden

6. Overlay window creation
   - File: `src/WordOverlayProofreader.Overlay/OverlayWindow.xaml`
   - Window: Transparent, topmost, full-screen overlay

7. Overlay window initialization
   - File: `src/WordOverlayProofreader.Overlay/OverlayWindow.xaml.cs`
   - Constructor: `OverlayWindow()`
   - Actions:
     - Initializes window
     - Starts named pipe server thread
     - Pipe name: `"WordOverlayProofreaderPipe"`

8. Window loaded event
   - File: `src/WordOverlayProofreader.Overlay/OverlayWindow.xaml.cs`
   - Method: `Window_Loaded()`
   - Actions:
     - Sets window to cover all monitors (`VirtualScreenLeft/Top/Width/Height`)
     - Sets canvas size to match window
     - Starts visibility timer (checks if Word is foreground)

9. Named pipe server starts
   - File: `src/WordOverlayProofreader.Overlay/OverlayWindow.xaml.cs`
   - Method: `StartPipeServer()` (async, background thread)
   - Actions:
     - Creates `NamedPipeServerStream` listening on `"WordOverlayProofreaderPipe"`
     - Waits for connections from add-in
     - Reads JSON suggestions when connected

---

### Phase 3: Add-in test application startup

10. Console application entry
    - File: `src/WordOverlayProofreader.Addin/Program.cs`
    - Method: `Main()`

11. Connect to Word
    - File: `src/WordOverlayProofreader.Addin/Program.cs` (line 28)
    - Uses: `Marshal.GetActiveObject("Word.Application")`
    - Gets running Word instance (Word must be open)

12. Create add-in instance
    - File: `src/WordOverlayProofreader.Addin/Program.cs` (line 40)
    - Creates: `new ThisAddIn()`

13. Initialize add-in
    - File: `src/WordOverlayProofreader.Addin/ThisAddIn.cs`
    - Method: `ThisAddIn_Startup()`
    - Actions:
      - Creates `SuggestionClient` (WebSocket client)
      - Creates `WordCoordinateHelper`
      - Hooks Word events: `WindowSelectionChange`, `DocumentChange`
      - Starts scan timer (disabled initially)
      - Starts named pipe listeners for acceptance/dismissal
      - If auto-scan enabled: schedules initial scan after 2 seconds

14. Command loop
    - File: `src/WordOverlayProofreader.Addin/Program.cs` (line 57)
    - Waits for keyboard input:
      - `s` → Manual scan
      - `a` → Toggle auto-scan
      - `q` → Quit

---

### Phase 4: Document scanning flow (when 's' is pressed or auto-scan triggers)

15. Scan document triggered
    - File: `src/WordOverlayProofreader.Addin/ThisAddIn.cs`
    - Method: `ScanDocument()` (called from Program.cs or timer)

16. Get document text
    - File: `src/WordOverlayProofreader.Addin/ThisAddIn.cs` (line 243)
    - Gets: `Application.ActiveDocument.Content.Text`
    - Checks if text changed (skips if unchanged)

17. Send to AI server
    - File: `src/WordOverlayProofreader.Addin/SuggestionClient.cs`
    - Method: `ScanAsync(text)`
    - Actions:
      - Connects to WebSocket: `wss://arabicdemo.abark.tech/ws/analyze`
      - Sends JSON: `{ text, requestId, accessToken, refreshToken }`
      - Starts receive loop in background

18. AI server responds
    - File: `src/WordOverlayProofreader.Addin/SuggestionClient.cs`
    - Method: `ReceiveLoop()` (background thread)
    - Receives: JSON array of suggestions
    - Parses suggestions
    - Fires: `SuggestionsReceived` event

19. Process suggestions
    - File: `src/WordOverlayProofreader.Addin/ThisAddIn.cs`
    - Method: `OnSuggestionsReceived()`
    - Actions:
      - Gets document text
      - Corrects suggestion offsets using `SuggestionOffsetCorrector`
      - Filters dismissed suggestions
      - For each suggestion:
        - Creates Word Range from offsets
        - Gets screen coordinates using `WordCoordinateHelper.GetScreenRect()`
        - Creates `SuggestionVisual` objects
      - Sends visuals to overlay via named pipe

20. Correct suggestion offsets
    - File: `src/WordOverlayProofreader.Addin/SuggestionOffsetCorrector.cs`
    - Method: `CorrectSuggestions()`
    - Actions:
      - Normalizes Arabic text (removes diacritics)
      - Uses fuzzy matching to find actual positions in document
      - Handles multiple occurrences
      - Maps normalized positions back to original

21. Calculate screen coordinates
    - File: `src/WordOverlayProofreader.Addin/WordCoordinateHelper.cs`
    - Method: `GetScreenRect(range)`
    - Actions:
      - Method 1: Tries `GetPoint()` on full range
      - Method 2: Calculates from start/end positions
      - Method 3: Measures character width ("ی") and multiplies
      - Returns: `System.Windows.Rect` in screen pixels

22. Send to overlay
    - File: `src/WordOverlayProofreader.Addin/ThisAddIn.cs`
    - Method: `SendToOverlay(visuals)`
    - Actions:
      - Connects to named pipe: `"WordOverlayProofreaderPipe"`
      - Serializes `SuggestionVisual` list to JSON
      - Sends JSON to overlay

---

### Phase 5: Overlay receives and renders suggestions

23. Overlay receives JSON
    - File: `src/WordOverlayProofreader.Overlay/OverlayWindow.xaml.cs`
    - Method: `StartPipeServer()` → reads JSON from pipe

24. Parse JSON suggestions
    - File: `src/WordOverlayProofreader.Overlay/OverlayWindow.xaml.cs` (line 62-111)
    - Actions:
      - Parses JSON manually (handles WPF Rect deserialization)
      - Creates `SuggestionVisual` objects
      - Dispatches to UI thread

25. Update suggestions
    - File: `src/WordOverlayProofreader.Overlay/OverlayWindow.xaml.cs`
    - Method: `UpdateSuggestions(suggestions)`
    - Actions:
      - Clears canvas
      - Gets DPI scale
      - Gets window position
      - For each suggestion:
        - Converts screen pixels to DIPs
        - Makes coordinates relative to window
        - Validates rect
        - Creates squiggle using `SquiggleRenderer`
        - Adds to canvas

26. Render squiggles
    - File: `src/WordOverlayProofreader.Overlay/SquiggleRenderer.cs`
    - Method: `CreateSquiggle(rect, type)`
    - Actions:
      - Creates Canvas container
      - Creates Path (colored underline)
      - Creates hit area (transparent rectangle for clicking)
      - Positions on canvas
      - Returns container element

27. Update UI widgets
    - File: `src/WordOverlayProofreader.Overlay/OverlayWindow.xaml.cs` (line 257)
    - Actions:
      - Updates `FloatingButton` with suggestion count
      - Updates `SuggestionsSidebar` with all suggestions
      - Shows/hides widgets based on suggestion count

---

### Phase 6: User interaction flow

28. User clicks on squiggle
    - File: `src/WordOverlayProofreader.Overlay/OverlayWindow.xaml.cs`
    - Method: `Squiggle_Click()`
    - Actions:
      - Gets `SuggestionVisual` from Tag
      - Stores in `_currentSuggestion` field
      - Opens tooltip popup
      - Sets `SuggestionsList.ItemsSource`

29. User clicks "Apply" button
    - File: `src/WordOverlayProofreader.Overlay/OverlayWindow.xaml.cs`
    - Method: `ApplySuggestion_Click()`
    - Actions:
      - Gets suggestion from `_currentSuggestion` or DataContext
      - Closes tooltip
      - Connects to named pipe: `"WordOverlayAcceptPipe"`
      - Sends suggestion ID to add-in
      - Removes squiggle from canvas

30. Add-in receives acceptance
    - File: `src/WordOverlayProofreader.Addin/ThisAddIn.cs`
    - Method: `ListenForAcceptance()` (background thread)
    - Actions:
      - Listens on `"WordOverlayAcceptPipe"`
      - Receives suggestion ID
      - Calls `ApplySuggestion(suggestionId)`

31. Apply suggestion in Word
    - File: `src/WordOverlayProofreader.Addin/ThisAddIn.cs`
    - Method: `ApplySuggestion(suggestionId)`
    - Actions:
      - Finds suggestion in `_currentSuggestions`
      - Gets Word Range from offsets
      - Replaces text: `range.Text = suggestion.suggestion`
      - Removes from current suggestions
      - Triggers re-scan after 1 second

32. Re-scan document
    - Flow repeats from Step 15
    - Document is scanned again
    - New suggestions are displayed
    - Applied suggestion should be gone

---

### Phase 7: Auto-scan flow (if enabled)

33. Word document changes
    - File: `src/WordOverlayProofreader.Addin/ThisAddIn.cs`
    - Event: `Application_DocumentChange()` or `Application_WindowSelectionChange()`
    - Actions:
      - If auto-scan enabled: resets scan timer (3.5 second debounce)

34. Timer fires
    - File: `src/WordOverlayProofreader.Addin/ThisAddIn.cs`
    - Method: `OnScanTimerTick()`
    - Actions:
      - Checks minimum time between scans (3 seconds)
      - Calls `ScanDocument()`
      - Flow continues from Step 15

---

### Phase 8: Visibility management

35. Visibility timer checks
    - File: `src/WordOverlayProofreader.Overlay/OverlayWindow.xaml.cs`
    - Method: `VisibilityTimer_Tick()` (every 500ms)
    - Actions:
      - Gets foreground window
      - If Word is foreground: Shows overlay
      - If other app is foreground: Hides overlay
      - Keeps overlay visible if user is interacting with it

---

## File summary by component

### Add-in component (`WordOverlayProofreader.Addin`)
- `Program.cs` - Console test app entry point
- `ThisAddIn.cs` - Main add-in logic, event handlers
- `SuggestionClient.cs` - WebSocket client to AI server
- `WordCoordinateHelper.cs` - Converts Word ranges to screen coordinates
- `SuggestionOffsetCorrector.cs` - Corrects suggestion offsets with fuzzy matching
- `Ribbon.cs` - Word Ribbon UI integration
- `Ribbon.xml` - Ribbon XML definition

### Overlay component (`WordOverlayProofreader.Overlay`)
- `App.xaml` / `App.xaml.cs` - WPF application entry point
- `OverlayWindow.xaml` / `OverlayWindow.xaml.cs` - Main overlay window
- `SquiggleRenderer.cs` - Creates WPF squiggle graphics
- `FloatingButton.xaml` / `FloatingButton.xaml.cs` - Floating button widget
- `SuggestionsSidebar.xaml` / `SuggestionsSidebar.xaml.cs` - Sidebar with all suggestions
- `SuggestionWidget.xaml` / `SuggestionWidget.xaml.cs` - Individual suggestion widget (unused)

### Server component (`SuggestionServer`)
- `Program.cs` - Mock WebSocket server (for testing)

---

## Communication channels

1. Add-in ↔ AI Server: WebSocket (`wss://arabicdemo.abark.tech/ws/analyze`)
2. Add-in → Overlay: Named Pipe (`WordOverlayProofreaderPipe`)
3. Overlay → Add-in (Accept): Named Pipe (`WordOverlayAcceptPipe`)
4. Overlay → Add-in (Dismiss): Named Pipe (`WordOverlayDismissPipe`)

This is the complete flow from startup to user interaction.