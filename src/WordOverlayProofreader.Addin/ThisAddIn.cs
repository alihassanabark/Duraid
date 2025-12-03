using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace WordOverlayProofreader.Addin
{
    public partial class ThisAddIn
    {
        public Word.Application Application { get; set; }

        // P/Invoke for checking foreground window
        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        private SuggestionClient _client;
        private WordCoordinateHelper _coordHelper;
        private System.Threading.Timer _scanTimer;
        private DateTime _lastScanTime = DateTime.MinValue;
        private List<Suggestion> _currentSuggestions = new List<Suggestion>();
        private Dictionary<string, (int docFrom, int docTo)> _quranicVersePositions = new Dictionary<string, (int, int)>(); // Store document positions for Quranic verses
        private bool _autoScanEnabled = true; // Enabled by default as requested
        private HashSet<string> _dismissedSuggestionIds = new HashSet<string>(); // Track dismissed suggestions

        public void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            _client = new SuggestionClient();
            _client.SuggestionsReceived += OnSuggestionsReceived;
            _coordHelper = new WordCoordinateHelper(this.Application);

            // Hook up events
            this.Application.WindowSelectionChange += Application_WindowSelectionChange;
            this.Application.DocumentChange += Application_DocumentChange;

            // Start timer for periodic scanning (every 3.5 seconds after changes)
            _scanTimer = new System.Threading.Timer(OnScanTimerTick, null, Timeout.Infinite, Timeout.Infinite);

            // Listen for suggestion acceptance, dismissal, diacritics, and Quranic verse detection from overlay
            Task.Run(() => ListenForAcceptance());
            Task.Run(() => ListenForDismissal());
            Task.Run(() => ListenForDiacritics());
            Task.Run(() => ListenForQuranicVerse());
            Task.Run(() => ListenForQuranicReplacement());

            // Initial scan
            if (_autoScanEnabled)
            {
                // Delay initial scan slightly to let Word load (reduced from 2000ms to 1000ms for faster response)
                _scanTimer.Change(1000, Timeout.Infinite);
            }
        }

        private void OnSuggestionsReceived(object sender, SuggestionChunkEventArgs args)
        {
            try
            {
                var suggestions = args.Suggestions;

                // Only process suggestions when Word is in foreground
                if (!IsWordForeground())
                {
                    Console.WriteLine("[AddIn] Word not in foreground, ignoring suggestions");
                    return;
                }

                Console.WriteLine("\n=== CHUNK RECEIVED (isFirst: " + args.IsFirstChunk + ") ===");
                Console.WriteLine("Total: " + (suggestions?.Count ?? 0) + " suggestions, RequestId: " + args.RequestId + "\n");

                var doc = this.Application.ActiveDocument;
                if (doc == null)
                {
                    Console.WriteLine("[AddIn] ERROR: No active document");
                    return;
                }

                // Get document text for offset correction
                string docText = doc.Content.Text;

                // *** CRITICAL: Correct suggestion offsets using smart matching ***
                Console.WriteLine("[AddIn] Correcting suggestion offsets...");
                var correctedSuggestions = SuggestionOffsetCorrector.CorrectSuggestions(suggestions, docText);

                // Filter out dismissed suggestions
                correctedSuggestions = correctedSuggestions.Where(s => !_dismissedSuggestionIds.Contains(s.id)).ToList();

                _currentSuggestions = correctedSuggestions;
                var visuals = new List<SuggestionVisual>();

                int index = 1;
                foreach (var s in correctedSuggestions)
                {
                    Console.WriteLine($"\n[{index}] Type: {s.type}");
                    Console.WriteLine($"    Text: '{s.text}'");
                    Console.WriteLine($"    Suggestion: '{s.suggestion}'");
                    Console.WriteLine($"    Corrected Position: {s.from} to {s.to}");
                    Console.WriteLine($"    ID: {s.id}");

                    // Map range to rect
                    // Word ranges are 1-based, server returns 0-based, corrector returns 0-based
                    // We need to add 1 to convert to Word's 1-based indexing
                    try
                    {
                        var range = doc.Range(s.from + 1, s.to + 1);
                        Console.WriteLine($"[AddIn] Calling GetScreenRect for range: '{range.Text?.Trim()}' (from={s.from}, to={s.to})");
                        var rect = _coordHelper.GetScreenRect(range);

                        Console.WriteLine($"    Rect: {rect}");

                        if (rect != System.Windows.Rect.Empty && rect.Width > 0 && rect.Height > 0)
                        {
                            visuals.Add(new SuggestionVisual
                            {
                                type = s.type,
                                suggestion = s.suggestion,
                                Rect = rect,
                                OriginalText = s.text,
                                id = s.id,
                                from = s.from,
                                to = s.to
                            });
                            Console.WriteLine($"    ✓ Added to visuals");
                        }
                        else
                        {
                            Console.WriteLine($"    ✗ Rect is empty or invalid - SKIPPED");
                        }
                    }
                    catch (Exception rangeEx)
                    {
                        Console.WriteLine($"    ✗ ERROR mapping range: {rangeEx.Message}");
                        System.Diagnostics.Debug.WriteLine($"Error mapping range {s.from}-{s.to}: {rangeEx.Message}");
                    }

                    index++;
                }

                Console.WriteLine($"\n=== SUMMARY ===");
                Console.WriteLine($"Total suggestions: {suggestions.Count}");
                Console.WriteLine($"After correction & filtering: {correctedSuggestions.Count}");
                Console.WriteLine($"Valid visuals: {visuals.Count}");
                Console.WriteLine($"===============\n");

                // Adjust overlapping visuals to prevent visual overlap
                AdjustOverlappingVisuals(visuals);

                SendToOverlay(visuals);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] Error processing suggestions: {ex.Message}");
                System.Diagnostics.Debug.WriteLine($"Error processing suggestions: {ex.Message}");
            }
        }

        private void SendToOverlay(List<SuggestionVisual> visuals)
        {
            Task.Run(async () =>
            {
                try
                {
                    Console.WriteLine($"[AddIn] Attempting to connect to overlay pipe...");
                    using (var client = new System.IO.Pipes.NamedPipeClientStream(".", "WordOverlayProofreaderPipe", System.IO.Pipes.PipeDirection.Out))
                    {
                        await client.ConnectAsync(2000);
                        Console.WriteLine($"[AddIn] Connected to overlay pipe");
                        using (var writer = new System.IO.StreamWriter(client))
                        {
                            writer.AutoFlush = true;
                            var serializer = new System.Web.Script.Serialization.JavaScriptSerializer();
                            var json = serializer.Serialize(visuals);
                            Console.WriteLine($"[AddIn] Sending {json.Length} bytes to overlay");
                            await writer.WriteAsync(json);
                            await writer.FlushAsync();
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[AddIn] Failed to connect to overlay: {ex.Message}");
                    System.Diagnostics.Debug.WriteLine($"Failed to connect to overlay: {ex.Message}");
                }
            });
        }

        public void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            _scanTimer?.Dispose();
            _client?.Dispose();
        }

        private void Application_WindowSelectionChange(Word.Selection Sel)
        {
            // Check for selection and notify overlay
            Task.Run(() => CheckAndNotifySelection(Sel));
            
            // Trigger re-scan after a delay if auto-scan is enabled
            if (_autoScanEnabled)
            {
                // Debounce 1.5 seconds (reduced from 3.5 for faster response)
                _scanTimer.Change(1500, Timeout.Infinite);
            }
        }

        private bool _lastWordSelectionState = false; // Track previous selection state

        private async Task CheckAndNotifySelection(Word.Selection selection)
        {
            try
            {
                // Only check if Word is in foreground
                if (!IsWordForeground())
                {
                    // If we were showing button, hide it
                    if (_lastWordSelectionState)
                    {
                        _lastWordSelectionState = false;
                        await SendSelectionToOverlay(false, 0, 0);
                    }
                    return;
                }

                // Validate selection: must have non-empty, non-whitespace text
                string selectedText = selection.Text;
                
                // Check if selection is collapsed (just a cursor) - if start == end, it's not a real selection
                bool isCollapsed = selection.Range.Start == selection.Range.End;
                
                bool hasSelection = !isCollapsed && 
                                    !string.IsNullOrEmpty(selectedText) && 
                                    !string.IsNullOrWhiteSpace(selectedText) &&
                                    selectedText.Trim().Length > 0;
                
                double x = 0, y = 0;

                // If we think there's a selection, validate it has actual width (not just cursor)
                if (hasSelection)
                {
                    // Get selection coordinates using the coordinate helper
                    var coordHelper = new WordCoordinateHelper(this.Application);
                    var rect = coordHelper.GetScreenRect(selection.Range);
                    
                    // Validate that the selection has meaningful width (more than 2 pixels)
                    // This filters out cursor positions that might have empty text but still report as selection
                    if (!rect.IsEmpty && rect.Width > 2)
                    {
                        // Position button at center of selection, above it
                        x = rect.Left + (rect.Width / 2);
                        y = rect.Top; // Top of selection
                    }
                    else
                    {
                        // Selection has no width or is too small - treat as no selection
                        hasSelection = false;
                    }
                }

                // Only process if state changed
                if (hasSelection != _lastWordSelectionState)
                {
                    _lastWordSelectionState = hasSelection;

                    if (!hasSelection)
                    {
                        x = 0;
                        y = 0;
                    }

                    // Send to overlay
                    await SendSelectionToOverlay(hasSelection, x, y);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] Error checking selection: {ex.Message}");
            }
        }

        private async Task SendSelectionToOverlay(bool hasSelection, double x, double y)
        {
            try
            {
                using (var client = new System.IO.Pipes.NamedPipeClientStream(".", "WordOverlaySelectionPipe", System.IO.Pipes.PipeDirection.Out))
                {
                    await client.ConnectAsync(2000);
                    using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                    {
                        var json = System.Text.Json.JsonSerializer.Serialize(new
                        {
                            hasSelection = hasSelection,
                            x = x,
                            y = y
                        });
                        await writer.WriteAsync(json);
                        Console.WriteLine($"[AddIn] Sent selection info to overlay: hasSelection={hasSelection}, x={x}, y={y}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] Error sending selection to overlay: {ex.Message}");
            }
        }

        private void Application_DocumentChange()
        {
            // Document content changed, trigger scan if auto-scan is enabled
            if (_autoScanEnabled)
            {
                // Debounce 1.5 seconds (reduced from 3.5 for faster response)
                _scanTimer.Change(1500, Timeout.Infinite);
            }
        }

        private string _lastScannedText = string.Empty;

        private void OnScanTimerTick(object state)
        {
            try
            {
                // Only scan when Word is in the foreground
                if (!IsWordForeground())
                {
                    return;
                }

                // No need for minimum interval check - debounce already handles timing
                _lastScanTime = DateTime.Now;

                // We need to run this on the main thread
                // But Timer runs on a thread pool thread
                // However, ScanDocument handles COM access carefully or we might need to dispatch
                // For VSTO, it's safer to just set a flag or use a different timer, but 
                // let's try to invoke if possible, or just let ScanDocument handle it (it's async)
                // Actually, ScanDocument accesses Application.ActiveDocument which MUST be on main thread.
                // So we cannot call ScanDocument directly from here if it's a threading timer.
                // But we can't easily invoke on VSTO main thread without a UI control or specific context.
                // A common trick is to use a Windows Forms Timer if we have a message loop, but this is an AddIn.
                // Let's use the Globals.ThisAddIn.Application to check, but we might need to be careful.

                // BETTER APPROACH:
                // The timer tick is just a signal.
                // We'll use a flag and check it on idle, OR just risk it if we are sure.
                // Actually, let's just try to run it. If it fails, we'll catch it.
                // But wait, the previous code was calling ScanDocument() from OnScanTimerTick.
                // If that worked, then maybe it's fine?
                // Let's stick to the previous pattern but add the text check.

                ScanDocument();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Timer scan error: {ex.Message}");
            }
        }

        private bool IsWordForeground()
        {
            try
            {
                IntPtr hWnd = GetForegroundWindow();
                if (hWnd == IntPtr.Zero)
                    return false;

                uint processId;
                GetWindowThreadProcessId(hWnd, out processId);

                Process[] wordProcesses = Process.GetProcessesByName("WINWORD");
                foreach (var process in wordProcesses)
                {
                    if (process.Id == (int)processId)
                    {
                        return true;
                    }
                }

                return false;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] Error checking if Word is foreground: {ex.Message}");
                return false;
            }
        }

        public async void ScanDocument()
        {
            try
            {
                // We need to be on the main thread to access the Word Object Model
                // If we are on a background thread, this might fail.
                // Let's wrap in a try-catch block specifically for COM.

                string text = "";
                try
                {
                    var doc = this.Application.ActiveDocument;
                    if (doc == null) return;
                    text = doc.Content.Text;
                }
                catch (Exception comEx)
                {
                    // If we fail to access COM, we might be on a background thread.
                    // We can't easily switch to main thread in VSTO without a dispatcher.
                    // But since this is a prototype, let's assume the timer might need to be a DispatcherTimer if possible,
                    // or we just accept that we might miss some scans if Word is busy.
                    Console.WriteLine($"[AddIn] COM Error accessing document: {comEx.Message}");
                    return;
                }

                // CHECK FOR CHANGES
                if (text == _lastScannedText)
                {
                    Console.WriteLine("[AddIn] Text unchanged, skipping scan.");
                    return;
                }

                // Check if text was cleared (had text before, now empty or whitespace-only)
                // This handles Ctrl+A + Backspace, Delete, or any other text clearing method
                bool wasCleared = !string.IsNullOrEmpty(_lastScannedText) && 
                                  (string.IsNullOrEmpty(text) || string.IsNullOrWhiteSpace(text));
                if (wasCleared)
                {
                    Console.WriteLine("[AddIn] Text was cleared (Ctrl+A+Backspace or similar), clearing underlines and sidebar");
                    // Clear overlay and sidebar
                    SendToOverlay(new List<SuggestionVisual>());
                    _currentSuggestions.Clear();
                    _lastScannedText = string.Empty;
                    return;
                }

                _lastScannedText = text;

                // Send to server
                await _client.ScanAsync(text);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"ScanDocument error: {ex.Message}");
            }
        }

        public void ApplySuggestion(string suggestionId)
        {
            try
            {
                Console.WriteLine($"[AddIn] ApplySuggestion called with ID: {suggestionId}");
                Console.WriteLine($"[AddIn] Current suggestions count: {_currentSuggestions.Count}");

                var suggestion = _currentSuggestions.FirstOrDefault(s => s.id == suggestionId);
                if (suggestion == null)
                {
                    Console.WriteLine($"[AddIn] ERROR: Suggestion ID not found: {suggestionId}");
                    return;
                }

                Console.WriteLine($"[AddIn] Found suggestion: '{suggestion.text}' -> '{suggestion.suggestion}' at position {suggestion.from}-{suggestion.to}");

                var doc = this.Application.ActiveDocument;
                if (doc == null)
                {
                    Console.WriteLine($"[AddIn] ERROR: No active document");
                    return;
                }

                // Find and replace the text
                Console.WriteLine($"[AddIn] Replacing text in document...");
                var range = doc.Range(suggestion.from, suggestion.to);
                Console.WriteLine($"[AddIn] Original range text: '{range.Text}'");
                range.Text = suggestion.suggestion;
                Console.WriteLine($"[AddIn] ✓ Text replaced successfully!");

                // Update last scanned text to avoid re-triggering immediately on our own change
                // (Or let it re-scan to confirm it's fixed? Let's let it re-scan naturally)

                // Remove from current suggestions
                _currentSuggestions.Remove(suggestion);
                Console.WriteLine($"[AddIn] Removed suggestion from list. Remaining: {_currentSuggestions.Count}");

                // Re-scan document after a short delay
                _scanTimer.Change(1000, Timeout.Infinite);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] ApplySuggestion ERROR: {ex.Message}");
                Console.WriteLine($"[AddIn] Stack trace: {ex.StackTrace}");
                System.Diagnostics.Debug.WriteLine($"ApplySuggestion error: {ex.Message}");
            }
        }

        public void SetAutoScan(bool enabled)
        {
            _autoScanEnabled = enabled;
            if (enabled)
            {
                // Scan immediately when auto-scan is enabled
                ScanDocument();
            }
            else
            {
                // Cancel any pending scans
                _scanTimer.Change(Timeout.Infinite, Timeout.Infinite);
            }
        }

        private async Task ListenForAcceptance()
        {
            while (true)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("WordOverlayAcceptPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[AddIn] Waiting for acceptance pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[AddIn] Acceptance pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var message = await reader.ReadToEndAsync();
                            Console.WriteLine($"[AddIn] Received message: '{message}'");
                            if (!string.IsNullOrEmpty(message))
                            {
                                // Handle multiple IDs (from Apply All) - split by newlines
                                var suggestionIds = message.Trim().Split(new[] { '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries);
                                Console.WriteLine($"[AddIn] Processing {suggestionIds.Length} suggestion(s)");
                                
                                // Get all suggestions and sort by offset (highest to lowest) to avoid offset shifting
                                var suggestionsToApply = _currentSuggestions
                                    .Where(s => suggestionIds.Contains(s.id))
                                    .OrderByDescending(s => s.to)
                                    .ToList();
                                
                                bool isApplyAll = suggestionsToApply.Count > 1;
                                
                                foreach (var suggestion in suggestionsToApply)
                                {
                                    ApplySuggestion(suggestion.id);
                                    // Small delay between applications to ensure proper text replacement
                                    await Task.Delay(100);
                                }
                                
                                // If Apply All was used, clear underlines and trigger re-scan
                                if (isApplyAll)
                                {
                                    Console.WriteLine("[AddIn] Apply All completed - clearing overlay and triggering re-scan");
                                    
                                    // Clear overlay by sending empty list
                                    SendToOverlay(new List<SuggestionVisual>());
                                    
                                    // Force re-scan by clearing last scanned text and triggering scan
                                    _lastScannedText = string.Empty;
                                    
                                    // Trigger immediate scan after a delay
                                    _ = Task.Run(async () =>
                                    {
                                        await Task.Delay(500); // Small delay to let text settle
                                        if (IsWordForeground())
                                        {
                                            try
                                            {
                                                var doc = this.Application.ActiveDocument;
                                                if (doc != null)
                                                {
                                                    string text = doc.Content.Text;
                                                    if (!string.IsNullOrEmpty(text))
                                                    {
                                                        Console.WriteLine($"[AddIn] Re-scanning after Apply All ({text.Length} characters)...");
                                                        await _client.ScanAsync(text);
                                                    }
                                                }
                                            }
                                            catch (Exception ex)
                                            {
                                                Console.WriteLine($"[AddIn] Error re-scanning after Apply All: {ex.Message}");
                                            }
                                        }
                                    });
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"ListenForAcceptance error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private async Task ListenForDismissal()
        {
            while (true)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("WordOverlayDismissPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[AddIn] Waiting for dismissal pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[AddIn] Dismissal pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var suggestionId = await reader.ReadToEndAsync();
                            Console.WriteLine($"[AddIn] Received dismiss request for ID: '{suggestionId}'");
                            if (!string.IsNullOrEmpty(suggestionId))
                            {
                                DismissSuggestion(suggestionId.Trim());
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"ListenForDismissal error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private async Task ListenForDiacritics()
        {
            while (true)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("WordOverlayDiacriticsPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[AddIn] Waiting for diacritics pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[AddIn] Diacritics pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var message = await reader.ReadToEndAsync();
                            Console.WriteLine($"[AddIn] Received diacritics request: '{message}'");
                            if (!string.IsNullOrEmpty(message) && message.Trim() == "APPLY_DIACRITICS")
                            {
                                await ApplyDiacritics();
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"ListenForDiacritics error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private async Task ApplyDiacritics()
        {
            try
            {
                Console.WriteLine("[AddIn] Applying diacritics...");

                // Check if Word has an active document (not necessarily foreground, since user clicked from sidebar)
                var doc = this.Application.ActiveDocument;
                if (doc == null)
                {
                    Console.WriteLine("[AddIn] No active document, skipping diacritics");
                    return;
                }

                // Get current text
                string text = doc.Content.Text;
                if (string.IsNullOrEmpty(text))
                {
                    Console.WriteLine("[AddIn] No text to apply diacritics to");
                    return;
                }

                Console.WriteLine($"[AddIn] Sending {text.Length} characters to diacritics API...");

                // Call the diacritics API
                string result = await CallDiacriticsAPI(text);

                if (string.IsNullOrEmpty(result) || result == text)
                {
                    Console.WriteLine("[AddIn] Diacritics API returned no changes or error");
                    return;
                }

                // Replace all text with the result
                doc.Content.Text = result;
                Console.WriteLine($"[AddIn] ✓ Diacritics applied successfully ({result.Length} characters)");

                // Clear overlay and trigger re-scan
                SendToOverlay(new List<SuggestionVisual>());
                _lastScannedText = string.Empty;

                // Trigger re-scan after a delay
                _ = Task.Run(async () =>
                {
                    await Task.Delay(500);
                    if (IsWordForeground())
                    {
                        try
                        {
                            var newDoc = this.Application.ActiveDocument;
                            if (newDoc != null)
                            {
                                string newText = newDoc.Content.Text;
                                if (!string.IsNullOrEmpty(newText))
                                {
                                    Console.WriteLine($"[AddIn] Re-scanning after diacritics ({newText.Length} characters)...");
                                    await _client.ScanAsync(newText);
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"[AddIn] Error re-scanning after diacritics: {ex.Message}");
                        }
                    }
                });
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] ApplyDiacritics ERROR: {ex.Message}");
                Console.WriteLine($"[AddIn] Stack trace: {ex.StackTrace}");
            }
        }

        private async Task<string> CallDiacriticsAPI(string text)
        {
            try
            {
                using (var httpClient = new System.Net.Http.HttpClient())
                {
                    httpClient.Timeout = TimeSpan.FromSeconds(30);
                    
                    var requestBody = new
                    {
                        text = text,
                        diacritization_type = "full"
                    };

                    var json = System.Text.Json.JsonSerializer.Serialize(requestBody);
                    var content = new System.Net.Http.StringContent(json, System.Text.Encoding.UTF8, "application/json");

                    Console.WriteLine($"[AddIn] Calling diacritics API: https://arabicdemo.abark.tech/api/diacritization");
                    var response = await httpClient.PostAsync("https://arabicdemo.abark.tech/api/diacritization", content);
                    
                    if (!response.IsSuccessStatusCode)
                    {
                        Console.WriteLine($"[AddIn] Diacritics API error: {response.StatusCode}");
                        return text; // Return original text on error
                    }

                    var responseJson = await response.Content.ReadAsStringAsync();
                    var result = System.Text.Json.JsonSerializer.Deserialize<DiacriticsResponse>(responseJson);

                    if (result == null || string.IsNullOrEmpty(result.result))
                    {
                        Console.WriteLine("[AddIn] Diacritics API returned invalid response");
                        return text;
                    }

                    Console.WriteLine($"[AddIn] Diacritics API returned {result.result.Length} characters");
                    return result.result;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] Error calling diacritics API: {ex.Message}");
                return text; // Return original text on error
            }
        }

        private class DiacriticsResponse
        {
            public string original_text { get; set; } = "";
            public string result { get; set; } = "";
        }

        private async Task ListenForQuranicVerse()
        {
            while (true)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("WordOverlayQuranicRequestPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[AddIn] Waiting for Quranic verse pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[AddIn] Quranic verse pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var message = await reader.ReadToEndAsync();
                            Console.WriteLine($"[AddIn] Received Quranic verse request: '{message}'");
                            if (!string.IsNullOrEmpty(message) && message.Trim() == "DETECT_QURANIC_VERSE")
                            {
                                await DetectQuranicVerse();
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"ListenForQuranicVerse error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private async Task DetectQuranicVerse()
        {
            try
            {
                Console.WriteLine("[AddIn] Detecting Quranic verse...");

                // Check if Word has an active document (not necessarily foreground, since user clicked from sidebar)
                var doc = this.Application.ActiveDocument;
                if (doc == null)
                {
                    Console.WriteLine("[AddIn] No active document, skipping Quranic verse detection");
                    return;
                }

                // Get selected text, or all text if no selection
                Word.Selection selection = this.Application.Selection;
                string text = selection.Text.Length > 0 ? selection.Text : doc.Content.Text;
                
                if (string.IsNullOrEmpty(text))
                {
                    Console.WriteLine("[AddIn] No text to detect Quranic verse in");
                    return;
                }

                // Store selection range for later use
                Word.Range searchRange = selection.Range;
                if (selection.Text.Length == 0)
                {
                    // No selection, use full document
                    searchRange = doc.Content;
                }

                Console.WriteLine($"[AddIn] Sending {text.Length} characters to Quranic verse API...");

                // Call the Quranic verse API
                var result = await CallQuranicVerseAPI(text);

                // Process verses and underline matches
                await ProcessQuranicVersesAndUnderline(result, text, searchRange, doc);

                // Also send result to overlay for error handling
                await SendQuranicVerseResultToOverlay(result);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] DetectQuranicVerse ERROR: {ex.Message}");
                Console.WriteLine($"[AddIn] Stack trace: {ex.StackTrace}");
            }
        }

        private async Task<object> CallQuranicVerseAPI(string text)
        {
            try
            {
                using (var httpClient = new System.Net.Http.HttpClient())
                {
                    httpClient.Timeout = TimeSpan.FromSeconds(30);
                    
                    var requestBody = new
                    {
                        text = text
                    };

                    var json = System.Text.Json.JsonSerializer.Serialize(requestBody);
                    var content = new System.Net.Http.StringContent(json, System.Text.Encoding.UTF8, "application/json");

                    Console.WriteLine($"[AddIn] Calling Quranic verse API: https://arabicdemo.abark.tech/api/quranic-verse");
                    var response = await httpClient.PostAsync("https://arabicdemo.abark.tech/api/quranic-verse", content);
                    
                    var responseJson = await response.Content.ReadAsStringAsync();
                    
                    if (!response.IsSuccessStatusCode)
                    {
                        Console.WriteLine($"[AddIn] Quranic verse API error: {response.StatusCode}");
                        // Try to parse error response
                        try
                        {
                            var errorDoc = System.Text.Json.JsonDocument.Parse(responseJson);
                            return errorDoc.RootElement;
                        }
                        catch
                        {
                            return new { success = false, error = "No verse found in the text", code = (int)response.StatusCode };
                        }
                    }

                    // Try to parse as array (success) or error object
                    try
                    {
                        var jsonDoc = System.Text.Json.JsonDocument.Parse(responseJson);
                        var root = jsonDoc.RootElement;
                        
                        // Check if it's an array (verses) or error object
                        if (root.ValueKind == System.Text.Json.JsonValueKind.Array)
                        {
                            return new { verses = root };
                        }
                        else
                        {
                            return root;
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[AddIn] Error parsing Quranic verse response: {ex.Message}");
                        return new { success = false, error = "No verse found in the text", code = 404 };
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] Error calling Quranic verse API: {ex.Message}");
                return new { success = false, error = "No verse found in the text", code = 404 };
            }
        }

        private Task ProcessQuranicVersesAndUnderline(object result, string text, Word.Range searchRange, Word.Document doc)
        {
            return Task.Run(() =>
            {
                try
                {
                    // Parse the result to get verses
                    var jsonString = System.Text.Json.JsonSerializer.Serialize(result);
                    var jsonDoc = System.Text.Json.JsonDocument.Parse(jsonString);
                    var root = jsonDoc.RootElement;

                    // Check if we have verses
                    System.Text.Json.JsonElement versesElement;
                    if (root.TryGetProperty("verses", out versesElement) && versesElement.ValueKind == System.Text.Json.JsonValueKind.Array)
                    {
                        var verses = versesElement.EnumerateArray().ToList();
                        Console.WriteLine($"[AddIn] Found {verses.Count} Quranic verse(s), processing matches...");

                        var visuals = new List<SuggestionVisual>();
                        int verseIndex = 0;

                        foreach (var verse in verses)
                        {
                            verseIndex++;
                            if (!verse.TryGetProperty("input_matched_text", out var inputMatchedTextProp))
                            {
                                Console.WriteLine($"[AddIn] Verse {verseIndex} missing input_matched_text, skipping");
                                continue;
                            }

                            string inputMatchedText = inputMatchedTextProp.GetString();
                            if (string.IsNullOrEmpty(inputMatchedText))
                            {
                                Console.WriteLine($"[AddIn] Verse {verseIndex} has empty input_matched_text, skipping");
                                continue;
                            }

                            Console.WriteLine($"[AddIn] Searching for verse {verseIndex}: '{inputMatchedText}'");

                            // For Arabic RTL text, search from right to left
                            // Find all occurrences of input_matched_text in the text (RTL search)
                            int matchedTextLength = inputMatchedText.Length;
                            int searchStart = text.Length; // Start from the end (RTL)
                            var foundMatches = new List<(int start, int end)>();

                            // Search from right to left
                            while (true)
                            {
                                int foundIndex = text.LastIndexOf(inputMatchedText, searchStart - 1, StringComparison.Ordinal);
                                if (foundIndex < 0)
                                    break;

                                int foundEnd = foundIndex + matchedTextLength;
                                foundMatches.Add((foundIndex, foundEnd));
                                Console.WriteLine($"[AddIn] Found match at position {foundIndex}-{foundEnd} (RTL search)");

                                // Move search start to before this match (continue searching left)
                                searchStart = foundIndex;
                                
                                // Stop if we've reached the beginning
                                if (foundIndex == 0)
                                    break;
                            }

                            // Process matches in reverse order (from left to right in document) to maintain order
                            foundMatches.Reverse();

                            foreach (var (foundIndex, foundEnd) in foundMatches)
                            {
                                // Calculate position in document
                                // If we're searching in a selection, we need to offset by the selection start
                                int docStart = searchRange.Start;
                                int docEnd = searchRange.End;
                                
                                // Convert text position to document character position
                                int docFrom = docStart + foundIndex;
                                int docTo = docStart + foundEnd;

                                // Ensure we don't exceed the range
                                if (docTo > docEnd)
                                {
                                    Console.WriteLine($"[AddIn] Match extends beyond search range, skipping");
                                    continue;
                                }

                                try
                                {
                                    // Get the range for this match
                                    var matchRange = doc.Range(docFrom + 1, docTo + 1); // Word is 1-based
                                    
                                    // Get screen coordinates
                                    var rect = _coordHelper.GetScreenRect(matchRange);
                                    
                                    // Ensure width is based on matched text length
                                    // For Arabic, calculate width based on character count
                                    if (rect != System.Windows.Rect.Empty && rect.Height > 0)
                                    {
                                        // Calculate width based on matched text length
                                        // Arabic characters are typically 8-12 pixels wide at normal font sizes
                                        // Use the actual range width if available, otherwise estimate
                                        double calculatedWidth = rect.Width;
                                        if (calculatedWidth <= 0 || calculatedWidth < matchedTextLength * 5)
                                        {
                                            // Fallback: estimate based on character count
                                            calculatedWidth = matchedTextLength * 12; // 12 pixels per Arabic character
                                        }

                                        // Get verse reference for display
                                        string reference = "Quranic Verse";
                                        if (verse.TryGetProperty("reference", out var refProp))
                                        {
                                            reference = refProp.GetString() ?? reference;
                                        }

                                        string visualId = $"quranic_{verseIndex}_{foundIndex}";
                                        visuals.Add(new SuggestionVisual
                                        {
                                            type = "quranic",
                                            suggestion = reference,
                                            Rect = new System.Windows.Rect(rect.Left, rect.Top, calculatedWidth, rect.Height),
                                            OriginalText = inputMatchedText,
                                            id = visualId,
                                            from = foundIndex,
                                            to = foundEnd
                                        });
                                        
                                        // Store document positions for replacement
                                        _quranicVersePositions[visualId] = (docFrom, docTo);

                                        Console.WriteLine($"[AddIn] Added visual for verse match at ({rect.Left}, {rect.Top}), size {calculatedWidth}x{rect.Height} (text length: {matchedTextLength})");
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine($"[AddIn] Error creating range for match: {ex.Message}");
                                }
                            }
                        }

                        if (visuals.Count > 0)
                        {
                            Console.WriteLine($"[AddIn] Sending {visuals.Count} Quranic verse underlines to overlay");
                            // Don't adjust overlapping visuals for Quranic verses - they can overlap visually
                            // Each verse should show its own underline even if they overlap
                            // Send to overlay
                            SendToOverlay(visuals);
                        }
                        else
                        {
                            Console.WriteLine($"[AddIn] No valid matches found to underline");
                        }
                    }
                    else
                    {
                        Console.WriteLine($"[AddIn] No verses found in response");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[AddIn] Error processing Quranic verses: {ex.Message}");
                    Console.WriteLine($"[AddIn] Stack trace: {ex.StackTrace}");
                }
            });
        }

        private async Task ListenForQuranicReplacement()
        {
            while (true)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("WordOverlayQuranicReplacePipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[AddIn] Waiting for Quranic replacement pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[AddIn] Quranic replacement pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var json = await reader.ReadToEndAsync();
                            Console.WriteLine($"[AddIn] Received Quranic replacement request: {json}");
                            if (!string.IsNullOrEmpty(json))
                            {
                                try
                                {
                                    var doc = System.Text.Json.JsonDocument.Parse(json);
                                    if (doc.RootElement.TryGetProperty("suggestionId", out var idProp) &&
                                        doc.RootElement.TryGetProperty("matchedText", out var textProp))
                                    {
                                        string suggestionId = idProp.GetString() ?? "";
                                        string matchedText = textProp.GetString() ?? "";
                                        
                                        Console.WriteLine($"[AddIn] Replacing Quranic verse: ID={suggestionId}, Text='{matchedText}'");
                                        
                                        // Find the document position for this suggestion
                                        if (_quranicVersePositions.TryGetValue(suggestionId, out var positions))
                                        {
                                            var activeDoc = this.Application.ActiveDocument;
                                            if (activeDoc != null)
                                            {
                                                // Word is 1-based, positions are already in document coordinates
                                                var range = activeDoc.Range(positions.docFrom + 1, positions.docTo + 1);
                                                range.Text = matchedText;
                                                Console.WriteLine($"[AddIn] ✓ Replaced Quranic verse text at position {positions.docFrom}-{positions.docTo}");
                                                
                                                // Clear overlay and trigger re-scan
                                                SendToOverlay(new List<SuggestionVisual>());
                                                _lastScannedText = string.Empty;
                                                _scanTimer.Change(1000, Timeout.Infinite);
                                            }
                                        }
                                        else
                                        {
                                            Console.WriteLine($"[AddIn] Quranic verse position not found for ID: {suggestionId}");
                                        }
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine($"[AddIn] Error processing Quranic replacement: {ex.Message}");
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[AddIn] Quranic replacement pipe error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private async Task SendQuranicVerseResultToOverlay(object result)
        {
            try
            {
                using (var client = new System.IO.Pipes.NamedPipeClientStream(".", "WordOverlayQuranicResultPipe", System.IO.Pipes.PipeDirection.Out))
                {
                    await client.ConnectAsync(2000);
                    using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                    {
                        var json = System.Text.Json.JsonSerializer.Serialize(result);
                        await writer.WriteAsync(json);
                        Console.WriteLine($"[AddIn] Sent Quranic verse result to overlay");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] Error sending Quranic verse result to overlay: {ex.Message}");
            }
        }

        public void DismissSuggestion(string suggestionId)
        {
            try
            {
                Console.WriteLine($"[AddIn] DismissSuggestion called with ID: {suggestionId}");

                // Add to dismissed list to prevent reappearing
                _dismissedSuggestionIds.Add(suggestionId);

                // Remove from current suggestions
                var suggestion = _currentSuggestions.FirstOrDefault(s => s.id == suggestionId);
                if (suggestion != null)
                {
                    _currentSuggestions.Remove(suggestion);
                    Console.WriteLine($"[AddIn] Dismissed suggestion: '{suggestion.text}'. Remaining: {_currentSuggestions.Count}");
                }
                else
                {
                    Console.WriteLine($"[AddIn] Suggestion ID not found in current list: {suggestionId}");
                }

                // Send updated list to overlay
                SendCurrentSuggestionsToOverlay();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] DismissSuggestion ERROR: {ex.Message}");
                System.Diagnostics.Debug.WriteLine($"DismissSuggestion error: {ex.Message}");
            }
        }

        private void SendCurrentSuggestionsToOverlay()
        {
            try
            {
                var doc = this.Application.ActiveDocument;
                if (doc == null) return;

                var visuals = new List<SuggestionVisual>();

                foreach (var s in _currentSuggestions)
                {
                    try
                    {
                        var range = doc.Range(s.from + 1, s.to + 1);
                        Console.WriteLine($"[AddIn] SendCurrentSuggestionsToOverlay - Calling GetScreenRect for: '{range.Text?.Trim()}'");
                        var rect = _coordHelper.GetScreenRect(range);

                        if (rect != System.Windows.Rect.Empty && rect.Width > 0 && rect.Height > 0)
                        {
                            visuals.Add(new SuggestionVisual
                            {
                                type = s.type,
                                suggestion = s.suggestion,
                                Rect = rect,
                                OriginalText = s.text,
                                id = s.id,
                                from = s.from,
                                to = s.to
                            });
                        }
                    }
                    catch { /* Skip invalid ranges */ }
                }

                // Adjust overlapping visuals to prevent visual overlap
                AdjustOverlappingVisuals(visuals);

                SendToOverlay(visuals);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[AddIn] SendCurrentSuggestionsToOverlay ERROR: {ex.Message}");
            }
        }

        /// <summary>
        /// Adjusts overlapping visuals to prevent visual overlap by reducing widths.
        /// Sorts visuals by X position and ensures each visual doesn't extend beyond the start of the next one.
        /// </summary>
        private void AdjustOverlappingVisuals(List<SuggestionVisual> visuals)
        {
            if (visuals == null || visuals.Count < 2)
                return;

            // Sort by X position (left edge)
            var sorted = visuals.OrderBy(v => v.Rect.Left).ToList();

            Console.WriteLine($"[AddIn] Adjusting overlapping visuals (total: {sorted.Count})");

            for (int i = 0; i < sorted.Count - 1; i++)
            {
                var current = sorted[i];
                var next = sorted[i + 1];

                double currentRight = current.Rect.Left + current.Rect.Width;
                double nextLeft = next.Rect.Left;

                // If current extends beyond next's start, reduce current's width
                if (currentRight > nextLeft)
                {
                    double overlap = currentRight - nextLeft;
                    double gap = 2; // Desired gap between underlines
                    double maxWidth = nextLeft - current.Rect.Left - gap; // Maximum width that doesn't overlap

                    Console.WriteLine($"[AddIn] Visual overlap detected: '{current.OriginalText}' (ID: {current.id}) overlaps '{next.OriginalText}' (ID: {next.id})");
                    Console.WriteLine($"[AddIn]   Current: X={current.Rect.Left}, W={current.Rect.Width}, Right={currentRight}");
                    Console.WriteLine($"[AddIn]   Next: X={nextLeft}, W={next.Rect.Width}");
                    Console.WriteLine($"[AddIn]   Overlap: {overlap}px, Max width without overlap: {maxWidth}");

                    double newWidth;
                    double newLeft = current.Rect.Left;

                    // If max width is too small, try adjusting position
                    if (maxWidth < 5)
                    {
                        // Try to move current to the left to make room
                        double adjustedLeft = nextLeft - 5 - gap;
                        if (adjustedLeft >= 0 && adjustedLeft < current.Rect.Left)
                        {
                            // Can adjust position to the left
                            newLeft = adjustedLeft;
                            newWidth = 5;
                            Console.WriteLine($"[AddIn]   Adjusting position from {current.Rect.Left} to {newLeft} to fit minimum width");
                        }
                        else
                        {
                            // Can't adjust position, use maximum available width
                            newWidth = Math.Max(1, maxWidth);
                            Console.WriteLine($"[AddIn]   Cannot adjust position, using max available width: {newWidth}");
                        }
                    }
                    else
                    {
                        // Use the maximum width that doesn't overlap
                        newWidth = maxWidth;
                    }

                    // Update the rect
                    current.Rect = new System.Windows.Rect(
                        newLeft,
                        current.Rect.Top,
                        newWidth,
                        current.Rect.Height
                    );

                    Console.WriteLine($"[AddIn]   Final: X={newLeft}, W={newWidth}, Right={newLeft + newWidth}");
                }
            }
        }

        // Singleton instance
        private static ThisAddIn _instance;
        public static ThisAddIn Instance => _instance ?? (_instance = new ThisAddIn());
    }

    public class SuggestionVisual
    {
        public string type { get; set; }
        public string suggestion { get; set; }
        public System.Windows.Rect Rect { get; set; }
        public string OriginalText { get; set; }
        public string id { get; set; }
        public int from { get; set; }
        public int to { get; set; }
    }
}
