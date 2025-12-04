using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;

namespace NotepadOverlayProofreader.Addin
{
    /// <summary>
    /// Main service for monitoring Notepad and providing proofreading suggestions
    /// </summary>
    public class NotepadService : IDisposable
    {
        private NotepadTextExtractor _textExtractor;
        private SuggestionClient _suggestionClient;
        private NotepadCoordinateHelper _coordHelper;
        private System.Threading.Timer? _monitorTimer;
        private System.Threading.Timer? _selectionTimer;
        private string _lastScannedText = string.Empty;
        private DateTime _lastScanTime = DateTime.MinValue;
        private List<Suggestion> _currentSuggestions = new List<Suggestion>();
        private HashSet<string> _dismissedSuggestionIds = new HashSet<string>();
        private bool _isRunning = false;
        private Dictionary<string, (int start, int end)> _quranicVersePositions = new Dictionary<string, (int, int)>(); // Store text positions for Quranic verses
        private bool _autoScanEnabled = true;
        private bool _lastSelectionState = false; // Track previous selection state

        public NotepadService()
        {
            _textExtractor = new NotepadTextExtractor();
            _suggestionClient = new SuggestionClient();
            _suggestionClient.SuggestionsReceived += OnSuggestionsReceived;
            _coordHelper = new NotepadCoordinateHelper(_textExtractor);
        }

        public async Task StartAsync()
        {
            if (_isRunning)
                return;

            Console.WriteLine("[NotepadService] Starting service...");

            // Check if Notepad is already running
            if (!_textExtractor.IsNotepadActive())
            {
                Console.WriteLine("[NotepadService] Notepad not running, waiting for Notepad to be opened...");
                await WaitForNotepadAndStart();
                return;
            }

            Console.WriteLine("[NotepadService] Notepad detected, initializing service...");
            _isRunning = true;

            // Start monitoring timer (check every 2 seconds)
            _monitorTimer = new System.Threading.Timer(OnMonitorTick, null, 2000, 2000);

            // Start selection monitoring timer (check every 500ms for faster response)
            _selectionTimer = new System.Threading.Timer(OnSelectionTick, null, 500, 500);

            // Start listening for acceptance, dismissal, diacritics, Quranic verse detection, and replacement
            _ = Task.Run(() => ListenForAcceptance());
            _ = Task.Run(() => ListenForDismissal());
            _ = Task.Run(() => ListenForDiacritics());
            _ = Task.Run(() => ListenForQuranicVerse());
            _ = Task.Run(() => ListenForQuranicReplacement());

            Console.WriteLine("[NotepadService] Service started successfully");
        }

        /// <summary>
        /// Waits for Notepad to become available and then starts the service
        /// </summary>
        private async Task WaitForNotepadAndStart()
        {
            const int retryIntervalMs = 2000; // Check every 2 seconds
            const int maxRetries = 300; // Wait up to 10 minutes (300 * 2 seconds)
            
            for (int retry = 0; retry < maxRetries; retry++)
            {
                await Task.Delay(retryIntervalMs);
                
                if (_textExtractor.IsNotepadActive())
                {
                    Console.WriteLine($"[NotepadService] Notepad detected after {retry * retryIntervalMs / 1000} seconds, starting service...");
                    
                    _isRunning = true;

                    // Start monitoring timer (check every 2 seconds)
                    _monitorTimer = new System.Threading.Timer(OnMonitorTick, null, 2000, 2000);

                    // Start selection monitoring timer (check every 500ms for faster response)
                    _selectionTimer = new System.Threading.Timer(OnSelectionTick, null, 500, 500);

                    // Start listening for acceptance, dismissal, diacritics, Quranic verse detection, and replacement
                    _ = Task.Run(() => ListenForAcceptance());
                    _ = Task.Run(() => ListenForDismissal());
                    _ = Task.Run(() => ListenForDiacritics());
                    _ = Task.Run(() => ListenForQuranicVerse());
                    _ = Task.Run(() => ListenForQuranicReplacement());

                    Console.WriteLine("[NotepadService] Service started successfully");
                    return;
                }
                
                // Log progress every 30 seconds
                if (retry % 15 == 0)
                {
                    Console.WriteLine($"[NotepadService] Waiting for Notepad to open... ({retry * retryIntervalMs / 1000}s)");
                }
            }
            
            Console.WriteLine("[NotepadService] Timeout waiting for Notepad. Service will not start.");
        }

        public Task StopAsync()
        {
            if (!_isRunning)
                return Task.CompletedTask;

            Console.WriteLine("[NotepadService] Stopping service...");
            _isRunning = false;

            _monitorTimer?.Dispose();
            _selectionTimer?.Dispose();
            _suggestionClient?.Dispose();

            Console.WriteLine("[NotepadService] Service stopped");
            return Task.CompletedTask;
        }

        private void OnMonitorTick(object? state)
        {
            if (!_isRunning || !_autoScanEnabled)
                return;

            try
            {
                // Check if Notepad is active and in foreground
                if (!_textExtractor.IsNotepadActive())
                {
                    return;
                }

                // Only scan when Notepad is in the foreground
                if (!_textExtractor.IsNotepadForeground())
                {
                    return;
                }

                // Prevent too frequent scans
                if ((DateTime.Now - _lastScanTime).TotalSeconds < 3)
                    return;

                // Get text from Notepad
                string? text = _textExtractor.GetNotepadText();

                // Check if text was cleared (had text before, now empty or whitespace-only)
                // This handles Ctrl+A + Backspace, Delete, or any other text clearing method
                bool wasCleared = !string.IsNullOrEmpty(_lastScannedText) &&
                                  (string.IsNullOrEmpty(text) || string.IsNullOrWhiteSpace(text));
                if (wasCleared)
                {
                    Console.WriteLine("[NotepadService] Text was cleared (Ctrl+A+Backspace or similar), clearing underlines and sidebar");
                    // Clear overlay and sidebar
                    SendToOverlay(new List<SuggestionVisual>());
                    _currentSuggestions.Clear();
                    _lastScannedText = string.Empty;
                    _lastScanTime = DateTime.Now;
                    return;
                }

                if (string.IsNullOrEmpty(text))
                    return;

                // Check if text changed
                if (text == _lastScannedText)
                    return;

                _lastScannedText = text;
                _lastScanTime = DateTime.Now;

                Console.WriteLine($"[NotepadService] Text changed, scanning {text.Length} characters...");

                // Scan asynchronously
                _ = Task.Run(async () =>
                {
                    try
                    {
                        await _suggestionClient.ScanAsync(text);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[NotepadService] Error scanning: {ex.Message}");
                    }
                });
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] Monitor tick error: {ex.Message}");
            }
        }

        private void OnSelectionTick(object? state)
        {
            if (!_isRunning)
                return;

            try
            {
                // Check if Notepad is active and in foreground
                if (!_textExtractor.IsNotepadActive() || !_textExtractor.IsNotepadForeground())
                {
                    // If we were showing button, hide it
                    if (_lastSelectionState)
                    {
                        _lastSelectionState = false;
                        _ = Task.Run(async () => await SendSelectionToOverlay(false, 0, 0));
                    }
                    return;
                }

                // Check for selection
                var selectionInfo = _textExtractor.GetSelectionInfo();
                if (selectionInfo.HasValue)
                {
                    bool hasSelection = selectionInfo.Value.hasSelection;

                    // Only send if state changed or if there's a selection
                    if (hasSelection != _lastSelectionState || hasSelection)
                    {
                        _lastSelectionState = hasSelection;
                        if (hasSelection)
                        {
                            _ = Task.Run(async () => await SendSelectionToOverlay(true, selectionInfo.Value.x, selectionInfo.Value.y));
                        }
                        else
                        {
                            _ = Task.Run(async () => await SendSelectionToOverlay(false, 0, 0));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] Selection tick error: {ex.Message}");
            }
        }

        private async Task SendSelectionToOverlay(bool hasSelection, double x, double y)
        {
            try
            {
                using (var client = new System.IO.Pipes.NamedPipeClientStream(".", "NotepadOverlaySelectionPipe", System.IO.Pipes.PipeDirection.Out))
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
                        Console.WriteLine($"[NotepadService] Sent selection info to overlay: hasSelection={hasSelection}, x={x}, y={y}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] Error sending selection to overlay: {ex.Message}");
            }
        }

        private void OnSuggestionsReceived(object? sender, SuggestionChunkEventArgs args)
        {
            try
            {
                var suggestions = args.Suggestions;
                Console.WriteLine($"\n[NotepadService] === CHUNK RECEIVED (isFirst: {args.IsFirstChunk}) ===");
                Console.WriteLine($"Total: {suggestions?.Count ?? 0} suggestions, RequestId: {args.RequestId}\n");

                if (!_textExtractor.IsNotepadActive())
                {
                    Console.WriteLine("[NotepadService] Notepad not active, ignoring suggestions");
                    return;
                }

                // Only process suggestions when Notepad is in foreground
                if (!_textExtractor.IsNotepadForeground())
                {
                    Console.WriteLine("[NotepadService] Notepad not in foreground, ignoring suggestions");
                    return;
                }

                // Get current text
                string? currentText = _textExtractor.GetNotepadText();
                if (string.IsNullOrEmpty(currentText))
                {
                    Console.WriteLine("[NotepadService] No text available, ignoring suggestions");
                    return;
                }

                // Correct suggestion offsets
                Console.WriteLine("[NotepadService] Correcting suggestion offsets...");
                var correctedSuggestions = SuggestionOffsetCorrector.CorrectSuggestions(suggestions, currentText);

                // Filter dismissed suggestions
                correctedSuggestions = correctedSuggestions.Where(s => !_dismissedSuggestionIds.Contains(s.id)).ToList();

                _currentSuggestions = correctedSuggestions;

                // Get edit coordinates
                var editRect = _textExtractor.GetEditRect();
                if (editRect == null || editRect.Value.Width == 0 || editRect.Value.Height == 0)
                {
                    Console.WriteLine("[NotepadService] Could not get edit coordinates");
                    return;
                }

                var visuals = new List<SuggestionVisual>();

                int index = 1;
                foreach (var s in correctedSuggestions)
                {
                    Console.WriteLine($"\n[{index}] Type: {s.type}");
                    Console.WriteLine($"    Text: '{s.text}'");
                    Console.WriteLine($"    Suggestion: '{s.suggestion}'");
                    Console.WriteLine($"    Position: {s.from} to {s.to}");
                    Console.WriteLine($"    ID: {s.id}");

                    // Calculate screen coordinates for the text range
                    var rect = _coordHelper.GetScreenRectForTextRange(
                        editRect!.Value,
                        currentText,
                        s.from,
                        s.to
                    );

                    if (rect != Rect.Empty && rect.Width > 0 && rect.Height > 0)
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
                        Console.WriteLine($"    ✓ Added to visuals at {rect}");
                    }
                    else
                    {
                        Console.WriteLine($"    ✗ Invalid rect - SKIPPED");
                    }

                    index++;
                }

                Console.WriteLine($"\n[NotepadService] === SUMMARY ===");
                Console.WriteLine($"Total suggestions: {suggestions?.Count ?? 0}");
                Console.WriteLine($"After correction & filtering: {correctedSuggestions.Count}");
                Console.WriteLine($"Valid visuals: {visuals.Count}");
                Console.WriteLine($"==============================\n");

                // Adjust overlapping visuals
                AdjustOverlappingVisuals(visuals);

                // Send to overlay
                SendToOverlay(visuals);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] Error processing suggestions: {ex.Message}");
                Console.WriteLine($"[NotepadService] Stack trace: {ex.StackTrace}");
            }
        }

        private void SendToOverlay(List<SuggestionVisual> visuals)
        {
            Task.Run(async () =>
            {
                try
                {
                    Console.WriteLine($"[NotepadService] Attempting to connect to overlay pipe...");
                    using (var client = new System.IO.Pipes.NamedPipeClientStream(".", "NotepadOverlayProofreaderPipe", System.IO.Pipes.PipeDirection.Out))
                    {
                        await client.ConnectAsync(2000);
                        Console.WriteLine($"[NotepadService] Connected to overlay pipe");
                        using (var writer = new System.IO.StreamWriter(client))
                        {
                            writer.AutoFlush = true;
                            var json = System.Text.Json.JsonSerializer.Serialize(visuals);
                            Console.WriteLine($"[NotepadService] Sending {json.Length} bytes to overlay");
                            await writer.WriteAsync(json);
                            await writer.FlushAsync();
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[NotepadService] Failed to connect to overlay: {ex.Message}");
                }
            });
        }

        private void AdjustOverlappingVisuals(List<SuggestionVisual> visuals)
        {
            if (visuals == null || visuals.Count < 2)
                return;

            // First, sort by Y position (top to bottom), then by X position (left to right)
            // This groups underlines on the same line together
            var sorted = visuals.OrderBy(v => v.Rect.Top).ThenBy(v => v.Rect.Left).ToList();

            Console.WriteLine($"[NotepadService] Adjusting overlapping visuals (total: {sorted.Count})");

            const double minGap = 5; // Minimum gap between underlines in pixels (increased from 3)
            const double sameLineThreshold = 2.0; // If Y difference is less than 2px, consider them on the same line
            const double verticalOffset = 1.5; // Vertical offset to separate overlapping underlines on same line

            for (int i = 0; i < sorted.Count - 1; i++)
            {
                var current = sorted[i];
                var next = sorted[i + 1];

                double currentRight = current.Rect.Left + current.Rect.Width;
                double nextLeft = next.Rect.Left;
                double gap = nextLeft - currentRight;
                double yDiff = Math.Abs(next.Rect.Top - current.Rect.Top);
                bool sameLine = yDiff < sameLineThreshold;

                // If overlapping, touching, or gap is too small, adjust
                // Check both overlap (gap < 0) and touching/small gap (gap < minGap)
                if (currentRight >= nextLeft || gap < minGap)
                {
                    double overlap = currentRight - nextLeft;
                    double desiredGap = minGap;
                    double maxWidth = nextLeft - current.Rect.Left - desiredGap;

                    Console.WriteLine($"[NotepadService] Visual overlap/touching detected:");
                    Console.WriteLine($"[NotepadService]   Current: '{current.OriginalText}' X={current.Rect.Left:F1}, Y={current.Rect.Top:F1}, W={current.Rect.Width:F1}, Right={currentRight:F1}");
                    Console.WriteLine($"[NotepadService]   Next: '{next.OriginalText}' X={nextLeft:F1}, Y={next.Rect.Top:F1}, W={next.Rect.Width:F1}");
                    Console.WriteLine($"[NotepadService]   Gap: {gap:F1}px, Overlap: {overlap:F1}px, Y diff: {yDiff:F1}px, Same line: {sameLine}");
                    Console.WriteLine($"[NotepadService]   Max width: {maxWidth:F1}px");

                    // Adjust width to prevent horizontal overlap (do this first)
                    if (maxWidth >= 5)
                    {
                        double oldWidth = current.Rect.Width;
                        current.Rect = new Rect(
                            current.Rect.Left,
                            current.Rect.Top,
                            maxWidth,
                            current.Rect.Height
                        );
                        Console.WriteLine($"[NotepadService]   ✓ Adjusted '{current.OriginalText}' width from {oldWidth:F1} to {maxWidth:F1}");
                    }
                    else
                    {
                        Console.WriteLine($"[NotepadService]   ✗ Cannot adjust width (maxWidth {maxWidth:F1} < 5)");
                    }

                    // If still overlapping on the same line after width adjustment, add vertical offset
                    // This prevents visual merging when underlines are very close
                    double newCurrentRight = current.Rect.Left + current.Rect.Width;
                    if (sameLine && newCurrentRight > nextLeft)
                    {
                        // Alternate offset direction to create visual separation
                        if (i % 2 == 0)
                        {
                            // Move current down slightly
                            current.Rect = new Rect(
                                current.Rect.Left,
                                current.Rect.Top + verticalOffset,
                                current.Rect.Width,
                                current.Rect.Height
                            );
                            Console.WriteLine($"[NotepadService]   ✓ Moved '{current.OriginalText}' down by {verticalOffset}px to prevent visual merging");
                        }
                        else
                        {
                            // Move next up slightly
                            next.Rect = new Rect(
                                next.Rect.Left,
                                next.Rect.Top - verticalOffset,
                                next.Rect.Width,
                                next.Rect.Height
                            );
                            Console.WriteLine($"[NotepadService]   ✓ Moved '{next.OriginalText}' up by {verticalOffset}px to prevent visual merging");
                        }
                    }
                }
            }
        }

        private async Task ListenForAcceptance()
        {
            while (_isRunning)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("NotepadOverlayAcceptPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[NotepadService] Waiting for acceptance pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[NotepadService] Acceptance pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var message = await reader.ReadToEndAsync();
                            Console.WriteLine($"[NotepadService] Received message: '{message}'");
                            if (!string.IsNullOrEmpty(message))
                            {
                                // Handle multiple IDs (from Apply All) - split by newlines
                                var suggestionIds = message.Trim().Split(new[] { '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries);
                                Console.WriteLine($"[NotepadService] Processing {suggestionIds.Length} suggestion(s)");

                                // Get all suggestions and sort by offset (highest to lowest) to avoid offset shifting
                                var suggestionsToApply = _currentSuggestions
                                    .Where(s => suggestionIds.Contains(s.id))
                                    .OrderByDescending(s => s.to)
                                    .ToList();

                                bool isApplyAll = suggestionsToApply.Count > 1;

                                // For Windows 10, apply all corrections at once (one blink)
                                // For Windows 11, apply one by one (works fine)
                                bool isWindows11 = Environment.OSVersion.Version.Build >= 22000;
                                
                                if (isApplyAll && !isWindows11)
                                {
                                    // Windows 10: Apply all corrections in one shot
                                    Console.WriteLine($"[NotepadService] Windows 10: Applying all {suggestionsToApply.Count} corrections at once (one blink)");
                                    
                                    // Get current text
                                    string? currentText = _textExtractor.GetNotepadText();
                                    if (string.IsNullOrEmpty(currentText))
                                    {
                                        Console.WriteLine($"[NotepadService] Could not get current text for Apply All");
                                        return;
                                    }
                                    
                                    // Build new text with all corrections applied
                                    // Sort by position (highest to lowest) to avoid offset shifting
                                    var sortedSuggestions = suggestionsToApply.OrderByDescending(s => s.to).ToList();
                                    string newText = currentText;
                                    
                                    foreach (var suggestion in sortedSuggestions)
                                    {
                                        // Verify position is still valid
                                        if (suggestion.from >= 0 && suggestion.to <= newText.Length && suggestion.from < suggestion.to)
                                        {
                                            string textAtPosition = newText.Substring(suggestion.from, suggestion.to - suggestion.from);
                                            
                                            // If text matches, apply replacement
                                            if (textAtPosition == suggestion.text)
                                            {
                                                newText = newText.Substring(0, suggestion.from) + suggestion.suggestion + newText.Substring(suggestion.to);
                                                Console.WriteLine($"[NotepadService] Applied correction: '{suggestion.text}' -> '{suggestion.suggestion}' at {suggestion.from}-{suggestion.to}");
                                            }
                                            else
                                            {
                                                Console.WriteLine($"[NotepadService] WARNING: Text mismatch for '{suggestion.text}' at {suggestion.from}-{suggestion.to}, skipping");
                                            }
                                        }
                                    }
                                    
                                    // Replace entire text in one shot (instant paste)
                                    _textExtractor.ReplaceAllTextInNotepad(newText);
                                    
                                    // Remove all applied suggestions
                                    foreach (var suggestion in suggestionsToApply)
                                    {
                                        _currentSuggestions.Remove(suggestion);
                                    }
                                    
                                    Console.WriteLine($"[NotepadService] ✓✓ Applied all {suggestionsToApply.Count} corrections in one shot (Windows 10)");
                                }
                                else
                                {
                                    // Windows 11 or single suggestion: Apply one by one
                                    foreach (var suggestion in suggestionsToApply)
                                    {
                                        ApplySuggestion(suggestion.id);
                                        // Small delay between applications to ensure proper text replacement
                                        await Task.Delay(100);
                                    }
                                }

                                // If Apply All was used, clear underlines and trigger re-scan
                                if (isApplyAll)
                                {
                                    Console.WriteLine("[NotepadService] Apply All completed - clearing overlay and triggering re-scan");

                                    // Clear overlay by sending empty list
                                    SendToOverlay(new List<SuggestionVisual>());

                                    // Force re-scan by clearing last scanned text
                                    _lastScannedText = string.Empty;

                                    // Trigger immediate scan
                                    _ = Task.Run(async () =>
                                    {
                                        await Task.Delay(500); // Small delay to let text settle
                                        if (_textExtractor.IsNotepadForeground())
                                        {
                                            string? text = _textExtractor.GetNotepadText();
                                            if (!string.IsNullOrEmpty(text))
                                            {
                                                Console.WriteLine($"[NotepadService] Re-scanning after Apply All ({text.Length} characters)...");
                                                await _suggestionClient.ScanAsync(text);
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
                    Console.WriteLine($"[NotepadService] ListenForAcceptance error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private async Task ListenForDismissal()
        {
            while (_isRunning)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("NotepadOverlayDismissPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[NotepadService] Waiting for dismissal pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[NotepadService] Dismissal pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var suggestionId = await reader.ReadToEndAsync();
                            Console.WriteLine($"[NotepadService] Received dismiss request for ID: '{suggestionId}'");
                            if (!string.IsNullOrEmpty(suggestionId))
                            {
                                DismissSuggestion(suggestionId.Trim());
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[NotepadService] ListenForDismissal error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private void ApplySuggestion(string suggestionId)
        {
            try
            {
                Console.WriteLine($"[NotepadService] ApplySuggestion called with ID: {suggestionId}");

                var suggestion = _currentSuggestions.FirstOrDefault(s => s.id == suggestionId);
                if (suggestion == null)
                {
                    Console.WriteLine($"[NotepadService] ERROR: Suggestion ID not found: {suggestionId}");
                    return;
                }

                Console.WriteLine($"[NotepadService] Found suggestion: '{suggestion.text}' -> '{suggestion.suggestion}'");
                Console.WriteLine($"[NotepadService] Suggestion positions: from={suggestion.from}, to={suggestion.to}");

                // Get current text to verify positions are still valid
                string? currentText = _textExtractor.GetNotepadText();
                if (!string.IsNullOrEmpty(currentText))
                {
                    Console.WriteLine($"[NotepadService] Current text length: {currentText.Length}");
                    Console.WriteLine($"[NotepadService] Current text: '{currentText}'");
                    
                    // Verify the text at the given position matches what we expect to replace
                    if (suggestion.from >= 0 && suggestion.to <= currentText.Length && suggestion.from < suggestion.to)
                    {
                        string textAtPosition = currentText.Substring(suggestion.from, suggestion.to - suggestion.from);
                        Console.WriteLine($"[NotepadService] Text at position {suggestion.from}-{suggestion.to}: '{textAtPosition}'");
                        Console.WriteLine($"[NotepadService] Expected text to replace: '{suggestion.text}'");
                        
                        if (textAtPosition != suggestion.text)
                        {
                            Console.WriteLine($"[NotepadService] WARNING: Text at position doesn't match! Searching for correct position...");
                            
                            // Search near the original position first (within 50 characters)
                            int searchStart = Math.Max(0, suggestion.from - 50);
                            int searchEnd = Math.Min(currentText.Length, suggestion.to + 50);
                            string searchArea = currentText.Substring(searchStart, searchEnd - searchStart);
                            
                            int foundIndex = searchArea.IndexOf(suggestion.text, StringComparison.Ordinal);
                            if (foundIndex >= 0)
                            {
                                int newFrom = searchStart + foundIndex;
                                int newTo = newFrom + suggestion.text.Length;
                                Console.WriteLine($"[NotepadService] Found text near original position: {newFrom}-{newTo}");
                                
                                // Apply suggestion to Notepad with corrected positions
                                _textExtractor.ReplaceTextInNotepad(newFrom, newTo, suggestion.suggestion);
                            }
                            else
                            {
                                // If not found nearby, search the entire document
                                foundIndex = currentText.IndexOf(suggestion.text, StringComparison.Ordinal);
                                if (foundIndex >= 0)
                                {
                                    int newFrom = foundIndex;
                                    int newTo = foundIndex + suggestion.text.Length;
                                    Console.WriteLine($"[NotepadService] Found text at new position (full search): {newFrom}-{newTo}");
                                    
                                    // Apply suggestion to Notepad with corrected positions
                                    _textExtractor.ReplaceTextInNotepad(newFrom, newTo, suggestion.suggestion);
                                }
                                else
                                {
                                    Console.WriteLine($"[NotepadService] ERROR: Could not find text '{suggestion.text}' in current document!");
                                    return;
                                }
                            }
                        }
                        else
                        {
                            // Text matches, use original positions
                            _textExtractor.ReplaceTextInNotepad(suggestion.from, suggestion.to, suggestion.suggestion);
                        }
                    }
                    else
                    {
                        Console.WriteLine($"[NotepadService] ERROR: Invalid positions! from={suggestion.from}, to={suggestion.to}, textLength={currentText.Length}");
                        return;
                    }
                }
                else
                {
                    // Fallback to original method if we can't get current text
                    _textExtractor.ReplaceTextInNotepad(suggestion.from, suggestion.to, suggestion.suggestion);
                }

                // Remove from current suggestions
                _currentSuggestions.Remove(suggestion);
                Console.WriteLine($"[NotepadService] ✓ Suggestion applied successfully");

                // Trigger re-scan after a delay
                _lastScannedText = string.Empty; // Force re-scan
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] ApplySuggestion ERROR: {ex.Message}");
                Console.WriteLine($"[NotepadService] Stack trace: {ex.StackTrace}");
            }
        }

        private async Task ListenForDiacritics()
        {
            while (_isRunning)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("NotepadOverlayDiacriticsPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[NotepadService] Waiting for diacritics pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[NotepadService] Diacritics pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var message = await reader.ReadToEndAsync();
                            Console.WriteLine($"[NotepadService] Received diacritics request: '{message}'");
                            if (!string.IsNullOrEmpty(message) && message.Trim() == "APPLY_DIACRITICS")
                            {
                                await ApplyDiacritics();
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[NotepadService] ListenForDiacritics error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private async Task ApplyDiacritics()
        {
            try
            {
                Console.WriteLine("[NotepadService] Applying diacritics...");

                // Check if Notepad is active (not necessarily foreground, since user clicked from sidebar)
                if (!_textExtractor.IsNotepadActive())
                {
                    Console.WriteLine("[NotepadService] Notepad not active, skipping diacritics");
                    return;
                }

                // Get current text
                string? text = _textExtractor.GetNotepadText();
                if (string.IsNullOrEmpty(text))
                {
                    Console.WriteLine("[NotepadService] No text to apply diacritics to");
                    return;
                }

                Console.WriteLine($"[NotepadService] Sending {text.Length} characters to diacritics API...");

                // Call the diacritics API
                string result = await CallDiacriticsAPI(text);

                if (string.IsNullOrEmpty(result) || result == text)
                {
                    Console.WriteLine("[NotepadService] Diacritics API returned no changes or error");
                    return;
                }

                // Replace all text with the result
                _textExtractor.ReplaceAllTextInNotepad(result);
                Console.WriteLine($"[NotepadService] ✓ Diacritics applied successfully ({result.Length} characters)");

                // Clear overlay and trigger re-scan
                SendToOverlay(new List<SuggestionVisual>());
                _lastScannedText = string.Empty;

                // Trigger re-scan after a delay
                _ = Task.Run(async () =>
                {
                    await Task.Delay(500);
                    if (_textExtractor.IsNotepadForeground())
                    {
                        string? newText = _textExtractor.GetNotepadText();
                        if (!string.IsNullOrEmpty(newText))
                        {
                            Console.WriteLine($"[NotepadService] Re-scanning after diacritics ({newText.Length} characters)...");
                            await _suggestionClient.ScanAsync(newText);
                        }
                    }
                });
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] ApplyDiacritics ERROR: {ex.Message}");
                Console.WriteLine($"[NotepadService] Stack trace: {ex.StackTrace}");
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

                    Console.WriteLine($"[NotepadService] Calling diacritics API: https://arabicdemo.abark.tech/api/diacritization");
                    var response = await httpClient.PostAsync("https://arabicdemo.abark.tech/api/diacritization", content);

                    if (!response.IsSuccessStatusCode)
                    {
                        Console.WriteLine($"[NotepadService] Diacritics API error: {response.StatusCode}");
                        return text; // Return original text on error
                    }

                    var responseJson = await response.Content.ReadAsStringAsync();
                    var result = System.Text.Json.JsonSerializer.Deserialize<DiacriticsResponse>(responseJson);

                    if (result == null || string.IsNullOrEmpty(result.result))
                    {
                        Console.WriteLine("[NotepadService] Diacritics API returned invalid response");
                        return text;
                    }

                    Console.WriteLine($"[NotepadService] Diacritics API returned {result.result.Length} characters");
                    return result.result;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] Error calling diacritics API: {ex.Message}");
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
            while (_isRunning)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("NotepadOverlayQuranicRequestPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[NotepadService] Waiting for Quranic verse pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[NotepadService] Quranic verse pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var message = await reader.ReadToEndAsync();
                            Console.WriteLine($"[NotepadService] Received Quranic verse request: '{message}'");
                            if (!string.IsNullOrEmpty(message) && message.Trim() == "DETECT_QURANIC_VERSE")
                            {
                                await DetectQuranicVerse();
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[NotepadService] ListenForQuranicVerse error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private async Task DetectQuranicVerse()
        {
            try
            {
                Console.WriteLine("[NotepadService] Detecting Quranic verse...");

                // Only detect if Notepad is active
                if (!_textExtractor.IsNotepadActive())
                {
                    Console.WriteLine("[NotepadService] Notepad not active, skipping Quranic verse detection");
                    return;
                }

                // Get selected text, or all text if no selection
                var selectionInfo = _textExtractor.GetSelectionInfo();
                string? text = null;
                int selectionStart = 0; // Offset for selected text in document

                if (selectionInfo.HasValue && selectionInfo.Value.hasSelection)
                {
                    // Get selected text
                    text = _textExtractor.GetSelectedText();

                    // Get selection start position in document
                    selectionStart = _textExtractor.GetSelectionStart();
                    Console.WriteLine($"[NotepadService] Selection detected: start={selectionStart}, length={text?.Length ?? 0}");
                }

                // Fallback to all text if no selection or selected text is empty
                if (string.IsNullOrEmpty(text))
                {
                    text = _textExtractor.GetNotepadText();
                    selectionStart = 0; // No offset for full document
                }

                if (string.IsNullOrEmpty(text))
                {
                    Console.WriteLine("[NotepadService] No text to detect Quranic verse in");
                    return;
                }

                Console.WriteLine($"[NotepadService] Sending {text.Length} characters to Quranic verse API...");

                // Call the Quranic verse API
                var result = await CallQuranicVerseAPI(text);

                // Process verses and underline matches (pass selection offset)
                await ProcessQuranicVersesAndUnderline(result, text, selectionStart);

                // Also send result to overlay for error handling
                await SendQuranicVerseResultToOverlay(result);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] DetectQuranicVerse ERROR: {ex.Message}");
                Console.WriteLine($"[NotepadService] Stack trace: {ex.StackTrace}");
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

                    Console.WriteLine($"[NotepadService] Calling Quranic verse API: https://arabicdemo.abark.tech/api/quranic-verse");
                    var response = await httpClient.PostAsync("https://arabicdemo.abark.tech/api/quranic-verse", content);

                    var responseJson = await response.Content.ReadAsStringAsync();

                    if (!response.IsSuccessStatusCode)
                    {
                        Console.WriteLine($"[NotepadService] Quranic verse API error: {response.StatusCode}");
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
                        Console.WriteLine($"[NotepadService] Error parsing Quranic verse response: {ex.Message}");
                        return new { success = false, error = "No verse found in the text", code = 404 };
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] Error calling Quranic verse API: {ex.Message}");
                return new { success = false, error = "No verse found in the text", code = 404 };
            }
        }

        private Task ProcessQuranicVersesAndUnderline(object result, string text, int selectionOffset = 0)
        {
            return Task.Run(() =>
            {
                try
                {
                    if (!_textExtractor.IsNotepadActive())
                        return;

                    // Get edit coordinates
                    var editRect = _textExtractor.GetEditRect();
                    if (editRect == null || editRect.Value.Width == 0 || editRect.Value.Height == 0)
                    {
                        Console.WriteLine("[NotepadService] Could not get edit coordinates for Quranic verses");
                        return;
                    }

                    // Parse the result to get verses
                    var jsonString = System.Text.Json.JsonSerializer.Serialize(result);
                    var jsonDoc = System.Text.Json.JsonDocument.Parse(jsonString);
                    var root = jsonDoc.RootElement;

                    // Check if we have verses
                    System.Text.Json.JsonElement versesElement;
                    if (root.TryGetProperty("verses", out versesElement) && versesElement.ValueKind == System.Text.Json.JsonValueKind.Array)
                    {
                        var verses = versesElement.EnumerateArray().ToList();
                        Console.WriteLine($"[NotepadService] Found {verses.Count} Quranic verse(s), processing matches...");

                        var visuals = new List<SuggestionVisual>();
                        int verseIndex = 0;

                        foreach (var verse in verses)
                        {
                            verseIndex++;
                            if (!verse.TryGetProperty("input_matched_text", out var inputMatchedTextProp))
                            {
                                Console.WriteLine($"[NotepadService] Verse {verseIndex} missing input_matched_text, skipping");
                                continue;
                            }

                            string inputMatchedText = inputMatchedTextProp.GetString();
                            if (string.IsNullOrEmpty(inputMatchedText))
                            {
                                Console.WriteLine($"[NotepadService] Verse {verseIndex} has empty input_matched_text, skipping");
                                continue;
                            }

                            Console.WriteLine($"[NotepadService] Searching for verse {verseIndex}: '{inputMatchedText}'");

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
                                Console.WriteLine($"[NotepadService] Found match at position {foundIndex}-{foundEnd} (RTL search)");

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
                                try
                                {
                                    // Calculate absolute document positions (add selection offset)
                                    int docFrom = selectionOffset + foundIndex;
                                    int docTo = selectionOffset + foundEnd;

                                    // Get full document text for coordinate calculation
                                    string? fullText = _textExtractor.GetNotepadText();
                                    if (string.IsNullOrEmpty(fullText))
                                    {
                                        Console.WriteLine("[NotepadService] Could not get full text for coordinate calculation");
                                        continue;
                                    }

                                    // Get screen coordinates for this text range (using absolute positions)
                                    var rect = _coordHelper.GetScreenRectForTextRange(
                                        editRect.Value,
                                        fullText,
                                        docFrom,
                                        docTo
                                    );

                                    // Ensure width is based on matched text length
                                    if (rect != Rect.Empty && rect.Height > 0)
                                    {
                                        // Calculate width based on matched text length
                                        // Arabic characters are typically 8-12 pixels wide at normal font sizes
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
                                            Rect = new Rect(rect.Left, rect.Top, calculatedWidth, rect.Height),
                                            OriginalText = inputMatchedText,
                                            id = visualId,
                                            from = foundIndex,
                                            to = foundEnd
                                        });

                                        // Store absolute document positions for replacement
                                        _quranicVersePositions[visualId] = (docFrom, docTo);
                                        Console.WriteLine($"[NotepadService] Stored positions for {visualId}: docFrom={docFrom}, docTo={docTo}, foundIndex={foundIndex}, foundEnd={foundEnd}, selectionOffset={selectionOffset}");

                                        Console.WriteLine($"[NotepadService] Added visual for verse match at ({rect.Left}, {rect.Top}), size {calculatedWidth}x{rect.Height} (text length: {matchedTextLength})");
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine($"[NotepadService] Error creating visual for match: {ex.Message}");
                                }
                            }
                        }

                        if (visuals.Count > 0)
                        {
                            Console.WriteLine($"[NotepadService] Sending {visuals.Count} Quranic verse underlines to overlay");
                            // Don't adjust overlapping visuals for Quranic verses - they can overlap visually
                            // Each verse should show its own underline even if they overlap
                            // Send to overlay
                            SendToOverlay(visuals);
                        }
                        else
                        {
                            Console.WriteLine($"[NotepadService] No valid matches found to underline");
                        }
                    }
                    else
                    {
                        Console.WriteLine($"[NotepadService] No verses found in response");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[NotepadService] Error processing Quranic verses: {ex.Message}");
                    Console.WriteLine($"[NotepadService] Stack trace: {ex.StackTrace}");
                }
            });
        }

        private async Task SendQuranicVerseResultToOverlay(object result)
        {
            try
            {
                using (var client = new System.IO.Pipes.NamedPipeClientStream(".", "NotepadOverlayQuranicResultPipe", System.IO.Pipes.PipeDirection.Out))
                {
                    await client.ConnectAsync(2000);
                    using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                    {
                        var json = System.Text.Json.JsonSerializer.Serialize(result);
                        await writer.WriteAsync(json);
                        Console.WriteLine($"[NotepadService] Sent Quranic verse result to overlay");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] Error sending Quranic verse result to overlay: {ex.Message}");
            }
        }

        private void DismissSuggestion(string suggestionId)
        {
            try
            {
                Console.WriteLine($"[NotepadService] DismissSuggestion called with ID: {suggestionId}");

                _dismissedSuggestionIds.Add(suggestionId);

                var suggestion = _currentSuggestions.FirstOrDefault(s => s.id == suggestionId);
                if (suggestion != null)
                {
                    _currentSuggestions.Remove(suggestion);
                    Console.WriteLine($"[NotepadService] Dismissed suggestion: '{suggestion.text}'");
                }

                // Send updated list to overlay
                SendCurrentSuggestionsToOverlay();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] DismissSuggestion ERROR: {ex.Message}");
            }
        }

        private void SendCurrentSuggestionsToOverlay()
        {
            try
            {
                if (!_textExtractor.IsNotepadActive())
                    return;

                string? currentText = _textExtractor.GetNotepadText();
                if (string.IsNullOrEmpty(currentText))
                    return;

                var editRect = _textExtractor.GetEditRect();
                if (editRect == null)
                    return;

                var visuals = new List<SuggestionVisual>();

                foreach (var s in _currentSuggestions)
                {
                    var rect = _coordHelper.GetScreenRectForTextRange(
                        editRect.Value,
                        currentText,
                        s.from,
                        s.to
                    );

                    if (rect != Rect.Empty && rect.Width > 0 && rect.Height > 0)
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

                AdjustOverlappingVisuals(visuals);
                SendToOverlay(visuals);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadService] SendCurrentSuggestionsToOverlay ERROR: {ex.Message}");
            }
        }

        private async Task ListenForQuranicReplacement()
        {
            while (_isRunning)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("NotepadOverlayQuranicReplacePipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[NotepadService] Waiting for Quranic replacement pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[NotepadService] Quranic replacement pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var json = await reader.ReadToEndAsync();
                            Console.WriteLine($"[NotepadService] Received Quranic replacement request: {json}");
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

                                        Console.WriteLine($"[NotepadService] Replacing Quranic verse: ID={suggestionId}, Text='{matchedText}'");
                                        Console.WriteLine($"[NotepadService] Total stored positions: {_quranicVersePositions.Count}");
                                        foreach (var kvp in _quranicVersePositions)
                                        {
                                            Console.WriteLine($"[NotepadService]   Stored: {kvp.Key} -> ({kvp.Value.start}, {kvp.Value.end})");
                                        }

                                        // Find the text position for this suggestion
                                        if (_quranicVersePositions.TryGetValue(suggestionId, out var positions))
                                        {
                                            Console.WriteLine($"[NotepadService] Found positions for {suggestionId}: start={positions.start}, end={positions.end}");

                                            // Get current text
                                            string? currentText = _textExtractor.GetNotepadText();
                                            Console.WriteLine($"[NotepadService] Current text length: {currentText?.Length ?? 0}");

                                            if (!string.IsNullOrEmpty(currentText) && positions.start >= 0 && positions.end <= currentText.Length && positions.start < positions.end)
                                            {
                                                // Get the original text that will be replaced
                                                string originalText = currentText.Substring(positions.start, positions.end - positions.start);
                                                Console.WriteLine($"[NotepadService] Original text to replace: '{originalText}' (length={originalText.Length})");

                                                // Replace the text at the specified position (positions are already absolute document positions)
                                                string newText = currentText.Substring(0, positions.start) +
                                                               matchedText +
                                                               currentText.Substring(positions.end);

                                                Console.WriteLine($"[NotepadService] New text length: {newText.Length} (was {currentText.Length})");

                                                // Replace all text in Notepad
                                                _textExtractor.ReplaceAllTextInNotepad(newText);
                                                Console.WriteLine($"[NotepadService] ✓ Replaced Quranic verse text at position {positions.start}-{positions.end}");
                                                Console.WriteLine($"[NotepadService] Original: '{originalText}'");
                                                Console.WriteLine($"[NotepadService] Replacement: '{matchedText}'");

                                                // Clear overlay and trigger re-scan
                                                SendToOverlay(new List<SuggestionVisual>());
                                                _lastScannedText = string.Empty;
                                                await Task.Delay(500);
                                                await _suggestionClient.ScanAsync(newText);
                                            }
                                            else
                                            {
                                                Console.WriteLine($"[NotepadService] Invalid positions for replacement: start={positions.start}, end={positions.end}, textLength={currentText?.Length ?? 0}");
                                                Console.WriteLine($"[NotepadService] Validation: start>=0={positions.start >= 0}, end<=length={positions.end <= (currentText?.Length ?? 0)}, start<end={positions.start < positions.end}");
                                            }
                                        }
                                        else
                                        {
                                            Console.WriteLine($"[NotepadService] Quranic verse position not found for ID: {suggestionId}");
                                            Console.WriteLine($"[NotepadService] Available keys: {string.Join(", ", _quranicVersePositions.Keys)}");
                                        }
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine($"[NotepadService] Error processing Quranic replacement: {ex.Message}");
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[NotepadService] Quranic replacement pipe error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        public void SetAutoScan(bool enabled)
        {
            _autoScanEnabled = enabled;
            if (enabled)
            {
                _lastScannedText = string.Empty; // Force scan
            }
        }

        public void Dispose()
        {
            StopAsync().Wait(5000);
            _suggestionClient?.Dispose();
        }
    }

    public class SuggestionVisual
    {
        public string type { get; set; } = "";
        public string suggestion { get; set; } = "";
        public Rect Rect { get; set; }
        public string OriginalText { get; set; } = "";
        public string id { get; set; } = "";
        public int from { get; set; }
        public int to { get; set; }
    }
}

