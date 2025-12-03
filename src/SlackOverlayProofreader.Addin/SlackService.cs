using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;

namespace SlackOverlayProofreader.Addin
{
    /// <summary>
    /// Main service for monitoring Slack desktop and providing proofreading suggestions
    /// </summary>
    public class SlackService : IDisposable
    {
        private SlackTextExtractor _textExtractor;
        private SuggestionClient _suggestionClient;
        private SlackCoordinateHelper _coordHelper;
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

        public SlackService()
        {
            _textExtractor = new SlackTextExtractor();
            _suggestionClient = new SuggestionClient();
            _suggestionClient.SuggestionsReceived += OnSuggestionsReceived;
            _coordHelper = new SlackCoordinateHelper(_textExtractor);
        }

        public async Task StartAsync()
        {
            if (_isRunning)
                return;

            Console.WriteLine("[SlackService] Starting service...");

            // Check if Slack is already running
            if (!_textExtractor.IsSlackActive())
            {
                Console.WriteLine("[SlackService] Slack not running, waiting for Slack to be opened...");
                await WaitForSlackAndStart();
                return;
            }

            Console.WriteLine("[SlackService] Slack detected, initializing service...");
            _isRunning = true;

            // Start monitoring timer (check every 2 seconds)
            _monitorTimer = new System.Threading.Timer(OnMonitorTick, null, 2000, 2000);
            
            // Start selection monitoring timer (check every 500ms for faster response)
            _selectionTimer = new System.Threading.Timer(OnSelectionTick, null, 500, 500);

            // Start listening for acceptance, dismissal, diacritics, and Quranic verse detection
            _ = Task.Run(() => ListenForAcceptance());
            _ = Task.Run(() => ListenForDismissal());
            _ = Task.Run(() => ListenForDiacritics());
            _ = Task.Run(() => ListenForQuranicVerse());
            _ = Task.Run(() => ListenForQuranicReplacement());

            Console.WriteLine("[SlackService] Service started successfully");
        }

        /// <summary>
        /// Waits for Slack to become available and then starts the service
        /// </summary>
        private async Task WaitForSlackAndStart()
        {
            const int retryIntervalMs = 2000; // Check every 2 seconds
            const int maxRetries = 300; // Wait up to 10 minutes (300 * 2 seconds)
            
            for (int retry = 0; retry < maxRetries; retry++)
            {
                await Task.Delay(retryIntervalMs);
                
                if (_textExtractor.IsSlackActive())
                {
                    Console.WriteLine($"[SlackService] Slack detected after {retry * retryIntervalMs / 1000} seconds, starting service...");
                    
                    _isRunning = true;

                    // Start monitoring timer (check every 2 seconds)
                    _monitorTimer = new System.Threading.Timer(OnMonitorTick, null, 2000, 2000);
                    
                    // Start selection monitoring timer (check every 500ms for faster response)
                    _selectionTimer = new System.Threading.Timer(OnSelectionTick, null, 500, 500);

                    // Start listening for acceptance, dismissal, diacritics, and Quranic verse detection
                    _ = Task.Run(() => ListenForAcceptance());
                    _ = Task.Run(() => ListenForDismissal());
                    _ = Task.Run(() => ListenForDiacritics());
                    _ = Task.Run(() => ListenForQuranicVerse());
                    _ = Task.Run(() => ListenForQuranicReplacement());

                    Console.WriteLine("[SlackService] Service started successfully");
                    return;
                }
                
                // Log progress every 30 seconds
                if (retry % 15 == 0)
                {
                    Console.WriteLine($"[SlackService] Waiting for Slack to open... ({retry * retryIntervalMs / 1000}s)");
                }
            }
            
            Console.WriteLine("[SlackService] Timeout waiting for Slack. Service will not start.");
        }

        public Task StopAsync()
        {
            if (!_isRunning)
                return Task.CompletedTask;

            Console.WriteLine("[SlackService] Stopping service...");
            _isRunning = false;

            _monitorTimer?.Dispose();
            _selectionTimer?.Dispose();
            _suggestionClient?.Dispose();

            Console.WriteLine("[SlackService] Service stopped");
            return Task.CompletedTask;
        }

        private void OnMonitorTick(object? state)
        {
            if (!_isRunning || !_autoScanEnabled)
                return;

            try
            {
                // Check if Slack is active and in foreground
                if (!_textExtractor.IsSlackActive())
                {
                    return;
                }

                // Only scan when Slack is in the foreground
                if (!_textExtractor.IsSlackForeground())
                {
                    return;
                }

                // Prevent too frequent scans
                if ((DateTime.Now - _lastScanTime).TotalSeconds < 3)
                    return;

                // Get text from Slack composer
                string? text = _textExtractor.GetComposerText();
                
                // Check if text was cleared (had text before, now empty or whitespace-only)
                // This handles Ctrl+A + Backspace, Delete, or any other text clearing method
                bool wasCleared = !string.IsNullOrEmpty(_lastScannedText) && 
                                  (string.IsNullOrEmpty(text) || string.IsNullOrWhiteSpace(text));
                if (wasCleared)
                {
                    Console.WriteLine("[SlackService] Text was cleared (Ctrl+A+Backspace or similar), clearing underlines and sidebar");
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

                Console.WriteLine($"[SlackService] Text changed, scanning {text.Length} characters...");
                
                // Scan asynchronously
                _ = Task.Run(async () =>
                {
                    try
                    {
                        await _suggestionClient.ScanAsync(text);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[SlackService] Error scanning: {ex.Message}");
                    }
                });
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackService] Monitor tick error: {ex.Message}");
            }
        }

        private void OnSelectionTick(object? state)
        {
            if (!_isRunning)
                return;

            try
            {
                // Check if Slack is active and in foreground
                if (!_textExtractor.IsSlackActive() || !_textExtractor.IsSlackForeground())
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
                Console.WriteLine($"[SlackService] Selection tick error: {ex.Message}");
            }
        }

        private async Task SendSelectionToOverlay(bool hasSelection, double x, double y)
        {
            try
            {
                using (var client = new System.IO.Pipes.NamedPipeClientStream(".", "SlackOverlaySelectionPipe", System.IO.Pipes.PipeDirection.Out))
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
                        Console.WriteLine($"[SlackService] Sent selection info to overlay: hasSelection={hasSelection}, x={x}, y={y}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackService] Error sending selection to overlay: {ex.Message}");
            }
        }

        private void OnSuggestionsReceived(object? sender, SuggestionChunkEventArgs args)
        {
            try
            {
                var suggestions = args.Suggestions;
                Console.WriteLine($"\n[SlackService] === CHUNK RECEIVED (isFirst: {args.IsFirstChunk}) ===");
                Console.WriteLine($"Total: {suggestions?.Count ?? 0} suggestions, RequestId: {args.RequestId}\n");

                if (!_textExtractor.IsSlackActive())
                {
                    Console.WriteLine("[SlackService] Slack not active, ignoring suggestions");
                    return;
                }

                // Only process suggestions when Slack is in foreground
                if (!_textExtractor.IsSlackForeground())
                {
                    Console.WriteLine("[SlackService] Slack not in foreground, ignoring suggestions");
                    return;
                }

                // Get current text
                string? currentText = _textExtractor.GetComposerText();
                if (string.IsNullOrEmpty(currentText))
                {
                    Console.WriteLine("[SlackService] No text available, ignoring suggestions");
                    return;
                }

                // Correct suggestion offsets
                Console.WriteLine("[SlackService] Correcting suggestion offsets...");
                var correctedSuggestions = SuggestionOffsetCorrector.CorrectSuggestions(suggestions, currentText);

                // Filter dismissed suggestions
                correctedSuggestions = correctedSuggestions.Where(s => !_dismissedSuggestionIds.Contains(s.id)).ToList();

                _currentSuggestions = correctedSuggestions;

                // Get composer coordinates
                var composerRect = _textExtractor.GetComposerRect();
                if (composerRect == null || composerRect.Value.Width == 0 || composerRect.Value.Height == 0)
                {
                    Console.WriteLine("[SlackService] Could not get composer coordinates");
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
                        composerRect!.Value,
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

                Console.WriteLine($"\n[SlackService] === SUMMARY ===");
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
                Console.WriteLine($"[SlackService] Error processing suggestions: {ex.Message}");
                Console.WriteLine($"[SlackService] Stack trace: {ex.StackTrace}");
            }
        }

        private void SendToOverlay(List<SuggestionVisual> visuals)
        {
            Task.Run(async () =>
            {
                try
                {
                    Console.WriteLine($"[SlackService] Attempting to connect to overlay pipe...");
                    using (var client = new System.IO.Pipes.NamedPipeClientStream(".", "SlackOverlayProofreaderPipe", System.IO.Pipes.PipeDirection.Out))
                    {
                        await client.ConnectAsync(2000);
                        Console.WriteLine($"[SlackService] Connected to overlay pipe");
                        using (var writer = new System.IO.StreamWriter(client))
                        {
                            writer.AutoFlush = true;
                            var json = System.Text.Json.JsonSerializer.Serialize(visuals);
                            Console.WriteLine($"[SlackService] Sending {json.Length} bytes to overlay");
                            await writer.WriteAsync(json);
                            await writer.FlushAsync();
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[SlackService] Failed to connect to overlay: {ex.Message}");
                }
            });
        }

        private void AdjustOverlappingVisuals(List<SuggestionVisual> visuals)
        {
            if (visuals == null || visuals.Count < 2)
                return;

            var sorted = visuals.OrderBy(v => v.Rect.Left).ToList();

            for (int i = 0; i < sorted.Count - 1; i++)
            {
                var current = sorted[i];
                var next = sorted[i + 1];

                double currentRight = current.Rect.Left + current.Rect.Width;
                double nextLeft = next.Rect.Left;

                if (currentRight > nextLeft)
                {
                    double gap = 2;
                    double maxWidth = nextLeft - current.Rect.Left - gap;

                    if (maxWidth >= 5)
                    {
                        current.Rect = new Rect(
                            current.Rect.Left,
                            current.Rect.Top,
                            maxWidth,
                            current.Rect.Height
                        );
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
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("SlackOverlayAcceptPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[SlackService] Waiting for acceptance pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[SlackService] Acceptance pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var message = await reader.ReadToEndAsync();
                            Console.WriteLine($"[SlackService] Received message: '{message}'");
                            if (!string.IsNullOrEmpty(message))
                            {
                                // Handle multiple IDs (from Apply All) - split by newlines
                                var suggestionIds = message.Trim().Split(new[] { '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries);
                                Console.WriteLine($"[SlackService] Processing {suggestionIds.Length} suggestion(s)");
                                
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
                                    Console.WriteLine("[SlackService] Apply All completed - clearing overlay and triggering re-scan");
                                    
                                    // Clear overlay by sending empty list
                                    SendToOverlay(new List<SuggestionVisual>());
                                    
                                    // Force re-scan by clearing last scanned text
                                    _lastScannedText = string.Empty;
                                    
                                    // Trigger immediate scan
                                    _ = Task.Run(async () =>
                                    {
                                        await Task.Delay(500); // Small delay to let text settle
                                        if (_textExtractor.IsSlackForeground())
                                        {
                                            string? text = _textExtractor.GetComposerText();
                                            if (!string.IsNullOrEmpty(text))
                                            {
                                                Console.WriteLine($"[SlackService] Re-scanning after Apply All ({text.Length} characters)...");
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
                    Console.WriteLine($"[SlackService] ListenForAcceptance error: {ex.Message}");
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
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("SlackOverlayDismissPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[SlackService] Waiting for dismissal pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[SlackService] Dismissal pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var suggestionId = await reader.ReadToEndAsync();
                            Console.WriteLine($"[SlackService] Received dismiss request for ID: '{suggestionId}'");
                            if (!string.IsNullOrEmpty(suggestionId))
                            {
                                DismissSuggestion(suggestionId.Trim());
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[SlackService] ListenForDismissal error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private void ApplySuggestion(string suggestionId)
        {
            try
            {
                Console.WriteLine($"[SlackService] ApplySuggestion called with ID: {suggestionId}");

                var suggestion = _currentSuggestions.FirstOrDefault(s => s.id == suggestionId);
                if (suggestion == null)
                {
                    Console.WriteLine($"[SlackService] ERROR: Suggestion ID not found: {suggestionId}");
                    return;
                }

                Console.WriteLine($"[SlackService] Found suggestion: '{suggestion.text}' -> '{suggestion.suggestion}'");

                // Apply suggestion to Slack composer
                _textExtractor.ReplaceTextInComposer(suggestion.from, suggestion.to, suggestion.suggestion);

                // Remove from current suggestions
                _currentSuggestions.Remove(suggestion);
                Console.WriteLine($"[SlackService] ✓ Suggestion applied successfully");

                // Trigger re-scan after a delay
                _lastScannedText = string.Empty; // Force re-scan
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackService] ApplySuggestion ERROR: {ex.Message}");
                Console.WriteLine($"[SlackService] Stack trace: {ex.StackTrace}");
            }
        }

        private async Task ListenForDiacritics()
        {
            while (_isRunning)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("SlackOverlayDiacriticsPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[SlackService] Waiting for diacritics pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[SlackService] Diacritics pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var message = await reader.ReadToEndAsync();
                            Console.WriteLine($"[SlackService] Received diacritics request: '{message}'");
                            if (!string.IsNullOrEmpty(message) && message.Trim() == "APPLY_DIACRITICS")
                            {
                                await ApplyDiacritics();
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[SlackService] ListenForDiacritics error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private async Task ApplyDiacritics()
        {
            try
            {
                Console.WriteLine("[SlackService] Applying diacritics...");

                // Check if Slack is active (not necessarily foreground, since user clicked from sidebar)
                if (!_textExtractor.IsSlackActive())
                {
                    Console.WriteLine("[SlackService] Slack not active, skipping diacritics");
                    return;
                }

                // Get current text
                string? text = _textExtractor.GetComposerText();
                if (string.IsNullOrEmpty(text))
                {
                    Console.WriteLine("[SlackService] No text to apply diacritics to");
                    return;
                }

                Console.WriteLine($"[SlackService] Sending {text.Length} characters to diacritics API...");

                // Call the diacritics API
                string result = await CallDiacriticsAPI(text);

                if (string.IsNullOrEmpty(result) || result == text)
                {
                    Console.WriteLine("[SlackService] Diacritics API returned no changes or error");
                    return;
                }

                // Replace all text with the result
                _textExtractor.ReplaceAllTextInComposer(result);
                Console.WriteLine($"[SlackService] ✓ Diacritics applied successfully ({result.Length} characters)");

                // Clear overlay and trigger re-scan
                SendToOverlay(new List<SuggestionVisual>());
                _lastScannedText = string.Empty;

                // Trigger re-scan after a delay
                _ = Task.Run(async () =>
                {
                    await Task.Delay(500);
                    if (_textExtractor.IsSlackForeground())
                    {
                        string? newText = _textExtractor.GetComposerText();
                        if (!string.IsNullOrEmpty(newText))
                        {
                            Console.WriteLine($"[SlackService] Re-scanning after diacritics ({newText.Length} characters)...");
                            await _suggestionClient.ScanAsync(newText);
                        }
                    }
                });
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackService] ApplyDiacritics ERROR: {ex.Message}");
                Console.WriteLine($"[SlackService] Stack trace: {ex.StackTrace}");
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

                    Console.WriteLine($"[SlackService] Calling diacritics API: https://arabicdemo.abark.tech/api/diacritization");
                    var response = await httpClient.PostAsync("https://arabicdemo.abark.tech/api/diacritization", content);
                    
                    if (!response.IsSuccessStatusCode)
                    {
                        Console.WriteLine($"[SlackService] Diacritics API error: {response.StatusCode}");
                        return text; // Return original text on error
                    }

                    var responseJson = await response.Content.ReadAsStringAsync();
                    var result = System.Text.Json.JsonSerializer.Deserialize<DiacriticsResponse>(responseJson);

                    if (result == null || string.IsNullOrEmpty(result.result))
                    {
                        Console.WriteLine("[SlackService] Diacritics API returned invalid response");
                        return text;
                    }

                    Console.WriteLine($"[SlackService] Diacritics API returned {result.result.Length} characters");
                    return result.result;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackService] Error calling diacritics API: {ex.Message}");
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
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("SlackOverlayQuranicRequestPipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[SlackService] Waiting for Quranic verse pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[SlackService] Quranic verse pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var message = await reader.ReadToEndAsync();
                            Console.WriteLine($"[SlackService] Received Quranic verse request: '{message}'");
                            if (!string.IsNullOrEmpty(message) && message.Trim() == "DETECT_QURANIC_VERSE")
                            {
                                await DetectQuranicVerse();
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[SlackService] ListenForQuranicVerse error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private async Task DetectQuranicVerse()
        {
            try
            {
                Console.WriteLine("[SlackService] Detecting Quranic verse...");

                // Only detect if Slack is active
                if (!_textExtractor.IsSlackActive())
                {
                    Console.WriteLine("[SlackService] Slack not active, skipping Quranic verse detection");
                    return;
                }

                // Get selected text, or all text if no selection
                var selectionInfo = _textExtractor.GetSelectionInfo();
                string? text = null;
                
                if (selectionInfo.HasValue && selectionInfo.Value.hasSelection)
                {
                    // Get selected text
                    text = _textExtractor.GetSelectedText();
                }
                
                // Fallback to all text if no selection or selected text is empty
                if (string.IsNullOrEmpty(text))
                {
                    text = _textExtractor.GetComposerText();
                }
                
                if (string.IsNullOrEmpty(text))
                {
                    Console.WriteLine("[SlackService] No text to detect Quranic verse in");
                    return;
                }

                Console.WriteLine($"[SlackService] Sending {text.Length} characters to Quranic verse API...");

                // Call the Quranic verse API
                var result = await CallQuranicVerseAPI(text);

                // Process verses and underline matches
                await ProcessQuranicVersesAndUnderline(result, text);

                // Also send result to overlay for error handling
                await SendQuranicVerseResultToOverlay(result);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackService] DetectQuranicVerse ERROR: {ex.Message}");
                Console.WriteLine($"[SlackService] Stack trace: {ex.StackTrace}");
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

                    Console.WriteLine($"[SlackService] Calling Quranic verse API: https://arabicdemo.abark.tech/api/quranic-verse");
                    var response = await httpClient.PostAsync("https://arabicdemo.abark.tech/api/quranic-verse", content);
                    
                    var responseJson = await response.Content.ReadAsStringAsync();
                    
                    if (!response.IsSuccessStatusCode)
                    {
                        Console.WriteLine($"[SlackService] Quranic verse API error: {response.StatusCode}");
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
                        Console.WriteLine($"[SlackService] Error parsing Quranic verse response: {ex.Message}");
                        return new { success = false, error = "No verse found in the text", code = 404 };
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackService] Error calling Quranic verse API: {ex.Message}");
                return new { success = false, error = "No verse found in the text", code = 404 };
            }
        }

        private Task ProcessQuranicVersesAndUnderline(object result, string text)
        {
            return Task.Run(() =>
            {
                try
                {
                    if (!_textExtractor.IsSlackActive())
                        return;

                    // Get composer coordinates
                    var composerRect = _textExtractor.GetComposerRect();
                    if (composerRect == null || composerRect.Value.Width == 0 || composerRect.Value.Height == 0)
                    {
                        Console.WriteLine("[SlackService] Could not get composer coordinates for Quranic verses");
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
                        Console.WriteLine($"[SlackService] Found {verses.Count} Quranic verse(s), processing matches...");

                        var visuals = new List<SuggestionVisual>();
                        int verseIndex = 0;

                        foreach (var verse in verses)
                        {
                            verseIndex++;
                            if (!verse.TryGetProperty("input_matched_text", out var inputMatchedTextProp))
                            {
                                Console.WriteLine($"[SlackService] Verse {verseIndex} missing input_matched_text, skipping");
                                continue;
                            }

                            string? inputMatchedText = inputMatchedTextProp.GetString();
                            if (string.IsNullOrEmpty(inputMatchedText))
                            {
                                Console.WriteLine($"[SlackService] Verse {verseIndex} has empty input_matched_text, skipping");
                                continue;
                            }

                            Console.WriteLine($"[SlackService] Searching for verse {verseIndex}: '{inputMatchedText}'");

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
                                Console.WriteLine($"[SlackService] Found match at position {foundIndex}-{foundEnd} (RTL search)");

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
                                    // Get screen coordinates for this text range
                                    var rect = _coordHelper.GetScreenRectForTextRange(
                                        composerRect.Value,
                                        text,
                                        foundIndex,
                                        foundEnd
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
                                        
                                        // Store text positions for replacement
                                        _quranicVersePositions[visualId] = (foundIndex, foundEnd);

                                        Console.WriteLine($"[SlackService] Added visual for verse match at ({rect.Left}, {rect.Top}), size {calculatedWidth}x{rect.Height} (text length: {matchedTextLength})");
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine($"[SlackService] Error creating visual for match: {ex.Message}");
                                }
                            }
                        }

                        if (visuals.Count > 0)
                        {
                            Console.WriteLine($"[SlackService] Sending {visuals.Count} Quranic verse underlines to overlay");
                            // Don't adjust overlapping visuals for Quranic verses - they can overlap visually
                            // Each verse should show its own underline even if they overlap
                            // Send to overlay
                            SendToOverlay(visuals);
                        }
                        else
                        {
                            Console.WriteLine($"[SlackService] No valid matches found to underline");
                        }
                    }
                    else
                    {
                        Console.WriteLine($"[SlackService] No verses found in response");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[SlackService] Error processing Quranic verses: {ex.Message}");
                    Console.WriteLine($"[SlackService] Stack trace: {ex.StackTrace}");
                }
            });
        }

        private async Task SendQuranicVerseResultToOverlay(object result)
        {
            try
            {
                using (var client = new System.IO.Pipes.NamedPipeClientStream(".", "SlackOverlayQuranicResultPipe", System.IO.Pipes.PipeDirection.Out))
                {
                    await client.ConnectAsync(2000);
                    using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                    {
                        var json = System.Text.Json.JsonSerializer.Serialize(result);
                        await writer.WriteAsync(json);
                        Console.WriteLine($"[SlackService] Sent Quranic verse result to overlay");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackService] Error sending Quranic verse result to overlay: {ex.Message}");
            }
        }

        private void DismissSuggestion(string suggestionId)
        {
            try
            {
                Console.WriteLine($"[SlackService] DismissSuggestion called with ID: {suggestionId}");

                _dismissedSuggestionIds.Add(suggestionId);

                var suggestion = _currentSuggestions.FirstOrDefault(s => s.id == suggestionId);
                if (suggestion != null)
                {
                    _currentSuggestions.Remove(suggestion);
                    Console.WriteLine($"[SlackService] Dismissed suggestion: '{suggestion.text}'");
                }

                // Send updated list to overlay
                SendCurrentSuggestionsToOverlay();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackService] DismissSuggestion ERROR: {ex.Message}");
            }
        }

        private void SendCurrentSuggestionsToOverlay()
        {
            try
            {
                if (!_textExtractor.IsSlackActive())
                    return;

                string? currentText = _textExtractor.GetComposerText();
                if (string.IsNullOrEmpty(currentText))
                    return;

                var composerRect = _textExtractor.GetComposerRect();
                if (composerRect == null)
                    return;

                var visuals = new List<SuggestionVisual>();

                foreach (var s in _currentSuggestions)
                {
                    var rect = _coordHelper.GetScreenRectForTextRange(
                        composerRect.Value,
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
                Console.WriteLine($"[SlackService] SendCurrentSuggestionsToOverlay ERROR: {ex.Message}");
            }
        }

        private async Task ListenForQuranicReplacement()
        {
            while (_isRunning)
            {
                try
                {
                    using (var server = new System.IO.Pipes.NamedPipeServerStream("SlackOverlayQuranicReplacePipe", System.IO.Pipes.PipeDirection.In))
                    {
                        Console.WriteLine("[SlackService] Waiting for Quranic replacement pipe connection...");
                        await server.WaitForConnectionAsync();
                        Console.WriteLine("[SlackService] Quranic replacement pipe connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var json = await reader.ReadToEndAsync();
                            Console.WriteLine($"[SlackService] Received Quranic replacement request: {json}");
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
                                        
                                        Console.WriteLine($"[SlackService] Replacing Quranic verse: ID={suggestionId}, Text='{matchedText}'");
                                        
                                        // Find the text position for this suggestion
                                        if (_quranicVersePositions.TryGetValue(suggestionId, out var positions))
                                        {
                                            // Get current text
                                            string? currentText = _textExtractor.GetComposerText();
                                            if (!string.IsNullOrEmpty(currentText) && positions.start < currentText.Length && positions.end <= currentText.Length)
                                            {
                                                // Replace the text at the specified position
                                                string newText = currentText.Substring(0, positions.start) + 
                                                               matchedText + 
                                                               currentText.Substring(positions.end);
                                                
                                                // Replace all text in composer
                                                _textExtractor.ReplaceAllTextInComposer(newText);
                                                Console.WriteLine($"[SlackService] ✓ Replaced Quranic verse text at position {positions.start}-{positions.end}");
                                                
                                                // Clear overlay and trigger re-scan
                                                SendToOverlay(new List<SuggestionVisual>());
                                                _lastScannedText = string.Empty;
                                                await Task.Delay(500);
                                                await _suggestionClient.ScanAsync(newText);
                                            }
                                        }
                                        else
                                        {
                                            Console.WriteLine($"[SlackService] Quranic verse position not found for ID: {suggestionId}");
                                        }
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine($"[SlackService] Error processing Quranic replacement: {ex.Message}");
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[SlackService] Quranic replacement pipe error: {ex.Message}");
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

