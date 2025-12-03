using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using System.Runtime.InteropServices;
using System.Windows.Interop;

namespace WordOverlayProofreader.Overlay
{
    public partial class OverlayWindow : Window
    {
        private const string WordPipeName = "WordOverlayProofreaderPipe";
        private const string SlackPipeName = "SlackOverlayProofreaderPipe";
        private const string NotepadPipeName = "NotepadOverlayProofreaderPipe";
        private const string WordAcceptPipeName = "WordOverlayAcceptPipe";
        private const string SlackAcceptPipeName = "SlackOverlayAcceptPipe";
        private const string NotepadAcceptPipeName = "NotepadOverlayAcceptPipe";
        private const string WordDismissPipeName = "WordOverlayDismissPipe";
        private const string SlackDismissPipeName = "SlackOverlayDismissPipe";
        private const string NotepadDismissPipeName = "NotepadOverlayDismissPipe";
        private const string WordSelectionPipeName = "WordOverlaySelectionPipe";
        private const string SlackSelectionPipeName = "SlackOverlaySelectionPipe";
        private const string NotepadSelectionPipeName = "NotepadOverlaySelectionPipe";
        private const string WordQuranicResultPipeName = "WordOverlayQuranicResultPipe";
        private const string SlackQuranicResultPipeName = "SlackOverlayQuranicResultPipe";
        private const string NotepadQuranicResultPipeName = "NotepadOverlayQuranicResultPipe";
        private SuggestionVisual? _currentSuggestion = null; // Store current suggestion for Apply button
        private string _currentService = "Word"; // Track which service sent the current suggestions
        private Dictionary<string, List<QuranicVerseData>> _quranicVerseData = new Dictionary<string, List<QuranicVerseData>>(); // Store all verses per match (keyed by suggestion ID)
        private SuggestionVisual? _currentQuranicSuggestion = null; // Store current Quranic suggestion for replacement
        private QuranicVerseData? _selectedVerse = null; // Store selected verse for replacement

        public OverlayWindow()
        {
            Console.WriteLine("[Overlay] Initializing window...");
            try
            {
                InitializeComponent();
                // Store reference in App for access from sidebar
                App.OverlayWindowInstance = this;
                Console.WriteLine("[Overlay] Window initialized successfully");
                Console.WriteLine("[Overlay] Starting pipe servers for Word, Slack, and Notepad...");
                Task.Run(() => StartPipeServer(WordPipeName, "Word"));
                Task.Run(() => StartPipeServer(SlackPipeName, "Slack"));
                Task.Run(() => StartPipeServer(NotepadPipeName, "Notepad"));
                Task.Run(() => StartSelectionPipeServer(WordSelectionPipeName, "Word"));
                Task.Run(() => StartSelectionPipeServer(SlackSelectionPipeName, "Slack"));
                Task.Run(() => StartSelectionPipeServer(NotepadSelectionPipeName, "Notepad"));
                Task.Run(() => StartQuranicPipeServer(WordQuranicResultPipeName, "Word"));
                Task.Run(() => StartQuranicPipeServer(SlackQuranicResultPipeName, "Slack"));
                Task.Run(() => StartQuranicPipeServer(NotepadQuranicResultPipeName, "Notepad"));
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] ERROR in constructor: {ex.Message}");
                Console.WriteLine($"[Overlay] Stack trace: {ex.StackTrace}");
                throw;
            }
        }

        private async Task StartPipeServer(string pipeName, string serviceName)
        {
            Console.WriteLine($"[Overlay] Pipe server thread started for {serviceName}");
            Console.WriteLine($"[Overlay] Listening on pipe: {pipeName}");

            while (true)
            {
                try
                {
                    Console.WriteLine($"[Overlay] [{serviceName}] Waiting for connection...");
                    using (var server = new System.IO.Pipes.NamedPipeServerStream(pipeName, System.IO.Pipes.PipeDirection.In))
                    {
                        await server.WaitForConnectionAsync();
                        Console.WriteLine($"[Overlay] [{serviceName}] Client connected!");

                        // Show loader when we start receiving data (scanning is happening)
                        Dispatcher.Invoke(() => App.FloatingBtn?.ShowLoader());

                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var json = await reader.ReadToEndAsync();
                            Console.WriteLine($"[Overlay] [{serviceName}] Received {json?.Length ?? 0} bytes");
                            if (!string.IsNullOrEmpty(json))
                            {
                                Console.WriteLine($"[Overlay] [{serviceName}] JSON data: {json.Substring(0, Math.Min(200, json.Length))}...");
                                Console.WriteLine($"[Overlay] [{serviceName}] Full JSON length: {json.Length} characters");
                                await Dispatcher.InvokeAsync(() =>
                                {
                                    try
                                    {
                                        // System.Text.Json can't deserialize WPF Rect directly, so we need custom options
                                        var options = new System.Text.Json.JsonSerializerOptions
                                        {
                                            PropertyNameCaseInsensitive = true
                                        };

                                        // Try to deserialize as a list of dictionaries first to handle Rect manually
                                        var jsonDoc = System.Text.Json.JsonDocument.Parse(json);
                                        var suggestions = new List<SuggestionVisual>();

                                        foreach (var element in jsonDoc.RootElement.EnumerateArray())
                                        {
                                            var sv = new SuggestionVisual();
                                            if (element.TryGetProperty("type", out var typeProp))
                                                sv.type = typeProp.GetString() ?? "";
                                            if (element.TryGetProperty("suggestion", out var suggProp))
                                                sv.suggestion = suggProp.GetString() ?? "";
                                            if (element.TryGetProperty("OriginalText", out var origProp))
                                                sv.OriginalText = origProp.GetString() ?? "";
                                            if (element.TryGetProperty("id", out var idProp))
                                                sv.id = idProp.GetString() ?? "";
                                            if (element.TryGetProperty("from", out var fromProp))
                                                sv.from = fromProp.GetInt32();
                                            if (element.TryGetProperty("to", out var toProp))
                                                sv.to = toProp.GetInt32();

                                            // Handle Rect - it might be serialized as an object with X, Y, Width, Height
                                            if (element.TryGetProperty("Rect", out var rectProp))
                                            {
                                                if (rectProp.ValueKind == System.Text.Json.JsonValueKind.Object)
                                                {
                                                    double x = 0, y = 0, width = 0, height = 0;
                                                    if (rectProp.TryGetProperty("X", out var xProp))
                                                        x = xProp.GetDouble();
                                                    if (rectProp.TryGetProperty("Y", out var yProp))
                                                        y = yProp.GetDouble();
                                                    if (rectProp.TryGetProperty("Width", out var wProp))
                                                        width = wProp.GetDouble();
                                                    if (rectProp.TryGetProperty("Height", out var hProp))
                                                        height = hProp.GetDouble();
                                                    sv.Rect = new Rect(x, y, width, height);
                                                }
                                            }

                                            suggestions.Add(sv);
                                            Console.WriteLine($"[Overlay] [{serviceName}] Deserialized suggestion: '{sv.OriginalText}' at Rect {sv.Rect}");
                                        }

                                        Console.WriteLine($"[Overlay] [{serviceName}] Parsed {suggestions?.Count ?? 0} suggestions");
                                        var quranicCount = suggestions.Count(s => s.type == "quranic");
                                        if (quranicCount > 0)
                                        {
                                            Console.WriteLine($"[Overlay] [{serviceName}] Found {quranicCount} Quranic verse(s) in suggestions");
                                        }
                                        _currentService = serviceName; // Track which service sent these
                                        App.CurrentService = serviceName; // Also update App-level tracking for sidebar
                                        UpdateSuggestions(suggestions);
                                    }
                                    catch (Exception ex)
                                    {
                                        Console.WriteLine($"[Overlay] [{serviceName}] JSON Error: {ex.Message}");
                                        Console.WriteLine($"[Overlay] [{serviceName}] JSON Error Stack: {ex.StackTrace}");
                                        System.Diagnostics.Debug.WriteLine($"Overlay JSON Error: {ex.Message}");
                                    }
                                });
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"[{serviceName}] Pipe Error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private void Window_Loaded(object sender, RoutedEventArgs e)
        {
            Console.WriteLine("[Overlay] Window_Loaded called");

            // Make the window cover the entire screen (all monitors)
            // This is crucial because coordinates from Word are in screen coordinates
            this.Left = SystemParameters.VirtualScreenLeft;
            this.Top = SystemParameters.VirtualScreenTop;
            this.Width = SystemParameters.VirtualScreenWidth;
            this.Height = SystemParameters.VirtualScreenHeight;

            Console.WriteLine($"[Overlay] Window positioned: ({this.Left}, {this.Top}) Size: {this.Width}x{this.Height}");

            // Make sure canvas matches window size
            OverlayCanvas.Width = this.Width;
            OverlayCanvas.Height = this.Height;

            Console.WriteLine($"[Overlay] Canvas sized: {OverlayCanvas.Width}x{OverlayCanvas.Height}");

            SetupVisibilityTimer();
        }

        // Public method to be called (via IPC/WCF/Pipe) to update suggestions
        public void UpdateSuggestions(List<SuggestionVisual> suggestions)
        {
            Console.WriteLine($"[Overlay] ========================================");
            Console.WriteLine($"[Overlay] UpdateSuggestions called with {suggestions?.Count ?? 0} items");
            var quranicCount = suggestions?.Count(s => s.type == "quranic") ?? 0;
            if (quranicCount > 0)
            {
                Console.WriteLine($"[Overlay] Including {quranicCount} Quranic verse(s)");
            }
            Console.WriteLine($"[Overlay] Clearing canvas (had {OverlayCanvas.Children.Count} children)");
            OverlayCanvas.Children.Clear();
            if (suggestions == null)
            {
                Console.WriteLine("[Overlay] Suggestions is null, returning");
                return;
            }

            // Only show suggestions when the appropriate app is in foreground
            IntPtr hWnd = GetForegroundWindow();
            uint processId;
            GetWindowThreadProcessId(hWnd, out processId);

            try
            {
                var process = System.Diagnostics.Process.GetProcessById((int)processId);
                string processName = process.ProcessName;
                Console.WriteLine($"[Overlay] Process name: {processName}");

                // Check if foreground app matches the source of suggestions
                bool shouldShow = false;
                if (_currentService == "Word" && processName.Equals("WINWORD", StringComparison.OrdinalIgnoreCase))
                    shouldShow = true;
                else if (_currentService == "Slack" && (processName.Equals("Slack", StringComparison.OrdinalIgnoreCase) || processName.Equals("slack", StringComparison.OrdinalIgnoreCase)))
                    shouldShow = true;
                else if (_currentService == "Notepad" && (processName.Equals("Notepad", StringComparison.OrdinalIgnoreCase) || processName.Equals("notepad", StringComparison.OrdinalIgnoreCase)))
                    shouldShow = true;

                if (!shouldShow)
                {
                    Console.WriteLine($"[Overlay] Source app ({_currentService}) not in foreground (Active: {processName}), ignoring suggestions");
                    // For Quranic verses, we still want to show them even if Word is not in foreground
                    // (they're user-initiated via button click)
                    var hasQuranicVerses = suggestions.Any(s => s.type == "quranic");
                    if (!hasQuranicVerses)
                    {
                        return;
                    }
                    else
                    {
                        Console.WriteLine($"[Overlay] Allowing Quranic verses to display even though {_currentService} is not in foreground");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] Error checking foreground: {ex.Message}");
                // Continue anyway if we can't check
            }

            // Get current DPI scale
            var source = PresentationSource.FromVisual(this);
            double dpiX = 1.0;
            double dpiY = 1.0;

            if (source != null)
            {
                dpiX = source.CompositionTarget.TransformToDevice.M11;
                dpiY = source.CompositionTarget.TransformToDevice.M22;
                Console.WriteLine($"[Overlay] DPI Scale: {dpiX}x{dpiY}");
            }

            // Get window position for coordinate conversion
            // Word returns absolute screen coordinates, but canvas is relative to window
            // Window position is already in DIPs (WPF units)
            double windowLeft = this.Left;
            double windowTop = this.Top;

            // PREPROCESSING: Calculate first line Y for Notepad suggestions with invalid bounds
            // Some Notepad suggestions have wrong Y and Height (UI Automation returns entire text area)
            const double MAX_VALID_HEIGHT = 50.0; // After DPI conversion, normal line height is ~17.6
            const double DEFAULT_LINE_HEIGHT = 17.6;

            double? firstLineY = null;
            double? minValidY = null;

            // First pass: Find minimum Y from correctly-positioned suggestions
            foreach (var s in suggestions)
            {
                double dipHeight = s.Rect.Height / dpiY;
                if (dipHeight <= MAX_VALID_HEIGHT && dipHeight > 0)
                {
                    double dipY = s.Rect.Y / dpiY;
                    double relY = dipY - windowTop;
                    if (minValidY == null || relY < minValidY)
                    {
                        minValidY = relY;
                    }
                }
            }

            // Calculate first line Y by subtracting one line height from minimum valid Y
            // This assumes bad-Y suggestions are typically on line 1 (before any valid ones)
            if (minValidY.HasValue)
            {
                firstLineY = minValidY.Value - DEFAULT_LINE_HEIGHT;
                Console.WriteLine($"[Overlay] Calculated first line Y: {firstLineY:F1} (from minValidY: {minValidY:F1})");
            }

            int added = 0;
            int index = 0;
            foreach (var s in suggestions)
            {
                index++;
                // Convert screen pixels (from Word) to WPF DIPs and make relative to window
                var pixelRect = s.Rect;

                // Convert screen pixels to DIPs
                double dipX = pixelRect.X / dpiX;
                double dipY = pixelRect.Y / dpiY;
                double dipWidth = pixelRect.Width / dpiX;
                double dipHeight = pixelRect.Height / dpiY;

                // Make coordinates relative to overlay window (both are in DIPs now)
                double relativeX = dipX - windowLeft;
                double relativeY = dipY - windowTop;

                // FIX: Correct Y position for suggestions with invalid Height
                // When Height > 50, the Y and Height are both wrong (UI Automation returned text area bounds)
                bool yWasCorrected = false;
                if (dipHeight > MAX_VALID_HEIGHT && firstLineY.HasValue)
                {
                    double originalY = relativeY;
                    relativeY = firstLineY.Value;
                    dipHeight = DEFAULT_LINE_HEIGHT;
                    yWasCorrected = true;
                    Console.WriteLine($"[Overlay] ⚠️ Y CORRECTED: '{s.OriginalText}' Y={originalY:F1} → {relativeY:F1} (first line), H → {dipHeight:F1}");
                }

                var dipRect = new Rect(relativeX, relativeY, dipWidth, dipHeight);

                Console.WriteLine($"[Overlay] ========================================");
                Console.WriteLine($"[Overlay] Processing squiggle #{index}/{suggestions.Count}");
                Console.WriteLine($"[Overlay] Text: '{s.OriginalText}'");
                Console.WriteLine($"[Overlay] Type: {s.type}");
                Console.WriteLine($"[Overlay] Screen pixels: X={pixelRect.X}, Y={pixelRect.Y}, W={pixelRect.Width}, H={pixelRect.Height}");
                Console.WriteLine($"[Overlay] DPI Scale: {dpiX}x{dpiY}");
                Console.WriteLine($"[Overlay] Window position: Left={windowLeft}, Top={windowTop}");
                Console.WriteLine($"[Overlay] After DPI conversion: X={dipX}, Y={dipY}, W={dipWidth}, H={dipHeight}");
                Console.WriteLine($"[Overlay] Relative to window: X={relativeX}, Y={relativeY}, W={dipWidth}, H={dipHeight}");
                Console.WriteLine($"[Overlay] Final rect: {dipRect}");
                Console.WriteLine($"[Overlay] ========================================");

                // Validate rect before creating squiggle
                if (dipWidth <= 0 || dipHeight <= 0 || double.IsNaN(relativeX) || double.IsNaN(relativeY) ||
                    double.IsInfinity(relativeX) || double.IsInfinity(relativeY))
                {
                    Console.WriteLine($"[Overlay] WARNING: Invalid rect for '{s.OriginalText}' (width={dipWidth}, height={dipHeight}, x={relativeX}, y={relativeY}), skipping");
                    continue;
                }

                // Check if rect is within reasonable bounds (not too far off-screen)
                // Allow some margin for multi-monitor setups
                double maxX = this.Width + 1000; // Allow 1000 pixels margin
                double maxY = this.Height + 1000;
                if (relativeX < -1000 || relativeX > maxX || relativeY < -1000 || relativeY > maxY)
                {
                    Console.WriteLine($"[Overlay] WARNING: Rect for '{s.OriginalText}' is out of bounds (x={relativeX}, y={relativeY}, canvas={this.Width}x{this.Height}), skipping");
                    continue;
                }

                // Ensure minimum width for visibility
                if (dipWidth < 5)
                {
                    Console.WriteLine($"[Overlay] WARNING: Width too small ({dipWidth}), using minimum of 5");
                    dipWidth = 5;
                    dipRect = new Rect(relativeX, relativeY, dipWidth, dipHeight);
                }

                var squiggleElement = SquiggleRenderer.CreateSquiggle(dipRect, s.type);

                // Cast to FrameworkElement to access Tag property
                if (squiggleElement is System.Windows.FrameworkElement squiggleContainer)
                {
                    squiggleContainer.Tag = s;
                    squiggleContainer.MouseLeftButtonDown += Squiggle_Click;
                    squiggleContainer.MouseEnter += Squiggle_MouseEnter;
                    squiggleContainer.MouseLeave += Squiggle_MouseLeave;
                    OverlayCanvas.Children.Add(squiggleContainer);
                    added++;
                    Console.WriteLine($"[Overlay] ✓ Added squiggle #{added} for '{s.OriginalText}' at ({relativeX}, {relativeY})");
                }
                else
                {
                    Console.WriteLine($"[Overlay] ERROR: Squiggle element is not a FrameworkElement");
                }
            }
            Console.WriteLine($"[Overlay] ========================================");
            Console.WriteLine($"[Overlay] SUMMARY: Processed {suggestions.Count} suggestions, added {added} squiggles to canvas");
            Console.WriteLine($"[Overlay] Canvas now has {OverlayCanvas.Children.Count} children");

            // Log all canvas children for debugging
            int childIndex = 0;
            foreach (var child in OverlayCanvas.Children)
            {
                if (child is System.Windows.FrameworkElement fe && fe.Tag is SuggestionVisual sv)
                {
                    var left = System.Windows.Controls.Canvas.GetLeft(fe);
                    var top = System.Windows.Controls.Canvas.GetTop(fe);
                    var zIndex = System.Windows.Controls.Canvas.GetZIndex(fe);
                    Console.WriteLine($"[Overlay] Canvas child #{childIndex}: Text='{sv.OriginalText}', Pos=({left},{top}), Z={zIndex}, ID={sv.id}");
                }
                childIndex++;
            }
            Console.WriteLine($"[Overlay] ========================================");

            // Update both floating button and sidebar with all suggestions
            // Filter out Quranic verses from sidebar and floating button count (they should only show in tooltips)
            var nonQuranicSuggestions = suggestions.Where(s => s.type != "quranic").ToList();

            if (nonQuranicSuggestions.Count > 0)
            {
                Console.WriteLine($"[Overlay] Showing floating button with {nonQuranicSuggestions.Count} suggestions (excluding {suggestions.Count - nonQuranicSuggestions.Count} Quranic verses)");
                App.FloatingBtn?.UpdateCount(nonQuranicSuggestions.Count);

                // Pre-load sidebar with data but keep it hidden (excluding Quranic verses)
                App.Sidebar?.UpdateSuggestions(nonQuranicSuggestions);
                App.Sidebar?.Hide();
            }
            else
            {
                Console.WriteLine("[Overlay] No suggestions, showing floating button with count 0 and clearing sidebar");
                App.FloatingBtn?.UpdateCount(0);
                // Clear sidebar suggestions explicitly
                App.Sidebar?.UpdateSuggestions(new List<SuggestionVisual>());
                App.Sidebar?.Hide();
            }

            // Hide loader when suggestions processing is complete
            App.FloatingBtn?.HideLoader();
        }

        private void Squiggle_MouseEnter(object sender, MouseEventArgs e)
        {
            Mouse.OverrideCursor = Cursors.Hand;
        }

        private void Squiggle_MouseLeave(object sender, MouseEventArgs e)
        {
            Mouse.OverrideCursor = null;
        }

        private void Squiggle_Click(object sender, MouseButtonEventArgs e)
        {
            // Handle both Path and Canvas (container) clicks
            UIElement element = sender as UIElement;
            SuggestionVisual s = null;

            if (sender is Path path && path.Tag is SuggestionVisual)
            {
                s = path.Tag as SuggestionVisual;
            }
            else if (sender is System.Windows.Controls.Canvas canvas && canvas.Tag is SuggestionVisual)
            {
                s = canvas.Tag as SuggestionVisual;
            }

            if (s != null && element != null)
            {
                // Check if this is a Quranic verse - show special tooltip
                if (s.type == "quranic")
                {
                    ShowQuranicTooltip(s, element);
                    return;
                }

                // Store current suggestion for Apply button
                _currentSuggestion = s;

                // Update tooltip content - find elements by name
                var originalTextRun = LogicalTreeHelper.FindLogicalNode(SuggestionPopup.Child, "OriginalTextRun") as System.Windows.Documents.Run;
                if (originalTextRun == null)
                {
                    // Try alternative method
                    var border = SuggestionPopup.Child as Border;
                    if (border != null)
                    {
                        var stackPanel = border.Child as System.Windows.Controls.StackPanel;
                        if (stackPanel != null)
                        {
                            var grid = stackPanel.Children[1] as Grid;
                            if (grid != null)
                            {
                                var textBlock = grid.Children[0] as System.Windows.Controls.TextBlock;
                                if (textBlock != null && textBlock.Inlines.Count > 1)
                                {
                                    // Use LINQ to access the Run element (InlineCollection doesn't support indexing)
                                    originalTextRun = textBlock.Inlines.OfType<System.Windows.Documents.Run>().ElementAtOrDefault(1);
                                }
                            }
                        }
                    }
                }
                if (originalTextRun != null)
                {
                    originalTextRun.Text = $"\"{s.OriginalText}\"";
                }

                var suggestionText = LogicalTreeHelper.FindLogicalNode(SuggestionPopup.Child, "SuggestionText") as System.Windows.Controls.TextBlock;
                if (suggestionText == null)
                {
                    // Try alternative method
                    var border = SuggestionPopup.Child as Border;
                    if (border != null)
                    {
                        var stackPanel = border.Child as System.Windows.Controls.StackPanel;
                        if (stackPanel != null)
                        {
                            var blueBorder = stackPanel.Children[2] as Border;
                            if (blueBorder != null)
                            {
                                var grid = blueBorder.Child as Grid;
                                if (grid != null)
                                {
                                    var stackPanel2 = grid.Children[1] as System.Windows.Controls.StackPanel;
                                    if (stackPanel2 != null && stackPanel2.Children.Count > 1)
                                    {
                                        suggestionText = stackPanel2.Children[1] as System.Windows.Controls.TextBlock;
                                    }
                                }
                            }
                        }
                    }
                }
                if (suggestionText != null)
                {
                    suggestionText.Text = s.suggestion;
                }

                // Update tooltip title based on error type
                if (TooltipTitleText != null)
                {
                    TooltipTitleText.Text = GetTitleForType(s.type);
                }

                SuggestionPopup.PlacementTarget = element;
                SuggestionPopup.IsOpen = true;

                Console.WriteLine($"[Overlay] Tooltip opened for suggestion: {s.id}, stored in _currentSuggestion");
            }
        }

        private string FormatErrorType(string type)
        {
            if (string.IsNullOrEmpty(type)) return "Error";
            return char.ToUpper(type[0]) + type.Substring(1).ToLower();
        }

        private string GetTitleForType(string type)
        {
            switch (type?.ToLower())
            {
                case "spelling": return "Spelling mistake detected.";
                case "grammar": return "Grammar error found.";
                case "structure": return "Enhance structure.";
                case "style": return "Style suggestion.";
                case "acronym": return "Acronym suggestion.";
                case "morphology": return "Morphology issue.";
                default: return "Error detected.";
            }
        }

        private Brush GetColorForType(string type)
        {
            switch (type?.ToLower())
            {
                case "spelling":
                    return new SolidColorBrush(Color.FromRgb(228, 0, 0));
                case "grammar":
                    return new SolidColorBrush(Color.FromRgb(21, 195, 154));
                case "style":
                    return new SolidColorBrush(Color.FromRgb(180, 73, 242));
                case "acronym":
                    return new SolidColorBrush(Color.FromRgb(246, 110, 18));
                case "morphology":
                    return new SolidColorBrush(Color.FromRgb(50, 1, 213));
                case "structure":
                    return new SolidColorBrush(Color.FromRgb(243, 178, 0));
                default:
                    return new SolidColorBrush(Color.FromRgb(1, 151, 213));
            }
        }

        private async void ApplySuggestion_Click(object sender, RoutedEventArgs e)
        {
            Console.WriteLine($"[Overlay] ========================================");
            Console.WriteLine($"[Overlay] ApplySuggestion_Click called!");
            Console.WriteLine($"[Overlay] Sender type: {sender?.GetType().Name}");
            Console.WriteLine($"[Overlay] ========================================");

            // Stop event propagation to prevent issues
            e.Handled = true;

            SuggestionVisual s = null;

            // ALWAYS use stored field first - it's set when tooltip opens and is most reliable
            if (_currentSuggestion != null)
            {
                s = _currentSuggestion;
                Console.WriteLine($"[Overlay] Using _currentSuggestion field: {s.id}");
            }
            // Fallback: Try to get from DataContext (for buttons inside ItemsControl template)
            else if (sender is Button btn && btn.DataContext is SuggestionVisual)
            {
                s = btn.DataContext as SuggestionVisual;
                Console.WriteLine($"[Overlay] Got suggestion from DataContext: {s.id}");
            }

            // If still null, show error
            if (s == null)
            {
                Console.WriteLine("[Overlay] ERROR: Could not get suggestion from Apply button click");
                MessageBox.Show("Could not find suggestion to apply. Please try clicking the suggestion text above.", "Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            Console.WriteLine($"[Overlay] ========================================");
            Console.WriteLine($"[Overlay] APPLY BUTTON CLICKED!");
            Console.WriteLine($"[Overlay] Suggestion ID: {s.id}");
            Console.WriteLine($"[Overlay] Text: '{s.OriginalText}' -> '{s.suggestion}'");
            Console.WriteLine($"[Overlay] ========================================");

            // Communicate back to Add-in to apply change
            SuggestionPopup.IsOpen = false;
            _currentSuggestion = null; // Clear after use

            try
            {
                // Send suggestion ID to the appropriate service (Word, Slack, or Notepad)
                string acceptPipeName = _currentService switch
                {
                    "Slack" => SlackAcceptPipeName,
                    "Notepad" => NotepadAcceptPipeName,
                    _ => WordAcceptPipeName
                };
                await Task.Run(async () =>
                {
                    Console.WriteLine($"[Overlay] Connecting to acceptance pipe ({_currentService})...");
                    using (var client = new System.IO.Pipes.NamedPipeClientStream(".", acceptPipeName, System.IO.Pipes.PipeDirection.Out))
                    {
                        await client.ConnectAsync(2000);
                        Console.WriteLine($"[Overlay] Connected to acceptance pipe ({_currentService})!");
                        using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                        {
                            await writer.WriteLineAsync(s.id);
                            Console.WriteLine($"[Overlay] ✓ Sent acceptance to {_currentService}: {s.id}");
                        }
                    }
                });

                // Remove the squiggle from canvas
                // Need to check both Path and Canvas containers
                var elementToRemove = OverlayCanvas.Children.OfType<System.Windows.FrameworkElement>()
                    .FirstOrDefault(p => p.Tag is SuggestionVisual sv && sv.id == s.id);
                if (elementToRemove != null)
                {
                    OverlayCanvas.Children.Remove(elementToRemove);
                    Console.WriteLine($"[Overlay] Removed squiggle from canvas for ID: {s.id}");
                }
                else
                {
                    Console.WriteLine($"[Overlay] WARNING: Could not find squiggle to remove for ID: {s.id}");
                }

                // Also update sidebar and floating button
                App.Sidebar?.RemoveSuggestionById(s.id);
                int newCount = App.Sidebar?.SuggestionCount ?? 0;
                App.FloatingBtn?.UpdateCount(newCount);
                Console.WriteLine($"[Overlay] Updated floating button count to: {newCount}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] ERROR applying suggestion: {ex.Message}");
                Console.WriteLine($"[Overlay] Stack trace: {ex.StackTrace}");
                System.Diagnostics.Debug.WriteLine($"Error applying suggestion: {ex.Message}");
                MessageBox.Show($"Failed to apply suggestion: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ApplyFromTooltip_PreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            Console.WriteLine($"[Overlay] ApplyFromTooltip_PreviewMouseDown called!");
            // Don't handle here, let the Click event handle it
            // This is just for debugging to see if the button is receiving mouse events
        }

        private void CloseQuranicTooltip_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                QuranicTooltip.IsOpen = false;
                _currentQuranicSuggestion = null;
                Console.WriteLine("[Overlay] Quranic tooltip closed via close button");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] Error closing Quranic tooltip: {ex.Message}");
            }
        }

        private void CloseTooltip_Click(object sender, RoutedEventArgs e)
        {
            SuggestionPopup.IsOpen = false;
            _currentSuggestion = null; // Clear when popup is closed
        }

        private async void Ignore_Click(object sender, RoutedEventArgs e)
        {
            SuggestionVisual s = _currentSuggestion;

            if (s == null)
            {
                Console.WriteLine("[Overlay] ERROR: Could not get suggestion from Dismiss button click");
                SuggestionPopup.IsOpen = false;
                return;
            }

            Console.WriteLine($"[Overlay] Dismiss button clicked for ID: {s.id}");

            // Send dismiss to the appropriate service (Word, Slack, or Notepad)
            try
            {
                string dismissPipeName = _currentService switch
                {
                    "Slack" => SlackDismissPipeName,
                    "Notepad" => NotepadDismissPipeName,
                    _ => WordDismissPipeName
                };
                await Task.Run(async () =>
                {
                    Console.WriteLine($"[Overlay] Connecting to dismissal pipe ({_currentService})...");
                    using (var client = new System.IO.Pipes.NamedPipeClientStream(".", dismissPipeName, System.IO.Pipes.PipeDirection.Out))
                    {
                        await client.ConnectAsync(2000);
                        Console.WriteLine($"[Overlay] Connected to dismissal pipe ({_currentService})!");
                        using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                        {
                            await writer.WriteLineAsync(s.id);
                            Console.WriteLine($"[Overlay] ✓ Sent dismissal to {_currentService}: {s.id}");
                        }
                    }
                });

                // Remove the squiggle from canvas
                var elementToRemove = OverlayCanvas.Children.OfType<System.Windows.FrameworkElement>()
                    .FirstOrDefault(p => p.Tag is SuggestionVisual sv && sv.id == s.id);

                if (elementToRemove != null)
                {
                    OverlayCanvas.Children.Remove(elementToRemove);
                    Console.WriteLine($"[Overlay] Removed squiggle from canvas for ID: {s.id}");
                }
                else
                {
                    Console.WriteLine($"[Overlay] WARNING: Could not find squiggle to remove for ID: {s.id}");
                }

                // Also update sidebar and floating button
                App.Sidebar?.RemoveSuggestionById(s.id);
                int newCount = App.Sidebar?.SuggestionCount ?? 0;
                App.FloatingBtn?.UpdateCount(newCount);
                Console.WriteLine($"[Overlay] Updated floating button count to: {newCount}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] ERROR dismissing suggestion: {ex.Message}");
                Console.WriteLine($"[Overlay] Stack trace: {ex.StackTrace}");
                System.Diagnostics.Debug.WriteLine($"Error dismissing suggestion: {ex.Message}");
            }

            SuggestionPopup.IsOpen = false;
        }

        /// <summary>
        /// Public method to remove a squiggle from the canvas by suggestion ID
        /// Called from sidebar acceptance to immediately remove the underline
        /// </summary>
        public void RemoveSquiggleById(string suggestionId)
        {
            Dispatcher.Invoke(() =>
            {
                // Remove the squiggle from canvas
                var elementToRemove = OverlayCanvas.Children.OfType<System.Windows.FrameworkElement>()
                    .FirstOrDefault(p => p.Tag is SuggestionVisual sv && sv.id == suggestionId);

                if (elementToRemove != null)
                {
                    OverlayCanvas.Children.Remove(elementToRemove);
                    Console.WriteLine($"[Overlay] Removed squiggle from canvas for ID: {suggestionId} (from sidebar)");
                }
                else
                {
                    Console.WriteLine($"[Overlay] WARNING: Could not find squiggle to remove for ID: {suggestionId}");
                }
            });
        }

        // P/Invoke for window visibility
        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        private System.Windows.Threading.DispatcherTimer _visibilityTimer;
        private string _lastActiveProcess = "";

        private void SetupVisibilityTimer()
        {
            _visibilityTimer = new System.Windows.Threading.DispatcherTimer();
            _visibilityTimer.Interval = TimeSpan.FromMilliseconds(500);
            _visibilityTimer.Tick += VisibilityTimer_Tick;
            _visibilityTimer.Start();
        }

        private void VisibilityTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                IntPtr hWnd = GetForegroundWindow();
                uint processId;
                GetWindowThreadProcessId(hWnd, out processId);

                var process = System.Diagnostics.Process.GetProcessById((int)processId);
                string processName = process.ProcessName;

                // Show overlay for Word, Slack, and Notepad
                bool shouldShow = processName.Equals("WINWORD", StringComparison.OrdinalIgnoreCase) ||
                                 processName.Equals("Slack", StringComparison.OrdinalIgnoreCase) ||
                                 processName.Equals("slack", StringComparison.OrdinalIgnoreCase) ||
                                 processName.Equals("Notepad", StringComparison.OrdinalIgnoreCase) ||
                                 processName.Equals("notepad", StringComparison.OrdinalIgnoreCase);

                // Check if the foreground window is OUR overlay or sidebar or popup
                bool isOurApp = process.Id == System.Diagnostics.Process.GetCurrentProcess().Id;

                if (shouldShow)
                {
                    if (this.Visibility != Visibility.Visible)
                    {
                        this.Visibility = Visibility.Visible;
                        Console.WriteLine($"[Overlay] {processName} is foreground, showing overlay");
                    }

                    // Track active process
                    if (_lastActiveProcess != processName)
                    {
                        // Process changed - clear suggestions from previous process
                        if (!string.IsNullOrEmpty(_lastActiveProcess) && _lastActiveProcess != processName)
                        {
                            Console.WriteLine($"[Overlay] Process changed from {_lastActiveProcess} to {processName}, clearing suggestions");
                            ClearAllSuggestions();
                        }
                        _lastActiveProcess = processName;
                    }
                }
                else
                {
                    if (!isOurApp)
                    {
                        // Switching away from supported app - clear suggestions immediately
                        if (this.Visibility == Visibility.Visible)
                        {
                            Console.WriteLine($"[Overlay] Switching away from {_lastActiveProcess} to {processName}, clearing suggestions and hiding overlay");
                            ClearAllSuggestions();
                            this.Visibility = Visibility.Hidden;
                            _lastActiveProcess = "";
                        }
                        else if (!string.IsNullOrEmpty(_lastActiveProcess))
                        {
                            // Already hidden but still have suggestions - clear them
                            Console.WriteLine($"[Overlay] Already hidden but clearing suggestions for {_lastActiveProcess}");
                            ClearAllSuggestions();
                            _lastActiveProcess = "";
                        }
                    }
                }
            }
            catch (Exception)
            {
                // Ignore errors (process might have exited)
            }
        }

        private async Task StartSelectionPipeServer(string pipeName, string serviceName)
        {
            Console.WriteLine($"[Overlay] Selection pipe server thread started for {serviceName}");
            Console.WriteLine($"[Overlay] Listening on selection pipe: {pipeName}");

            while (true)
            {
                try
                {
                    Console.WriteLine($"[Overlay] [{serviceName}] Waiting for selection connection...");
                    using (var server = new System.IO.Pipes.NamedPipeServerStream(pipeName, System.IO.Pipes.PipeDirection.In))
                    {
                        await server.WaitForConnectionAsync();
                        Console.WriteLine($"[Overlay] [{serviceName}] Selection client connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var json = await reader.ReadToEndAsync();
                            Console.WriteLine($"[Overlay] [{serviceName}] Received selection data: {json?.Length ?? 0} bytes");
                            if (!string.IsNullOrEmpty(json))
                            {
                                await Dispatcher.InvokeAsync(() =>
                                {
                                    try
                                    {
                                        var jsonDoc = System.Text.Json.JsonDocument.Parse(json);
                                        if (jsonDoc.RootElement.TryGetProperty("x", out var xProp) &&
                                            jsonDoc.RootElement.TryGetProperty("y", out var yProp) &&
                                            jsonDoc.RootElement.TryGetProperty("hasSelection", out var hasSelectionProp))
                                        {
                                            double x = xProp.GetDouble();
                                            double y = yProp.GetDouble();
                                            bool hasSelection = hasSelectionProp.GetBoolean();

                                            App.CurrentService = serviceName;

                                            if (hasSelection)
                                            {
                                                // Store the current selection position
                                                App.SetCurrentSelectionPosition(x, y);

                                                Console.WriteLine($"[Overlay] [{serviceName}] Selection detected at ({x}, {y}), showing button immediately");

                                                // Show the button immediately on UI thread
                                                Dispatcher.Invoke(() =>
                                                {
                                                    if (App.SelectionBtn != null)
                                                    {
                                                        App.SelectionBtn.ShowAtPosition(x, y);
                                                    }
                                                });
                                            }
                                            else
                                            {
                                                Console.WriteLine($"[Overlay] [{serviceName}] Hiding selection button");
                                                App.SelectionBtn?.HideButton();
                                                // Clear processed selection when selection is cleared
                                                App.ClearProcessedSelection();
                                                App.SetCurrentSelectionPosition(0, 0); // Clear current selection
                                            }
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        Console.WriteLine($"[Overlay] [{serviceName}] Error processing selection: {ex.Message}");
                                    }
                                });
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[Overlay] [{serviceName}] Selection pipe error: {ex.Message}");
                    await Task.Delay(1000);
                }
            }
        }

        private async Task StartQuranicPipeServer(string pipeName, string serviceName)
        {
            Console.WriteLine($"[Overlay] Quranic result pipe server thread started for {serviceName}");
            Console.WriteLine($"[Overlay] Listening on Quranic result pipe: {pipeName}");

            while (true)
            {
                try
                {
                    Console.WriteLine($"[Overlay] [{serviceName}] Waiting for Quranic verse result connection...");
                    using (var server = new System.IO.Pipes.NamedPipeServerStream(pipeName, System.IO.Pipes.PipeDirection.In))
                    {
                        await server.WaitForConnectionAsync();
                        Console.WriteLine($"[Overlay] [{serviceName}] Quranic verse result client connected!");
                        using (var reader = new System.IO.StreamReader(server))
                        {
                            var message = await reader.ReadToEndAsync();
                            Console.WriteLine($"[Overlay] [{serviceName}] Received Quranic verse result: {message?.Length ?? 0} bytes");
                            if (!string.IsNullOrEmpty(message))
                            {
                                await Dispatcher.InvokeAsync(() =>
                                {
                                    try
                                    {
                                        var jsonDoc = System.Text.Json.JsonDocument.Parse(message);

                                        // Check if it's an error response
                                        if (jsonDoc.RootElement.TryGetProperty("success", out var successProp) &&
                                            successProp.GetBoolean() == false)
                                        {
                                            string errorMessage = "No verse found in the text";
                                            if (jsonDoc.RootElement.TryGetProperty("error", out var errorProp))
                                            {
                                                errorMessage = errorProp.GetString() ?? errorMessage;
                                            }

                                            Console.WriteLine($"[Overlay] [{serviceName}] Quranic verse error: {errorMessage}");
                                            ShowErrorTooltip(errorMessage, App.SelectionBtn?.Left ?? 0, App.SelectionBtn?.Top ?? 0);
                                        }
                                        else if (jsonDoc.RootElement.TryGetProperty("verses", out var versesProp))
                                        {
                                            // Success - verses found
                                            var verses = versesProp.EnumerateArray().ToList();
                                            Console.WriteLine($"[Overlay] [{serviceName}] Found {verses.Count} Quranic verse(s)");

                                            // Store all verses in a list (keyed by a common identifier)
                                            var verseList = new List<QuranicVerseData>();
                                            foreach (var verse in verses)
                                            {
                                                string matchedText = "";
                                                string inputMatchedText = "";
                                                string chapter = "";
                                                string chapterEnglish = "";
                                                int verseNum = 0;
                                                string reference = "";
                                                double similarityScore = 0.0;
                                                bool isComplete = false;

                                                if (verse.TryGetProperty("matched_text", out var matchedTextProp))
                                                    matchedText = matchedTextProp.GetString() ?? "";
                                                if (verse.TryGetProperty("input_matched_text", out var inputMatchedTextProp))
                                                    inputMatchedText = inputMatchedTextProp.GetString() ?? "";
                                                if (verse.TryGetProperty("chapter", out var chapterProp))
                                                    chapter = chapterProp.GetString() ?? "";
                                                if (verse.TryGetProperty("verse", out var verseProp))
                                                    verseNum = verseProp.GetInt32();
                                                if (verse.TryGetProperty("reference", out var refProp))
                                                    reference = refProp.GetString() ?? "";
                                                if (verse.TryGetProperty("similarity_score", out var scoreProp))
                                                    similarityScore = scoreProp.GetDouble();
                                                if (verse.TryGetProperty("is_complete", out var completeProp))
                                                    isComplete = completeProp.GetBoolean();

                                                chapterEnglish = chapter;

                                                verseList.Add(new QuranicVerseData
                                                {
                                                    MatchedText = matchedText,
                                                    InputMatchedText = inputMatchedText,
                                                    Chapter = chapter,
                                                    ChapterEnglish = chapterEnglish,
                                                    Verse = verseNum,
                                                    Reference = reference,
                                                    SimilarityScore = similarityScore,
                                                    IsComplete = isComplete
                                                });
                                            }

                                            // Sort by similarity score (highest first), then by verse number
                                            verseList = verseList.OrderByDescending(v => v.SimilarityScore)
                                                                 .ThenBy(v => v.Verse)
                                                                 .ToList();

                                            // Store all verses with a key based on input text (for matching with suggestions)
                                            string inputText = verseList.FirstOrDefault()?.InputMatchedText ?? "";
                                            if (!string.IsNullOrEmpty(inputText))
                                            {
                                                _quranicVerseData[inputText] = verseList;
                                                Console.WriteLine($"[Overlay] [{serviceName}] Stored {verseList.Count} verses for input: '{inputText}'");
                                            }
                                        }
                                        else if (jsonDoc.RootElement.ValueKind == System.Text.Json.JsonValueKind.Array)
                                        {
                                            // Response is directly an array
                                            var verses = jsonDoc.RootElement.EnumerateArray().ToList();
                                            Console.WriteLine($"[Overlay] [{serviceName}] Found {verses.Count} Quranic verse(s)");

                                            // Store all verses in a list
                                            var verseList = new List<QuranicVerseData>();
                                            foreach (var verse in verses)
                                            {
                                                string matchedText = "";
                                                string inputMatchedText = "";
                                                string chapter = "";
                                                string chapterEnglish = "";
                                                int verseNum = 0;
                                                string reference = "";
                                                double similarityScore = 0.0;
                                                bool isComplete = false;

                                                if (verse.TryGetProperty("matched_text", out var matchedTextProp))
                                                    matchedText = matchedTextProp.GetString() ?? "";
                                                if (verse.TryGetProperty("input_matched_text", out var inputMatchedTextProp))
                                                    inputMatchedText = inputMatchedTextProp.GetString() ?? "";
                                                if (verse.TryGetProperty("chapter", out var chapterProp))
                                                    chapter = chapterProp.GetString() ?? "";
                                                if (verse.TryGetProperty("verse", out var verseProp))
                                                    verseNum = verseProp.GetInt32();
                                                if (verse.TryGetProperty("reference", out var refProp))
                                                    reference = refProp.GetString() ?? "";
                                                if (verse.TryGetProperty("similarity_score", out var scoreProp))
                                                    similarityScore = scoreProp.GetDouble();
                                                if (verse.TryGetProperty("is_complete", out var completeProp))
                                                    isComplete = completeProp.GetBoolean();

                                                chapterEnglish = chapter;

                                                verseList.Add(new QuranicVerseData
                                                {
                                                    MatchedText = matchedText,
                                                    InputMatchedText = inputMatchedText,
                                                    Chapter = chapter,
                                                    ChapterEnglish = chapterEnglish,
                                                    Verse = verseNum,
                                                    Reference = reference,
                                                    SimilarityScore = similarityScore,
                                                    IsComplete = isComplete
                                                });
                                            }

                                            // Sort by similarity score (highest first), then by verse number
                                            verseList = verseList.OrderByDescending(v => v.SimilarityScore)
                                                                 .ThenBy(v => v.Verse)
                                                                 .ToList();

                                            // Store all verses with a key based on input text
                                            string inputText = verseList.FirstOrDefault()?.InputMatchedText ?? "";
                                            if (!string.IsNullOrEmpty(inputText))
                                            {
                                                _quranicVerseData[inputText] = verseList;
                                                Console.WriteLine($"[Overlay] [{serviceName}] Stored {verseList.Count} verses for input: '{inputText}'");
                                            }
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        Console.WriteLine($"[Overlay] [{serviceName}] Error processing Quranic verse result: {ex.Message}");
                                    }

                                    // Hide loader when Quranic verse processing is complete
                                    App.FloatingBtn?.HideLoader();
                                });
                            }
                            else
                            {
                                // Hide loader even if message is empty
                                Dispatcher.Invoke(() => App.FloatingBtn?.HideLoader());
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[Overlay] [{serviceName}] Quranic pipe error: {ex.Message}");
                    // Hide loader on error
                    Dispatcher.Invoke(() => App.FloatingBtn?.HideLoader());
                    await Task.Delay(1000);
                }
            }
        }

        private void ShowQuranicTooltip(SuggestionVisual s, UIElement element)
        {
            try
            {
                // Check if tooltip is already open for this element - toggle it
                if (QuranicTooltip.IsOpen && QuranicTooltip.PlacementTarget == element)
                {
                    // Tooltip is already open for this element - close it
                    QuranicTooltip.IsOpen = false;
                    Console.WriteLine($"[Overlay] Quranic tooltip closed for: {s.id}");
                    return;
                }

                // Try to find verses by matching the original text
                string inputText = s.OriginalText ?? "";
                List<QuranicVerseData>? verses = null;

                // First try exact match with input text
                if (!string.IsNullOrEmpty(inputText) && _quranicVerseData.TryGetValue(inputText, out verses))
                {
                    Console.WriteLine($"[Overlay] Found {verses.Count} verses for input text: '{inputText}'");
                }
                else
                {
                    // Try to find by any matching input_matched_text
                    foreach (var kvp in _quranicVerseData)
                    {
                        if (kvp.Value.Any(v => v.InputMatchedText == inputText || v.MatchedText.Contains(inputText)))
                        {
                            verses = kvp.Value;
                            Console.WriteLine($"[Overlay] Found {verses.Count} verses by matching input text");
                            break;
                        }
                    }
                }

                if (verses != null && verses.Count > 0)
                {
                    // Set the items source for the list
                    QuranicVersesList.ItemsSource = verses.Select(v => new
                    {
                        MatchedText = v.MatchedText,
                        Reference = BuildReferenceText(v)
                    }).ToList();

                    // Reset selected verse
                    _selectedVerse = null;
                    QuranicReferenceText.Visibility = System.Windows.Visibility.Collapsed;
                }
                else
                {
                    // Fallback: show empty list or message
                    Console.WriteLine($"[Overlay] No verses found for input: '{inputText}'");
                    QuranicVersesList.ItemsSource = new List<object>();
                }

                QuranicTooltip.PlacementTarget = element;
                QuranicTooltip.IsOpen = true;
                _currentQuranicSuggestion = s; // Store for replacement
                Console.WriteLine($"[Overlay] Quranic tooltip opened for: {s.id} with {verses?.Count ?? 0} verses");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] Error showing Quranic tooltip: {ex.Message}");
                Console.WriteLine($"[Overlay] Stack trace: {ex.StackTrace}");
            }
        }

        private string BuildReferenceText(QuranicVerseData verseData)
        {
            // Return chapter name and reference in Arabic digits
            if (!string.IsNullOrEmpty(verseData.Chapter) && !string.IsNullOrEmpty(verseData.Reference))
            {
                return $"{verseData.Chapter} {ToArabicDigits(verseData.Reference)}";
            }
            // Fallback to reference if chapter is not available
            if (!string.IsNullOrEmpty(verseData.Reference))
            {
                return ToArabicDigits(verseData.Reference);
            }
            // Fallback to verse number if reference is not available
            if (verseData.Verse > 0)
            {
                return ToArabicDigits(verseData.Verse.ToString());
            }
            return "";
        }

        private void QuranicVerseItem_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            try
            {
                var border = sender as Border;
                if (border == null) return;

                // Get the data context (the verse data)
                var dataContext = border.DataContext;
                if (dataContext == null) return;

                // Extract matched text and reference from anonymous type using reflection
                string? matchedText = null;
                string? reference = null;

                var props = dataContext.GetType().GetProperties();
                foreach (var prop in props)
                {
                    if (prop.Name == "MatchedText")
                        matchedText = prop.GetValue(dataContext)?.ToString();
                    if (prop.Name == "Reference")
                        reference = prop.GetValue(dataContext)?.ToString();
                }

                if (string.IsNullOrEmpty(matchedText))
                {
                    Console.WriteLine("[Overlay] Could not extract MatchedText from data context");
                    return;
                }

                // Find the verse in our stored data
                QuranicVerseData? foundVerse = null;
                foreach (var verseList in _quranicVerseData.Values)
                {
                    foundVerse = verseList.FirstOrDefault(v => v.MatchedText == matchedText);
                    if (foundVerse != null)
                        break;
                }

                if (foundVerse == null)
                {
                    Console.WriteLine($"[Overlay] Could not find verse with MatchedText: '{matchedText}'");
                    return;
                }

                _selectedVerse = foundVerse;
                Console.WriteLine($"[Overlay] Selected verse: {foundVerse.MatchedText} ({foundVerse.Reference})");

                // Update UI to show selection
                QuranicReferenceText.Text = $"Selected: {reference}";
                QuranicReferenceText.Visibility = System.Windows.Visibility.Visible;

                // Highlight the selected item
                HighlightSelectedVerse(border);

                // Replace the text
                ReplaceQuranicText();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] Error selecting verse: {ex.Message}");
                Console.WriteLine($"[Overlay] Stack trace: {ex.StackTrace}");
            }
        }

        private void HighlightSelectedVerse(Border selectedBorder)
        {
            // Reset all borders by finding them in the visual tree
            for (int i = 0; i < QuranicVersesList.Items.Count; i++)
            {
                var container = QuranicVersesList.ItemContainerGenerator.ContainerFromIndex(i);
                if (container != null)
                {
                    var border = FindVisualChild<Border>(container);
                    if (border != null && border != selectedBorder)
                    {
                        border.Background = new SolidColorBrush(Color.FromRgb(245, 245, 245));
                        border.BorderBrush = new SolidColorBrush(Color.FromRgb(224, 224, 224));
                    }
                }
            }

            // Highlight selected
            selectedBorder.Background = new SolidColorBrush(Color.FromRgb(232, 245, 233));
            selectedBorder.BorderBrush = new SolidColorBrush(Color.FromRgb(76, 175, 80));
        }

        private static T? FindVisualChild<T>(DependencyObject parent) where T : DependencyObject
        {
            for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(parent, i);
                if (child is T result)
                    return result;
                var childOfChild = FindVisualChild<T>(child);
                if (childOfChild != null)
                    return childOfChild;
            }
            return null;
        }

        private void ReplaceQuranicText()
        {
            if (_currentQuranicSuggestion == null || _selectedVerse == null)
            {
                Console.WriteLine("[Overlay] Cannot replace: missing suggestion or selected verse");
                return;
            }

            try
            {
                Console.WriteLine($"[Overlay] Replacing Quranic verse: ID={_currentQuranicSuggestion.id}");
                Console.WriteLine($"[Overlay] Original: '{_currentQuranicSuggestion.OriginalText}'");
                Console.WriteLine($"[Overlay] MatchedText: '{_selectedVerse.MatchedText}'");
                Console.WriteLine($"[Overlay] Reference: '{_selectedVerse.Reference}'");

                // Format replacement text: ﴿ {matchedText} ﴾ {arabicDigits(reference)}:Chapter if reference exists, otherwise just matchedText
                string replacementText = _selectedVerse.MatchedText;
                if (!string.IsNullOrEmpty(_selectedVerse.Reference))
                {
                    string arabicReference = ToArabicDigits(_selectedVerse.Reference);
                    replacementText = $"﴿ {_selectedVerse.MatchedText} ﴾ {arabicReference}:{_selectedVerse.Chapter}";
                }

                Console.WriteLine($"[Overlay] Formatted replacement: '{replacementText}'");

                // Use the existing SendQuranicReplacementRequest method which has the correct pipe names and format
                _ = Task.Run(async () => await SendQuranicReplacementRequest(_currentQuranicSuggestion.id, replacementText));

                // Close tooltip after replacement
                QuranicTooltip.IsOpen = false;
                _currentQuranicSuggestion = null;
                _selectedVerse = null;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] Error replacing text: {ex.Message}");
                Console.WriteLine($"[Overlay] Stack trace: {ex.StackTrace}");
            }
        }

        private void ShowErrorTooltip(string message, double x, double y)
        {
            try
            {
                ErrorText.Text = message;

                // Position tooltip near the selection button
                // Use PlacementTarget with a dummy element or use absolute positioning
                if (App.SelectionBtn != null && App.SelectionBtn.IsVisible)
                {
                    // Position relative to selection button
                    ErrorTooltip.PlacementTarget = App.SelectionBtn;
                    ErrorTooltip.Placement = System.Windows.Controls.Primitives.PlacementMode.Top;
                    ErrorTooltip.VerticalOffset = -10; // Above the button
                }
                else
                {
                    // Fallback: use absolute positioning
                    ErrorTooltip.PlacementTarget = null;
                    ErrorTooltip.Placement = System.Windows.Controls.Primitives.PlacementMode.Absolute;
                    ErrorTooltip.HorizontalOffset = x;
                    ErrorTooltip.VerticalOffset = y - 60; // Above the button
                }

                ErrorTooltip.IsOpen = true;
                Console.WriteLine($"[Overlay] Showing error tooltip: {message}");

                // Hide after 2.5 seconds
                var timer = new System.Windows.Threading.DispatcherTimer();
                timer.Interval = TimeSpan.FromSeconds(2.5);
                timer.Tick += (s, e) =>
                {
                    ErrorTooltip.IsOpen = false;
                    timer.Stop();
                    Console.WriteLine("[Overlay] Error tooltip hidden");
                };
                timer.Start();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] Error showing error tooltip: {ex.Message}");
            }
        }

        private void ClearAllSuggestions()
        {
            try
            {
                int count = OverlayCanvas.Children.Count;
                OverlayCanvas.Children.Clear();
                _currentSuggestion = null;
                SuggestionPopup.IsOpen = false;
                ErrorTooltip.IsOpen = false;
                QuranicTooltip.IsOpen = false;

                // Also clear the sidebar suggestions
                App.Sidebar?.UpdateSuggestions(new List<SuggestionVisual>());
                App.Sidebar?.Hide();

                // Show floating button with count 0
                App.FloatingBtn?.UpdateCount(0);

                // Hide selection button
                App.SelectionBtn?.HideButton();

                Console.WriteLine($"[Overlay] Cleared {count} suggestions from canvas and sidebar");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] Error clearing suggestions: {ex.Message}");
            }
        }

        private void QuranicText_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            try
            {
                if (_currentQuranicSuggestion == null)
                {
                    Console.WriteLine("[Overlay] No current Quranic suggestion to replace");
                    return;
                }

                // Try to find verses by matching the original text
                string inputText = _currentQuranicSuggestion.OriginalText ?? "";
                List<QuranicVerseData>? verses = null;

                // First try exact match with input text
                if (!string.IsNullOrEmpty(inputText) && _quranicVerseData.TryGetValue(inputText, out verses))
                {
                    Console.WriteLine($"[Overlay] Found {verses.Count} verses for input text: '{inputText}'");
                }
                else
                {
                    // Try to find by any matching input_matched_text
                    foreach (var kvp in _quranicVerseData)
                    {
                        if (kvp.Value.Any(v => v.InputMatchedText == inputText || v.MatchedText.Contains(inputText)))
                        {
                            verses = kvp.Value;
                            Console.WriteLine($"[Overlay] Found {verses.Count} verses by matching input text");
                            break;
                        }
                    }
                }

                if (verses != null && verses.Count > 0)
                {
                    // Use the first verse (highest similarity score) or selected verse if available
                    var verseToUse = _selectedVerse ?? verses[0];

                    Console.WriteLine($"[Overlay] Replacing Quranic verse text with diacritized version");
                    Console.WriteLine($"[Overlay] Original: '{_currentQuranicSuggestion.OriginalText}'");
                    Console.WriteLine($"[Overlay] MatchedText: '{verseToUse.MatchedText}'");
                    Console.WriteLine($"[Overlay] Reference: '{verseToUse.Reference}'");

                    // Format replacement text: ﴿ {matchedText} ﴾ {arabicDigits(reference)} if reference exists, otherwise just matchedText
                    string replacementText = verseToUse.MatchedText;
                    if (!string.IsNullOrEmpty(verseToUse.Reference))
                    {
                        string arabicReference = ToArabicDigits(verseToUse.Reference);
                        replacementText = $"﴿ {verseToUse.MatchedText} ﴾ {arabicReference}:{verseToUse.Chapter}";
                    }

                    Console.WriteLine($"[Overlay] Formatted replacement: '{replacementText}'");

                    // Send replacement request to the appropriate service
                    _ = Task.Run(async () => await SendQuranicReplacementRequest(_currentQuranicSuggestion.id, replacementText));

                    // Close the tooltip
                    QuranicTooltip.IsOpen = false;
                    _currentQuranicSuggestion = null;
                    _selectedVerse = null;
                }
                else
                {
                    Console.WriteLine($"[Overlay] Verse data not found for input: '{inputText}'");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] Error replacing Quranic text: {ex.Message}");
                Console.WriteLine($"[Overlay] Stack trace: {ex.StackTrace}");
            }
        }

        private string ToArabicDigits(string text)
        {
            if (string.IsNullOrEmpty(text))
                return text;

            // Convert Western digits (0-9) to Arabic-Indic digits (٠-٩)
            return text.Replace('0', '٠')
                       .Replace('1', '١')
                       .Replace('2', '٢')
                       .Replace('3', '٣')
                       .Replace('4', '٤')
                       .Replace('5', '٥')
                       .Replace('6', '٦')
                       .Replace('7', '٧')
                       .Replace('8', '٨')
                       .Replace('9', '٩');
        }

        private async Task SendQuranicReplacementRequest(string suggestionId, string matchedText)
        {
            try
            {
                // Determine the appropriate pipe based on current service
                string pipeName = App.CurrentService switch
                {
                    "Slack" => "SlackOverlayQuranicReplacePipe",
                    "Notepad" => "NotepadOverlayQuranicReplacePipe",
                    _ => "WordOverlayQuranicReplacePipe"
                };

                Console.WriteLine($"[Overlay] Sending Quranic replacement request to {App.CurrentService} via {pipeName}");

                using (var client = new System.IO.Pipes.NamedPipeClientStream(".", pipeName, System.IO.Pipes.PipeDirection.Out))
                {
                    await client.ConnectAsync(5000);
                    using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                    {
                        // Send JSON with suggestion ID and matched text
                        var request = new
                        {
                            suggestionId = suggestionId,
                            matchedText = matchedText
                        };
                        var json = System.Text.Json.JsonSerializer.Serialize(request);
                        await writer.WriteLineAsync(json);
                        Console.WriteLine($"[Overlay] ✓ Sent Quranic replacement request: {suggestionId}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Overlay] Error sending Quranic replacement request: {ex.Message}");
            }
        }

    }

    public class SuggestionVisual
    {
        public string type { get; set; }
        public string suggestion { get; set; }
        public Rect Rect { get; set; }
        public string OriginalText { get; set; }
        public string id { get; set; }
        public int from { get; set; }
        public int to { get; set; }
    }

    public class QuranicVerseData
    {
        public string MatchedText { get; set; } = "";
        public string Chapter { get; set; } = "";
        public string ChapterEnglish { get; set; } = "";
        public int Verse { get; set; }
        public string Reference { get; set; } = "";
        public string InputMatchedText { get; set; } = ""; // The original input text that matched
        public double SimilarityScore { get; set; } = 0.0; // Similarity score for sorting
        public bool IsComplete { get; set; } = false; // Whether the match is complete
    }
}
