using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;

namespace WordOverlayProofreader.Overlay
{
    /// <summary>
    /// Interaction logic for App.xaml
    /// </summary>
    public partial class App : Application
    {
        public static SuggestionsSidebar Sidebar { get; private set; }
        public static FloatingButton FloatingBtn { get; private set; }
        public static SelectionButton SelectionBtn { get; private set; }
        public static OverlayWindow OverlayWindowInstance { get; set; }
        public static string CurrentService { get; set; } = "Word"; // Track which service sent current suggestions

        private static DateTime _lastButtonClickTime = DateTime.MinValue;
        private static readonly TimeSpan _buttonClickCooldown = TimeSpan.FromSeconds(2); // 2 second cooldown
        private static (double x, double y)? _lastProcessedSelection = null; // Track the last selection position we processed

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        public static bool IsButtonClickCooldownActive()
        {
            return (DateTime.Now - _lastButtonClickTime) < _buttonClickCooldown;
        }

        public static void SetButtonClickTime()
        {
            _lastButtonClickTime = DateTime.Now;
        }

        public static void SetProcessedSelection(double x, double y)
        {
            _lastProcessedSelection = (x, y);
            Console.WriteLine($"[App] Marked selection at ({x}, {y}) as processed");
        }

        public static bool IsSelectionProcessed(double x, double y)
        {
            if (!_lastProcessedSelection.HasValue)
                return false;

            // Check if the position is the same (within 5 pixels tolerance for rounding)
            var (lastX, lastY) = _lastProcessedSelection.Value;
            double tolerance = 5.0;
            bool isSame = Math.Abs(x - lastX) < tolerance && Math.Abs(y - lastY) < tolerance;

            if (isSame)
            {
                Console.WriteLine($"[App] Selection at ({x}, {y}) already processed, ignoring");
            }

            return isSame;
        }

        public static void ClearProcessedSelection()
        {
            _lastProcessedSelection = null;
            Console.WriteLine("[App] Cleared processed selection");
        }

        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);

            // Allocate console for debugging
            AllocConsole();

            // Configure console to support UTF-8 encoding for Arabic text
            try
            {
                Console.OutputEncoding = System.Text.Encoding.UTF8;
                // Set console code page to UTF-8 (65001)
                SetConsoleOutputCP(65001);
                Console.WriteLine("[App] Console encoding set to UTF-8");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[App] Warning: Could not set console encoding: {ex.Message}");
            }

            Console.WriteLine("========================================");
            Console.WriteLine("  Overlay Application Starting v1.0.1");
            Console.WriteLine("========================================");
            Console.WriteLine($"Started at: {DateTime.Now}");
            Console.WriteLine("This window should stay open...");
            Console.WriteLine();

            // Handle unhandled exceptions
            AppDomain.CurrentDomain.UnhandledException += (s, args) =>
            {
                Console.WriteLine($"[FATAL ERROR] {args.ExceptionObject}");
            };

            DispatcherUnhandledException += (s, args) =>
            {
                Console.WriteLine($"[UI ERROR] {args.Exception}");
                args.Handled = true;
            };

            // Create floating button (minimized state)
            Console.WriteLine("[App] Creating FloatingButton...");
            FloatingBtn = new FloatingButton();
            FloatingBtn.ButtonClicked += FloatingBtn_Clicked;
            FloatingBtn.UpdateCount(0); // Start with count 0 (always visible)
            Console.WriteLine("[App] FloatingButton created");

            // Create the suggestions sidebar (expanded state)
            Console.WriteLine("[App] Creating SuggestionsSidebar...");
            Sidebar = new SuggestionsSidebar();
            Sidebar.SuggestionAccepted += Sidebar_SuggestionAccepted;
            Sidebar.SuggestionsAccepted += Sidebar_SuggestionsAccepted; // For Apply All
            Sidebar.SuggestionDismissed += Sidebar_SuggestionDismissed;
            Sidebar.ApplyDiacriticsRequested += Sidebar_ApplyDiacriticsRequested;
            Sidebar.CloseRequested += Sidebar_CloseRequested; // For collapsing back to floating button
            Sidebar.Hide(); // Start hidden until we have suggestions
            Console.WriteLine("[App] SuggestionsSidebar created");

            // Create selection button
            Console.WriteLine("[App] Creating SelectionButton...");
            SelectionBtn = new SelectionButton();
            SelectionBtn.ButtonClicked += SelectionBtn_ButtonClicked;
            SelectionBtn.Hide(); // Start hidden
            Console.WriteLine("[App] SelectionButton created");
        }

        private void FloatingBtn_Clicked(object sender, EventArgs e)
        {
            Console.WriteLine("[App] Floating button clicked - opening sidebar");
            FloatingBtn.Hide();
            Sidebar.Show();
        }

        private void Sidebar_CloseRequested(object sender, EventArgs e)
        {
            Console.WriteLine("[App] Sidebar close requested - collapsing to floating button");
            Sidebar.Hide();
            // Always show floating button when sidebar is closed
            FloatingBtn?.Show();
        }

        private void Sidebar_SuggestionAccepted(object sender, string suggestionId)
        {
            Console.WriteLine($"[App] ========================================");
            Console.WriteLine($"[App] ACCEPT BUTTON CLICKED!");
            Console.WriteLine($"[App] Suggestion ID: {suggestionId}");
            Console.WriteLine($"[App] Current Service: {CurrentService}");
            Console.WriteLine($"[App] ========================================");

            // Immediately remove the squiggle from the canvas (same as tooltip acceptance)
            OverlayWindowInstance?.RemoveSquiggleById(suggestionId);

            // Send acceptance to the appropriate service (Word, Slack, or Notepad)
            string acceptPipeName = CurrentService switch
            {
                "Slack" => "SlackOverlayAcceptPipe",
                "Notepad" => "NotepadOverlayAcceptPipe",
                _ => "WordOverlayAcceptPipe"
            };

            Task.Run(async () =>
            {
                try
                {
                    Console.WriteLine($"[App] Connecting to acceptance pipe ({CurrentService})...");
                    using (var client = new System.IO.Pipes.NamedPipeClientStream(".", acceptPipeName, System.IO.Pipes.PipeDirection.Out))
                    {
                        await client.ConnectAsync(5000);
                        Console.WriteLine($"[App] Connected to acceptance pipe ({CurrentService})!");
                        using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                        {
                            await writer.WriteLineAsync(suggestionId);
                            Console.WriteLine($"[App] ✓ Sent acceptance to {CurrentService}: {suggestionId}");
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[App] ERROR sending acceptance: {ex.Message}");
                    Console.WriteLine($"[App] Stack trace: {ex.StackTrace}");
                }
            });
        }

        private void Sidebar_SuggestionsAccepted(object sender, List<string> suggestionIds)
        {
            Console.WriteLine($"[App] ========================================");
            Console.WriteLine($"[App] APPLY ALL BUTTON CLICKED!");
            Console.WriteLine($"[App] Suggestion IDs: {string.Join(", ", suggestionIds)}");
            Console.WriteLine($"[App] Current Service: {CurrentService}");
            Console.WriteLine($"[App] ========================================");

            // Immediately remove all squiggles from the canvas (same as tooltip acceptance)
            foreach (string suggestionId in suggestionIds)
            {
                OverlayWindowInstance?.RemoveSquiggleById(suggestionId);
            }

            // Send all acceptances to the appropriate service (Word, Slack, or Notepad)
            string acceptPipeName = CurrentService switch
            {
                "Slack" => "SlackOverlayAcceptPipe",
                "Notepad" => "NotepadOverlayAcceptPipe",
                _ => "WordOverlayAcceptPipe"
            };

            Task.Run(async () =>
            {
                try
                {
                    Console.WriteLine($"[App] Connecting to acceptance pipe ({CurrentService}) for Apply All...");
                    using (var client = new System.IO.Pipes.NamedPipeClientStream(".", acceptPipeName, System.IO.Pipes.PipeDirection.Out))
                    {
                        await client.ConnectAsync(5000);
                        Console.WriteLine($"[App] Connected to acceptance pipe ({CurrentService})!");
                        using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                        {
                            // Send all IDs separated by newlines
                            string allIds = string.Join("\n", suggestionIds);
                            await writer.WriteLineAsync(allIds);
                            Console.WriteLine($"[App] ✓ Sent {suggestionIds.Count} acceptances to {CurrentService}");
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[App] ERROR sending acceptances: {ex.Message}");
                    Console.WriteLine($"[App] Stack trace: {ex.StackTrace}");
                }
            });
        }

        private void Sidebar_SuggestionDismissed(object sender, string suggestionId)
        {
            Console.WriteLine($"[App] Suggestion dismissed: {suggestionId}");
            Console.WriteLine($"[App] Current Service: {CurrentService}");

            // Send dismissal to the appropriate service (Word, Slack, or Notepad)
            string dismissPipeName = CurrentService switch
            {
                "Slack" => "SlackOverlayDismissPipe",
                "Notepad" => "NotepadOverlayDismissPipe",
                _ => "WordOverlayDismissPipe"
            };

            Task.Run(async () =>
            {
                try
                {
                    Console.WriteLine($"[App] Connecting to dismissal pipe ({CurrentService})...");
                    using (var client = new System.IO.Pipes.NamedPipeClientStream(".", dismissPipeName, System.IO.Pipes.PipeDirection.Out))
                    {
                        await client.ConnectAsync(5000);
                        Console.WriteLine($"[App] Connected to dismissal pipe ({CurrentService})!");
                        using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                        {
                            await writer.WriteLineAsync(suggestionId);
                            Console.WriteLine($"[App] ✓ Sent dismissal to {CurrentService}: {suggestionId}");
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[App] ERROR sending dismissal: {ex.Message}");
                    Console.WriteLine($"[App] Stack trace: {ex.StackTrace}");
                }
            });
        }

        private void Sidebar_ApplyDiacriticsRequested(object sender, EventArgs e)
        {
            Console.WriteLine($"[App] ========================================");
            Console.WriteLine($"[App] APPLY DIACRITICS BUTTON CLICKED!");
            Console.WriteLine($"[App] Current Service: {CurrentService}");
            Console.WriteLine($"[App] ========================================");

            // Show loader when diacritics application starts
            FloatingBtn?.ShowLoader();

            // Send diacritics request to the appropriate service (Word, Slack, or Notepad)
            string diacriticsPipeName = CurrentService switch
            {
                "Slack" => "SlackOverlayDiacriticsPipe",
                "Notepad" => "NotepadOverlayDiacriticsPipe",
                _ => "WordOverlayDiacriticsPipe"
            };

            Task.Run(async () =>
            {
                try
                {
                    Console.WriteLine($"[App] Connecting to diacritics pipe ({CurrentService})...");
                    using (var client = new System.IO.Pipes.NamedPipeClientStream(".", diacriticsPipeName, System.IO.Pipes.PipeDirection.Out))
                    {
                        await client.ConnectAsync(5000);
                        Console.WriteLine($"[App] Connected to diacritics pipe ({CurrentService})!");
                        using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                        {
                            await writer.WriteLineAsync("APPLY_DIACRITICS");
                            Console.WriteLine($"[App] ✓ Sent diacritics request to {CurrentService}");
                        }
                    }

                    // Reset button after a delay (diacritics processing typically takes 2-5 seconds)
                    // The actual completion is handled by HideLoader, but we add a timeout as backup
                    await Task.Delay(3000);
                    Dispatcher.Invoke(() =>
                    {
                        Sidebar?.ResetDiacriticsButton();
                        FloatingBtn?.HideLoader();
                    });
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[App] ERROR sending diacritics request: {ex.Message}");
                    Console.WriteLine($"[App] Stack trace: {ex.StackTrace}");

                    // Reset button on error
                    Dispatcher.Invoke(() =>
                    {
                        Sidebar?.ResetDiacriticsButton();
                        FloatingBtn?.HideLoader();
                    });
                }
            });
        }

        private static (double x, double y)? _currentSelectionPosition = null; // Track current selection position

        public static void SetCurrentSelectionPosition(double x, double y)
        {
            if (x == 0 && y == 0)
            {
                _currentSelectionPosition = null;
            }
            else
            {
                _currentSelectionPosition = (x, y);
            }
        }

        private void SelectionBtn_ButtonClicked(object sender, EventArgs e)
        {
            Console.WriteLine($"[App] Selection button clicked - detecting Quranic verse");
            Console.WriteLine($"[App] Current Service: {CurrentService}");

            // Show loader when Quranic verse detection starts
            FloatingBtn?.ShowLoader();

            // Store the original foreground window to restore focus later
            IntPtr originalForegroundWindow = GetForegroundWindow();

            // Mark the current selection as processed (if we have it)
            if (_currentSelectionPosition.HasValue)
            {
                var (x, y) = _currentSelectionPosition.Value;
                SetProcessedSelection(x, y);
            }

            // Set cooldown to prevent button from reappearing immediately
            SetButtonClickTime();

            // Hide the button immediately to prevent blinking
            SelectionBtn?.HideButton();

            // Send Quranic verse detection request to the appropriate service
            string quranicPipeName = CurrentService switch
            {
                "Slack" => "SlackOverlayQuranicRequestPipe",
                "Notepad" => "NotepadOverlayQuranicRequestPipe",
                _ => "WordOverlayQuranicRequestPipe"
            };

            Task.Run(async () =>
            {
                try
                {
                    Console.WriteLine($"[App] Connecting to Quranic verse pipe ({CurrentService})...");
                    using (var client = new System.IO.Pipes.NamedPipeClientStream(".", quranicPipeName, System.IO.Pipes.PipeDirection.Out))
                    {
                        await client.ConnectAsync(5000);
                        Console.WriteLine($"[App] Connected to Quranic verse pipe ({CurrentService})!");
                        using (var writer = new System.IO.StreamWriter(client) { AutoFlush = true })
                        {
                            await writer.WriteLineAsync("DETECT_QURANIC_VERSE");
                            Console.WriteLine($"[App] ✓ Sent Quranic verse detection request to {CurrentService}");
                        }
                    }

                    // Restore focus to the original application after a short delay
                    await Task.Delay(100);
                    if (originalForegroundWindow != IntPtr.Zero)
                    {
                        SetForegroundWindow(originalForegroundWindow);
                        Console.WriteLine($"[App] Restored focus to original window");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[App] ERROR sending Quranic verse request: {ex.Message}");
                    Console.WriteLine($"[App] Stack trace: {ex.StackTrace}");

                    // Try to restore focus even on error
                    if (originalForegroundWindow != IntPtr.Zero)
                    {
                        SetForegroundWindow(originalForegroundWindow);
                    }
                }
            });
        }

        [System.Runtime.InteropServices.DllImport("kernel32.dll")]
        private static extern bool AllocConsole();

        [System.Runtime.InteropServices.DllImport("kernel32.dll")]
        private static extern bool SetConsoleOutputCP(uint wCodePageID);
    }
}
