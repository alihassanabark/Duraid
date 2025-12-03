using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Forms;
using AutomationCondition = System.Windows.Automation.Condition;

namespace SlackOverlayProofreader.Addin
{
    /// <summary>
    /// Extracts text from Slack desktop application using UI Automation
    /// </summary>
    public class SlackTextExtractor
    {
        private AutomationElement? _slackWindow;
        private AutomationElement? _composerElement;

        // P/Invoke for checking foreground window
        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        /// <summary>
        /// Checks if Slack is currently active/running
        /// </summary>
        public bool IsSlackActive()
        {
            try
            {
                // Find Slack window
                _slackWindow = FindSlackWindow();
                return _slackWindow != null;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackTextExtractor] Error checking if Slack is active: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Checks if Slack is currently in the foreground
        /// </summary>
        public bool IsSlackForeground()
        {
            try
            {
                IntPtr hWnd = GetForegroundWindow();
                if (hWnd == IntPtr.Zero)
                    return false;

                uint processId;
                GetWindowThreadProcessId(hWnd, out processId);

                Process[] slackProcesses = Process.GetProcessesByName("Slack");
                if (slackProcesses.Length == 0)
                    slackProcesses = Process.GetProcessesByName("slack");

                foreach (var process in slackProcesses)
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
                Console.WriteLine($"[SlackTextExtractor] Error checking if Slack is foreground: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Gets the selected text and its coordinates from the Slack message composer
        /// </summary>
        public (bool hasSelection, double x, double y)? GetSelectionInfo()
        {
            try
            {
                _slackWindow = FindSlackWindow();
                if (_slackWindow == null)
                    return null;

                _composerElement = FindComposerElement(_slackWindow);
                if (_composerElement == null)
                    return null;

                // Try TextPattern to get selection
                if (_composerElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPattern))
                {
                    var tp = (TextPattern)textPattern;
                    var selectedRanges = tp.GetSelection();
                    
                    if (selectedRanges != null && selectedRanges.Length > 0)
                    {
                        var selectedRange = selectedRanges[0];
                        
                        // Get the selected text to verify it's not empty
                        string selectedText = selectedRange.GetText(-1);
                        
                        // Check if there's actual selected text (not just cursor position)
                        if (!string.IsNullOrEmpty(selectedText) && selectedText.Trim().Length > 0)
                        {
                            // Get coordinates
                            var rects = selectedRange.GetBoundingRectangles();
                            if (rects != null && rects.Length > 0)
                            {
                                var rect = rects[0];
                                
                                // Verify the selection has meaningful width (not just a cursor)
                                if (rect.Width > 2) // At least 2 pixels wide
                                {
                                    double x = rect.Left + (rect.Width / 2);
                                    double y = rect.Top;
                                    Console.WriteLine($"[SlackTextExtractor] Selection detected: '{selectedText}' ({rect.Width}x{rect.Height})");
                                    return (true, x, y);
                                }
                            }
                        }
                    }
                }
                
                return (false, 0, 0);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackTextExtractor] Error getting selection info: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Gets the text from the Slack message composer
        /// </summary>
        public string? GetComposerText()
        {
            try
            {
                _slackWindow = FindSlackWindow();
                if (_slackWindow == null)
                {
                    Console.WriteLine("[SlackTextExtractor] Slack window not found");
                    return null;
                }

                // Find the composer element (text input field)
                _composerElement = FindComposerElement(_slackWindow);
                if (_composerElement == null)
                {
                    Console.WriteLine("[SlackTextExtractor] Composer element not found");
                    return null;
                }

                // Get text using ValuePattern
                if (_composerElement.TryGetCurrentPattern(ValuePattern.Pattern, out object? pattern))
                {
                    var valuePattern = (ValuePattern)pattern;
                    string text = valuePattern.Current.Value ?? "";
                    Console.WriteLine($"[SlackTextExtractor] Extracted text: {text.Length} characters");
                    return text;
                }

                // Fallback: Try TextPattern
                if (_composerElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPattern))
                {
                    var tp = (TextPattern)textPattern;
                    string text = tp.DocumentRange.GetText(-1);
                    Console.WriteLine($"[SlackTextExtractor] Extracted text via TextPattern: {text.Length} characters");
                    return text;
                }

                Console.WriteLine("[SlackTextExtractor] Could not get text from composer");
                return null;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackTextExtractor] Error getting composer text: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Gets the selected text from the Slack composer
        /// </summary>
        public string? GetSelectedText()
        {
            try
            {
                _slackWindow = FindSlackWindow();
                if (_slackWindow == null)
                    return null;

                _composerElement = FindComposerElement(_slackWindow);
                if (_composerElement == null)
                    return null;

                // Try TextPattern to get selection
                if (_composerElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPattern))
                {
                    var tp = (TextPattern)textPattern;
                    var selectedRanges = tp.GetSelection();
                    
                    if (selectedRanges != null && selectedRanges.Length > 0)
                    {
                        var selectedRange = selectedRanges[0];
                        string selectedText = selectedRange.GetText(-1);
                        
                        if (!string.IsNullOrEmpty(selectedText) && selectedText.Trim().Length > 0)
                        {
                            return selectedText;
                        }
                    }
                }
                
                return null;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackTextExtractor] Error getting selected text: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Gets the AutomationElement for the composer (for advanced use cases)
        /// </summary>
        public AutomationElement? GetComposerAutomationElement()
        {
            try
            {
                if (_composerElement == null)
                {
                    _slackWindow = FindSlackWindow();
                    if (_slackWindow == null)
                        return null;
                    _composerElement = FindComposerElement(_slackWindow);
                }
                return _composerElement;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackTextExtractor] Error getting composer element: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Gets the screen rectangle of the composer element
        /// </summary>
        public Rect? GetComposerRect()
        {
            try
            {
                if (_composerElement == null)
                {
                    _slackWindow = FindSlackWindow();
                    if (_slackWindow == null)
                        return null;
                    _composerElement = FindComposerElement(_slackWindow);
                }

                if (_composerElement == null)
                    return null;

                var boundingRect = _composerElement.Current.BoundingRectangle;
                if (boundingRect.IsEmpty)
                    return null;

                return new Rect(boundingRect.Left, boundingRect.Top, boundingRect.Width, boundingRect.Height);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackTextExtractor] Error getting composer rect: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Replaces text in the composer at the specified range
        /// </summary>
        public void ReplaceTextInComposer(int from, int to, string replacement)
        {
            try
            {
                if (_composerElement == null)
                {
                    _slackWindow = FindSlackWindow();
                    if (_slackWindow == null)
                        return;
                    _composerElement = FindComposerElement(_slackWindow);
                }

                if (_composerElement == null)
                    return;

                // Focus the element first
                if (_composerElement.TryGetCurrentPattern(InvokePattern.Pattern, out object? invokePattern))
                {
                    ((InvokePattern)invokePattern).Invoke();
                }

                // Use ValuePattern to set text
                if (_composerElement.TryGetCurrentPattern(ValuePattern.Pattern, out object? valuePattern))
                {
                    var vp = (ValuePattern)valuePattern;
                    string currentText = vp.Current.Value ?? "";

                    // Replace the range
                    string newText = currentText.Substring(0, from) + replacement + currentText.Substring(to);
                    vp.SetValue(newText);

                    Console.WriteLine($"[SlackTextExtractor] Replaced text: '{currentText.Substring(from, to - from)}' -> '{replacement}'");
                }
                else if (_composerElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPattern))
                {
                    // Use TextPattern for text editing (simplified approach)
                    var tp = (TextPattern)textPattern;
                    var range = tp.DocumentRange;
                    
                    // Get current text
                    string currentText = range.GetText(-1);
                    string newText = currentText.Substring(0, from) + replacement + currentText.Substring(to);
                    
                    // Use SendKeys as fallback method
                    // Focus the element first
                    _composerElement.SetFocus();
                    System.Threading.Thread.Sleep(100);
                    
                    // Select all and replace
                    SendKeys.SendWait("^a"); // Select all
                    System.Threading.Thread.Sleep(50);
                    SendKeys.SendWait(newText);
                    
                    Console.WriteLine($"[SlackTextExtractor] Replaced text via SendKeys: '{currentText.Substring(from, to - from)}' -> '{replacement}'");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackTextExtractor] Error replacing text: {ex.Message}");
                Console.WriteLine($"[SlackTextExtractor] Stack trace: {ex.StackTrace}");
            }
        }

        /// <summary>
        /// Replaces all text in the composer with new text
        /// </summary>
        public void ReplaceAllTextInComposer(string newText)
        {
            try
            {
                _slackWindow = FindSlackWindow();
                if (_slackWindow == null)
                    return;

                _composerElement = FindComposerElement(_slackWindow);
                if (_composerElement == null)
                    return;

                // Focus the element first
                if (_composerElement.TryGetCurrentPattern(InvokePattern.Pattern, out object? invokePattern))
                {
                    ((InvokePattern)invokePattern).Invoke();
                }

                // Use ValuePattern to set text
                if (_composerElement.TryGetCurrentPattern(ValuePattern.Pattern, out object? valuePattern))
                {
                    var vp = (ValuePattern)valuePattern;
                    vp.SetValue(newText);
                    Console.WriteLine($"[SlackTextExtractor] Replaced all text ({newText.Length} characters)");
                }
                else if (_composerElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPattern))
                {
                    // Use SendKeys as fallback method
                    _composerElement.SetFocus();
                    System.Threading.Thread.Sleep(100);
                    
                    // Select all and replace
                    SendKeys.SendWait("^a"); // Select all
                    System.Threading.Thread.Sleep(50);
                    SendKeys.SendWait(newText);
                    
                    Console.WriteLine($"[SlackTextExtractor] Replaced all text via SendKeys ({newText.Length} characters)");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackTextExtractor] Error replacing all text: {ex.Message}");
                Console.WriteLine($"[SlackTextExtractor] Stack trace: {ex.StackTrace}");
            }
        }

        private AutomationElement? FindSlackWindow()
        {
            try
            {
                // Find Slack process - try both cases for Windows 10/11 compatibility
                Process[] slackProcesses = Process.GetProcessesByName("Slack");
                if (slackProcesses.Length == 0)
                {
                    // Try alternative process names (Windows 10 uses lowercase)
                    slackProcesses = Process.GetProcessesByName("slack");
                    if (slackProcesses.Length == 0)
                    {
                        Console.WriteLine("[SlackTextExtractor] No Slack process found");
                        return null;
                    }
                }

                Console.WriteLine($"[SlackTextExtractor] Found {slackProcesses.Length} Slack process(es)");

                // Find the main window - improved for Windows 10
                foreach (var process in slackProcesses)
                {
                    try
                    {
                        // Method 1: Try MainWindowHandle (works on Windows 11, may fail on Windows 10)
                        if (process.MainWindowHandle != IntPtr.Zero)
                        {
                            AutomationElement window = AutomationElement.FromHandle(process.MainWindowHandle);
                            if (window != null)
                            {
                                // Don't require window name to be non-empty (Windows 10 compatibility)
                                Console.WriteLine($"[SlackTextExtractor] Found Slack window via MainWindowHandle: '{window.Current.Name ?? "unnamed"}' (Process: {process.ProcessName}, ID: {process.Id})");
                                return window;
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[SlackTextExtractor] Error with MainWindowHandle for process {process.Id}: {ex.Message}");
                    }
                }

                // Method 2: Fallback - Search by ProcessId (more reliable on Windows 10)
                AutomationElement root = AutomationElement.RootElement;
                foreach (var process in slackProcesses)
                {
                    try
                    {
                        AutomationCondition condition = new PropertyCondition(AutomationElement.ProcessIdProperty, process.Id);
                        AutomationElementCollection windows = root.FindAll(TreeScope.Children, condition);

                        foreach (AutomationElement window in windows)
                        {
                            if (window.Current.ControlType == ControlType.Window)
                            {
                                // Verify it's a visible window (Windows 10 compatibility)
                                bool isVisible = false;
                                try
                                {
                                    if (window.TryGetCurrentPattern(WindowPattern.Pattern, out object? patternObj) && patternObj != null)
                                    {
                                        var windowPattern = (WindowPattern)patternObj;
                                        isVisible = windowPattern.Current.WindowVisualState == WindowVisualState.Normal || 
                                                   windowPattern.Current.WindowVisualState == WindowVisualState.Maximized;
                                    }
                                    else
                                    {
                                        // If WindowPattern not available, check if window has a valid bounding rectangle
                                        var rect = window.Current.BoundingRectangle;
                                        isVisible = !rect.IsEmpty && rect.Width > 0 && rect.Height > 0;
                                    }
                                }
                                catch
                                {
                                    // If we can't check visibility, assume it's valid
                                    isVisible = true;
                                }

                                if (isVisible)
                                {
                                    Console.WriteLine($"[SlackTextExtractor] Found Slack window via ProcessId: '{window.Current.Name ?? "unnamed"}' (Process: {process.ProcessName}, ID: {process.Id})");
                                    return window;
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[SlackTextExtractor] Error in ProcessId search for process {process.Id}: {ex.Message}");
                    }
                }

                Console.WriteLine("[SlackTextExtractor] Could not find Slack window");
                return null;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackTextExtractor] Error finding Slack window: {ex.Message}");
                return null;
            }
        }

        private AutomationElement? FindComposerElement(AutomationElement window)
        {
            try
            {
                // Get window bounds to identify bottom area (composer is typically at bottom)
                var windowRect = window.Current.BoundingRectangle;
                double bottomThreshold = windowRect.Bottom - (windowRect.Height * 0.15); // Bottom 15% of window

                // Strategy 1: Find editable elements in the bottom area of the window
                // This is most likely the message composer
                var allElements = window.FindAll(TreeScope.Descendants, AutomationCondition.TrueCondition);
                AutomationElement? bestMatch = null;
                double bestScore = 0;

                foreach (AutomationElement element in allElements)
                {
                    try
                    {
                        // Must be an editable text control
                        if (element.Current.ControlType != ControlType.Edit &&
                            element.Current.ControlType != ControlType.Document &&
                            element.Current.ControlType != ControlType.Text)
                            continue;

                        // Must be visible and enabled
                        if (!element.Current.IsEnabled || element.Current.IsOffscreen)
                            continue;

                        // Check if it's editable (not read-only)
                        bool isReadOnly = true;
                        if (element.TryGetCurrentPattern(ValuePattern.Pattern, out object? valuePattern))
                        {
                            isReadOnly = ((ValuePattern)valuePattern).Current.IsReadOnly;
                        }
                        else if (element.TryGetCurrentPattern(TextPattern.Pattern, out object? textPattern))
                        {
                            // TextPattern doesn't have IsReadOnly, but we can check if it supports editing
                            // For now, assume TextPattern elements are editable if they're Edit or Document controls
                            isReadOnly = (element.Current.ControlType == ControlType.Text);
                        }

                        if (isReadOnly)
                            continue;

                        // Calculate score based on:
                        // 1. Position (prefer bottom of window)
                        // 2. Name contains composer-related keywords
                        // 3. Is currently focused
                        var elementRect = element.Current.BoundingRectangle;
                        double score = 0;

                        // Prefer elements in bottom area
                        if (elementRect.Bottom >= bottomThreshold)
                            score += 50;

                        // Prefer elements with composer-related names
                        string name = element.Current.Name?.ToLower() ?? "";
                        if (name.Contains("message") || name.Contains("compose") || 
                            name.Contains("input") || name.Contains("type") || 
                            name.Contains("write") || name.Contains("send"))
                            score += 30;

                        // Prefer focused element
                        if (element.Current.HasKeyboardFocus)
                            score += 20;

                        // Prefer Edit or Document over Text (more likely to be input field)
                        if (element.Current.ControlType == ControlType.Edit || 
                            element.Current.ControlType == ControlType.Document)
                            score += 10;

                        if (score > bestScore)
                        {
                            bestScore = score;
                            bestMatch = element;
                        }
                    }
                    catch
                    {
                        // Skip elements that throw exceptions
                        continue;
                    }
                }

                if (bestMatch != null && bestScore > 0)
                {
                    Console.WriteLine($"[SlackTextExtractor] Found composer element (score: {bestScore}): {bestMatch.Current.Name ?? "unnamed"}");
                    return bestMatch;
                }

                // Strategy 2: Try to find focused editable element
                var focusedElement = AutomationElement.FocusedElement;
                if (focusedElement != null)
                {
                    // Verify it's within the Slack window
                    AutomationElement? walker = focusedElement;
                    while (walker != null)
                    {
                        if (walker.Equals(window))
                        {
                            // It's within our window, check if it's editable
                            if ((focusedElement.Current.ControlType == ControlType.Edit ||
                                 focusedElement.Current.ControlType == ControlType.Document) &&
                                focusedElement.Current.IsEnabled)
                            {
                                // Check if it's read-only
                                bool isReadOnly = true;
                                if (focusedElement.TryGetCurrentPattern(ValuePattern.Pattern, out object? vp))
                                {
                                    isReadOnly = ((ValuePattern)vp).Current.IsReadOnly;
                                }

                                if (!isReadOnly)
                                {
                                    Console.WriteLine($"[SlackTextExtractor] Using focused editable element as composer: {focusedElement.Current.Name ?? "unnamed"}");
                                    return focusedElement;
                                }
                            }
                            break;
                        }
                        try
                        {
                            walker = System.Windows.Automation.TreeWalker.ControlViewWalker.GetParent(walker);
                        }
                        catch
                        {
                            break;
                        }
                    }
                }

                Console.WriteLine("[SlackTextExtractor] Could not find composer element");
                return null;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackTextExtractor] Error finding composer element: {ex.Message}");
                return null;
            }
        }
    }
}

