using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Text;
using System.Windows.Forms;
using AutomationCondition = System.Windows.Automation.Condition;

namespace NotepadOverlayProofreader.Addin
{
    /// <summary>
    /// Extracts text from Notepad application using UI Automation
    /// </summary>
    public class NotepadTextExtractor
    {
        private AutomationElement? _notepadWindow;
        private AutomationElement? _editElement;

        /// <summary>
        /// Gets the selected text from Notepad
        /// </summary>
        public string? GetSelectedText()
        {
            try
            {
                _notepadWindow = FindNotepadWindow();
                if (_notepadWindow == null)
                    return null;

                _editElement = FindEditElement(_notepadWindow);
                if (_editElement == null)
                    return null;

                // Try TextPattern to get selection
                if (_editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPattern))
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
                Console.WriteLine($"[NotepadTextExtractor] Error getting selected text: {ex.Message}");
                return null;
            }
        }

        // P/Invoke for checking foreground window
        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        /// <summary>
        /// Checks if Notepad is currently active/running
        /// </summary>
        public bool IsNotepadActive()
        {
            try
            {
                _notepadWindow = FindNotepadWindow();
                return _notepadWindow != null;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadTextExtractor] Error checking if Notepad is active: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Checks if Notepad is currently in the foreground
        /// </summary>
        public bool IsNotepadForeground()
        {
            try
            {
                IntPtr hWnd = GetForegroundWindow();
                if (hWnd == IntPtr.Zero)
                    return false;

                uint processId;
                GetWindowThreadProcessId(hWnd, out processId);

                Process[] notepadProcesses = Process.GetProcessesByName("Notepad");
                if (notepadProcesses.Length == 0)
                    notepadProcesses = Process.GetProcessesByName("notepad");

                foreach (var process in notepadProcesses)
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
                Console.WriteLine($"[NotepadTextExtractor] Error checking if Notepad is foreground: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Gets the selection start position in the document (character offset)
        /// </summary>
        public int GetSelectionStart()
        {
            try
            {
                _notepadWindow = FindNotepadWindow();
                if (_notepadWindow == null)
                    return 0;

                _editElement = FindEditElement(_notepadWindow);
                if (_editElement == null)
                    return 0;

                // Try TextPattern to get selection
                if (_editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPattern))
                {
                    var tp = (TextPattern)textPattern;
                    var selectedRanges = tp.GetSelection();

                    if (selectedRanges != null && selectedRanges.Length > 0)
                    {
                        var selectedRange = selectedRanges[0];
                        var documentRange = tp.DocumentRange;

                        // Compare the selection range with the document range to find start position
                        // Move from document start to selection start
                        var tempRange = documentRange.Clone();
                        int moved = 0;
                        while (tempRange.CompareEndpoints(TextPatternRangeEndpoint.Start, selectedRange, TextPatternRangeEndpoint.Start) < 0)
                        {
                            int movedThisStep = tempRange.Move(TextUnit.Character, 1);
                            if (movedThisStep == 0)
                                break;
                            moved += movedThisStep;
                        }

                        Console.WriteLine($"[NotepadTextExtractor] Selection start position: {moved}");
                        return moved;
                    }
                }

                return 0;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadTextExtractor] Error getting selection start: {ex.Message}");
                return 0;
            }
        }

        /// <summary>
        /// Gets the selected text and its coordinates from Notepad
        /// </summary>
        public (bool hasSelection, double x, double y)? GetSelectionInfo()
        {
            try
            {
                _notepadWindow = FindNotepadWindow();
                if (_notepadWindow == null)
                    return null;

                _editElement = FindEditElement(_notepadWindow);
                if (_editElement == null)
                    return null;

                // Try TextPattern to get selection
                if (_editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPattern))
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
                                    Console.WriteLine($"[NotepadTextExtractor] Selection detected: '{selectedText}' ({rect.Width}x{rect.Height})");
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
                Console.WriteLine($"[NotepadTextExtractor] Error getting selection info: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Gets the text from the Notepad edit control
        /// </summary>
        public string? GetNotepadText()
        {
            try
            {
                _notepadWindow = FindNotepadWindow();
                if (_notepadWindow == null)
                {
                    Console.WriteLine("[NotepadTextExtractor] Notepad window not found");
                    return null;
                }

                // Find the edit element (modern Notepad uses Document/Pane, classic uses Edit)
                _editElement = FindEditElement(_notepadWindow);
                if (_editElement == null)
                {
                    Console.WriteLine("[NotepadTextExtractor] Edit element not found");
                    return null;
                }

                // PRIORITY: Try TextPattern first (works for both modern and classic Notepad)
                // Modern Notepad: ValuePattern returns empty, TextPattern works
                // Classic Notepad: Both work, but TextPattern is more reliable
                if (_editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPattern))
                {
                    var tp = (TextPattern)textPattern;
                    string text = tp.DocumentRange.GetText(-1);
                    if (!string.IsNullOrEmpty(text))
                    {
                        Console.WriteLine($"[NotepadTextExtractor] Extracted text via TextPattern: {text.Length} characters");
                        return text;
                    }
                }

                // Fallback: Try ValuePattern (for classic Notepad compatibility)
                if (_editElement.TryGetCurrentPattern(ValuePattern.Pattern, out object? pattern))
                {
                    var valuePattern = (ValuePattern)pattern;
                    string text = valuePattern.Current.Value ?? "";
                    if (!string.IsNullOrEmpty(text))
                    {
                        Console.WriteLine($"[NotepadTextExtractor] Extracted text via ValuePattern: {text.Length} characters");
                        return text;
                    }
                }

                Console.WriteLine("[NotepadTextExtractor] Could not get text from edit control");
                return null;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadTextExtractor] Error getting Notepad text: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Gets the AutomationElement for the edit control (for coordinate calculation)
        /// </summary>
        public AutomationElement? GetEditAutomationElement()
        {
            try
            {
                if (_editElement == null)
                {
                    _notepadWindow = FindNotepadWindow();
                    if (_notepadWindow == null)
                        return null;
                    _editElement = FindEditElement(_notepadWindow);
                }
                return _editElement;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadTextExtractor] Error getting edit element: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Gets the screen rectangle of the edit element
        /// </summary>
        public Rect? GetEditRect()
        {
            try
            {
                if (_editElement == null)
                {
                    _notepadWindow = FindNotepadWindow();
                    if (_notepadWindow == null)
                        return null;
                    _editElement = FindEditElement(_notepadWindow);
                }

                if (_editElement == null)
                    return null;

                var boundingRect = _editElement.Current.BoundingRectangle;
                if (boundingRect.IsEmpty)
                    return null;

                return new Rect(boundingRect.Left, boundingRect.Top, boundingRect.Width, boundingRect.Height);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadTextExtractor] Error getting edit rect: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Replaces text in the Notepad edit control at the specified range
        /// </summary>
        public void ReplaceTextInNotepad(int from, int to, string replacement)
        {
            try
            {
                if (_editElement == null)
                {
                    _notepadWindow = FindNotepadWindow();
                    if (_notepadWindow == null)
                        return;
                    _editElement = FindEditElement(_notepadWindow);
                }

                if (_editElement == null)
                    return;

                // Focus the element first
                _editElement.SetFocus();
                System.Threading.Thread.Sleep(100);

                // Try TextPattern first (works for modern Notepad)
                if (_editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPatternObj))
                {
                    try
                    {
                        var tp = (TextPattern)textPatternObj;
                        var documentRange = tp.DocumentRange;

                        // Create a range for the text to replace
                        var targetRange = documentRange.Clone();
                        
                        // Move to start position
                        int moved = targetRange.Move(TextUnit.Character, from);
                        if (moved == from)
                        {
                            // Extend to end position
                            int extended = targetRange.MoveEndpointByUnit(TextPatternRangeEndpoint.End, TextUnit.Character, to - from);
                            if (extended == (to - from))
                            {
                                // Select the range
                                targetRange.Select();
                                System.Threading.Thread.Sleep(50);
                                
                                // Type the replacement text
                                SendKeys.SendWait(replacement);
                                Console.WriteLine($"[NotepadTextExtractor] Replaced text via TextPattern: '{replacement}'");
                                return;
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[NotepadTextExtractor] TextPattern replacement failed: {ex.Message}, falling back...");
                    }
                }

                // Try ValuePattern (for classic Notepad)
                if (_editElement.TryGetCurrentPattern(ValuePattern.Pattern, out object? valuePattern))
                {
                    var vp = (ValuePattern)valuePattern;
                    string currentTextValue = vp.Current.Value ?? "";
                    
                    if (!string.IsNullOrEmpty(currentTextValue))
                    {
                        // Replace the range
                        string newTextValue = currentTextValue.Substring(0, from) + replacement + currentTextValue.Substring(to);
                        vp.SetValue(newTextValue);
                        Console.WriteLine($"[NotepadTextExtractor] Replaced text via ValuePattern: '{currentTextValue.Substring(from, to - from)}' -> '{replacement}'");
                        return;
                    }
                }

                // Fallback: Use SendKeys to simulate text replacement
                Console.WriteLine($"[NotepadTextExtractor] Falling back to SendKeys for text replacement.");
                string currentText = GetNotepadText() ?? "";
                if (string.IsNullOrEmpty(currentText)) return;

                // Select all and replace
                string newText = currentText.Substring(0, from) + replacement + currentText.Substring(to);
                SendKeys.SendWait("^a"); // Select all
                System.Threading.Thread.Sleep(50);
                SendKeys.SendWait(newText);

                Console.WriteLine($"[NotepadTextExtractor] Replaced text via SendKeys: '{currentText.Substring(from, to - from)}' -> '{replacement}'");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadTextExtractor] Error replacing text: {ex.Message}");
                Console.WriteLine($"[NotepadTextExtractor] Stack trace: {ex.StackTrace}");
            }
        }

        /// <summary>
        /// Replaces all text in Notepad with new text
        /// </summary>
        public void ReplaceAllTextInNotepad(string newText)
        {
            try
            {
                _notepadWindow = FindNotepadWindow();
                if (_notepadWindow == null)
                    return;

                _editElement = FindEditElement(_notepadWindow);
                if (_editElement == null)
                    return;

                // Focus the element first
                _editElement.SetFocus();
                System.Threading.Thread.Sleep(100);

                // Try TextPattern first (works for modern Notepad)
                if (_editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPatternObj))
                {
                    try
                    {
                        var tp = (TextPattern)textPatternObj;
                        var documentRange = tp.DocumentRange;
                        
                        // Select all text
                        documentRange.Select();
                        System.Threading.Thread.Sleep(50);
                        
                        // Type the new text
                        SendKeys.SendWait(newText);
                        Console.WriteLine($"[NotepadTextExtractor] Replaced all text via TextPattern ({newText.Length} characters)");
                        return;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[NotepadTextExtractor] TextPattern replacement failed: {ex.Message}, falling back...");
                    }
                }

                // Try ValuePattern (for classic Notepad)
                if (_editElement.TryGetCurrentPattern(ValuePattern.Pattern, out object? valuePattern))
                {
                    var vp = (ValuePattern)valuePattern;
                    string currentValue = vp.Current.Value ?? "";
                    
                    // Only use ValuePattern if it has a value (classic Notepad)
                    if (!string.IsNullOrEmpty(currentValue) || currentValue.Length == 0)
                    {
                        try
                        {
                            vp.SetValue(newText);
                            Console.WriteLine($"[NotepadTextExtractor] Replaced all text via ValuePattern ({newText.Length} characters)");
                            return;
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"[NotepadTextExtractor] ValuePattern.SetValue failed: {ex.Message}, falling back...");
                        }
                    }
                }

                // Fallback: Use SendKeys to simulate text replacement
                Console.WriteLine($"[NotepadTextExtractor] Falling back to SendKeys for text replacement.");

                // Select all and replace
                SendKeys.SendWait("^a"); // Select all
                System.Threading.Thread.Sleep(50);
                SendKeys.SendWait(newText);

                Console.WriteLine($"[NotepadTextExtractor] Replaced all text via SendKeys ({newText.Length} characters)");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadTextExtractor] Error replacing all text: {ex.Message}");
                Console.WriteLine($"[NotepadTextExtractor] Stack trace: {ex.StackTrace}");
            }
        }

        private AutomationElement? FindNotepadWindow()
        {
            try
            {
                // Find Notepad process - try both cases for Windows 10/11 compatibility
                Process[] notepadProcesses = Process.GetProcessesByName("Notepad");
                if (notepadProcesses.Length == 0)
                {
                    // Try alternative process names (Windows 10 uses lowercase)
                    notepadProcesses = Process.GetProcessesByName("notepad");
                    if (notepadProcesses.Length == 0)
                    {
                        Console.WriteLine("[NotepadTextExtractor] No Notepad process found");
                        return null;
                    }
                }

                Console.WriteLine($"[NotepadTextExtractor] Found {notepadProcesses.Length} Notepad process(es)");

                // Find the main window - improved for Windows 10
                foreach (var process in notepadProcesses)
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
                                Console.WriteLine($"[NotepadTextExtractor] Found Notepad window via MainWindowHandle: '{window.Current.Name ?? "unnamed"}' (Process: {process.ProcessName}, ID: {process.Id})");
                                return window;
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[NotepadTextExtractor] Error with MainWindowHandle for process {process.Id}: {ex.Message}");
                    }
                }

                // Method 2: Fallback - Search by ProcessId (more reliable on Windows 10)
                AutomationElement root = AutomationElement.RootElement;
                foreach (var process in notepadProcesses)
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
                                    Console.WriteLine($"[NotepadTextExtractor] Found Notepad window via ProcessId: '{window.Current.Name ?? "unnamed"}' (Process: {process.ProcessName}, ID: {process.Id})");
                                    return window;
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[NotepadTextExtractor] Error in ProcessId search for process {process.Id}: {ex.Message}");
                    }
                }

                Console.WriteLine("[NotepadTextExtractor] Could not find Notepad window");
                return null;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadTextExtractor] Error finding Notepad window: {ex.Message}");
                return null;
            }
        }

        private AutomationElement? FindEditElement(AutomationElement window)
        {
            try
            {
                // Modern Windows 10/11 Notepad uses UWP-based rewrite with Document/Pane controls
                // Classic Notepad uses Edit control
                // Priority order: Document/Pane (modern) -> Edit (classic) -> Text -> Search

                // Strategy 1: Try Document control (Windows 10/11 modern Notepad - HIGHEST PRIORITY)
                AutomationCondition docCondition = new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Document);
                AutomationElement? editElement = window.FindFirst(TreeScope.Descendants, docCondition);

                if (editElement != null)
                {
                    // Verify it supports TextPattern (required for modern Notepad)
                    if (editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPattern))
                    {
                        Console.WriteLine($"[NotepadTextExtractor] Found Document element (modern Notepad): {editElement.Current.Name ?? "unnamed"}");
                        return editElement;
                    }
                }

                // Strategy 2: Try Pane control (alternative for modern Notepad)
                AutomationCondition paneCondition = new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Pane);
                editElement = window.FindFirst(TreeScope.Descendants, paneCondition);

                if (editElement != null && editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? _))
                {
                    Console.WriteLine($"[NotepadTextExtractor] Found Pane element (modern Notepad): {editElement.Current.Name ?? "unnamed"}");
                    return editElement;
                }

                // Strategy 3: Try Document or Pane using OrCondition (comprehensive search for modern Notepad)
                var docOrPaneCondition = new OrCondition(
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Document),
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Pane)
                );
                editElement = window.FindFirst(TreeScope.Descendants, docOrPaneCondition);

                if (editElement != null && editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? _))
                {
                    Console.WriteLine($"[NotepadTextExtractor] Found Document/Pane element (modern Notepad): {editElement.Current.Name ?? "unnamed"}");
                    return editElement;
                }

                // Strategy 4: Try Edit control (classic Notepad - FALLBACK)
                AutomationCondition editCondition = new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Edit);
                editElement = window.FindFirst(TreeScope.Descendants, editCondition);

                if (editElement != null)
                {
                    Console.WriteLine($"[NotepadTextExtractor] Found Edit element (classic Notepad): {editElement.Current.Name ?? "unnamed"}");
                    return editElement;
                }

                // Strategy 5: Try Text control
                AutomationCondition textCondition = new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Text);
                editElement = window.FindFirst(TreeScope.Descendants, textCondition);

                if (editElement != null && editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? _))
                {
                    Console.WriteLine($"[NotepadTextExtractor] Found Text element: {editElement.Current.Name ?? "unnamed"}");
                    return editElement;
                }

                // Strategy 6: Search all elements for one that supports TextPattern and is editable
                var allElements = window.FindAll(TreeScope.Descendants, AutomationCondition.TrueCondition);
                foreach (AutomationElement element in allElements)
                {
                    try
                    {
                        // Must be visible and enabled
                        if (!element.Current.IsEnabled || element.Current.IsOffscreen)
                            continue;

                        // Must support TextPattern
                        if (!element.TryGetCurrentPattern(TextPattern.Pattern, out object? tp))
                            continue;

                        // Prefer Document, Pane, or Edit controls
                        if (element.Current.ControlType == ControlType.Document ||
                            element.Current.ControlType == ControlType.Pane ||
                            element.Current.ControlType == ControlType.Edit)
                        {
                            Console.WriteLine($"[NotepadTextExtractor] Found editable element via search: {element.Current.ControlType} - {element.Current.Name ?? "unnamed"}");
                            return element;
                        }
                    }
                    catch
                    {
                        // Skip elements that throw exceptions
                        continue;
                    }
                }

                // Strategy 7: Try to find the focused element if it's editable
                var focusedElement = AutomationElement.FocusedElement;
                if (focusedElement != null)
                {
                    // Verify it's within the Notepad window
                    AutomationElement? walker = focusedElement;
                    while (walker != null)
                    {
                        if (walker.Equals(window))
                        {
                            // It's within our window, check if it supports TextPattern
                            if (focusedElement.TryGetCurrentPattern(TextPattern.Pattern, out object? _))
                            {
                                Console.WriteLine($"[NotepadTextExtractor] Using focused element: {focusedElement.Current.ControlType} - {focusedElement.Current.Name ?? "unnamed"}");
                                return focusedElement;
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

                Console.WriteLine("[NotepadTextExtractor] Could not find edit element");
                return null;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadTextExtractor] Error finding edit element: {ex.Message}");
                return null;
            }
        }
    }
}

