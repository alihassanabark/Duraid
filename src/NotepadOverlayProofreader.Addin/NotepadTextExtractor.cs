using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Text;
using System.Windows.Forms;
using System.Threading;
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

        // Windows API for clipboard operations (doesn't require STA thread)
        [DllImport("user32.dll")]
        private static extern bool OpenClipboard(IntPtr hWndNewOwner);

        [DllImport("user32.dll")]
        private static extern bool CloseClipboard();

        [DllImport("user32.dll")]
        private static extern bool EmptyClipboard();

        [DllImport("user32.dll")]
        private static extern IntPtr SetClipboardData(uint uFormat, IntPtr hMem);

        [DllImport("kernel32.dll")]
        private static extern IntPtr GlobalAlloc(uint uFlags, UIntPtr dwBytes);

        [DllImport("kernel32.dll")]
        private static extern IntPtr GlobalLock(IntPtr hMem);

        [DllImport("kernel32.dll")]
        private static extern bool GlobalUnlock(IntPtr hMem);

        [DllImport("kernel32.dll")]
        private static extern IntPtr GlobalFree(IntPtr hMem);

        private const uint CF_TEXT = 1;
        private const uint CF_UNICODETEXT = 13;
        private const uint GMEM_MOVEABLE = 0x0002;
        private const uint GMEM_ZEROINIT = 0x0040;

        /// <summary>
        /// Sets clipboard text using Windows API (works without STA thread)
        /// </summary>
        private bool SetClipboardTextViaAPI(string text)
        {
            try
            {
                if (!OpenClipboard(IntPtr.Zero))
                {
                    Console.WriteLine($"[NotepadTextExtractor] Failed to open clipboard");
                    return false;
                }

                try
                {
                    EmptyClipboard();

                    // Allocate memory for Unicode text
                    byte[] unicodeBytes = System.Text.Encoding.Unicode.GetBytes(text + "\0");
                    IntPtr hMem = GlobalAlloc(GMEM_MOVEABLE | GMEM_ZEROINIT, (UIntPtr)unicodeBytes.Length);
                    
                    if (hMem == IntPtr.Zero)
                    {
                        Console.WriteLine($"[NotepadTextExtractor] Failed to allocate memory for clipboard");
                        return false;
                    }

                    try
                    {
                        IntPtr pMem = GlobalLock(hMem);
                        if (pMem != IntPtr.Zero)
                        {
                            try
                            {
                                System.Runtime.InteropServices.Marshal.Copy(unicodeBytes, 0, pMem, unicodeBytes.Length);
                            }
                            finally
                            {
                                GlobalUnlock(hMem);
                            }
                        }

                        if (SetClipboardData(CF_UNICODETEXT, hMem) == IntPtr.Zero)
                        {
                            Console.WriteLine($"[NotepadTextExtractor] Failed to set clipboard data");
                            GlobalFree(hMem);
                            return false;
                        }

                        // Don't free hMem - clipboard now owns it
                        return true;
                    }
                    catch
                    {
                        GlobalFree(hMem);
                        throw;
                    }
                }
                finally
                {
                    CloseClipboard();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadTextExtractor] SetClipboardTextViaAPI failed: {ex.Message}");
                return false;
            }
        }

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
        /// <summary>
        /// Checks if running on Windows 11 or later
        /// </summary>
        private static bool IsWindows11OrLater()
        {
            try
            {
                Version osVersion = Environment.OSVersion.Version;
                int buildNumber = osVersion.Build;
                // Windows 11 and later have build number >= 22000
                return buildNumber >= 22000;
            }
            catch
            {
                // Default to Windows 10 for safety
                return false;
            }
        }

        public void ReplaceTextInNotepad(int from, int to, string replacement)
        {
            try
            {
                bool isWindows11 = IsWindows11OrLater();
                Console.WriteLine($"[NotepadTextExtractor] ReplaceTextInNotepad called: from={from}, to={to}, replacement='{replacement}' (OS: {(isWindows11 ? "Windows 11" : "Windows 10")})");
                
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

                // Get current text first for verification
                string? currentText = GetNotepadText();
                Console.WriteLine($"[NotepadTextExtractor] Current text length: {currentText?.Length ?? 0}");
                Console.WriteLine($"[NotepadTextExtractor] Current text: '{currentText}'");
                
                if (string.IsNullOrEmpty(currentText) || from < 0 || to > currentText.Length || from >= to)
                {
                    Console.WriteLine($"[NotepadTextExtractor] Invalid text or range for replacement: from={from}, to={to}, textLength={currentText?.Length ?? 0}");
                    return;
                }
                
                // Log what text we're about to replace
                string textToReplace = currentText.Substring(from, to - from);
                Console.WriteLine($"[NotepadTextExtractor] Text to replace at position {from}-{to}: '{textToReplace}'");
                Console.WriteLine($"[NotepadTextExtractor] Will replace with: '{replacement}'");

                // Build the new text with replacement (used by both Windows 10 and 11)
                string newText = currentText.Substring(0, from) + replacement + currentText.Substring(to);

                if (isWindows11)
                {
                    // ==========================================================
                    // WINDOWS 11 → Try TextPattern first (works reliably)
                    // ==========================================================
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
                                    // Select the range (this works correctly on Windows 11)
                                    targetRange.Select();
                                    System.Threading.Thread.Sleep(50);
                                    
                                    // Type the replacement directly (replaces selection on Windows 11)
                                    SendKeys.SendWait(replacement);
                                    System.Threading.Thread.Sleep(100);
                                    
                                    // Verify the replacement worked
                                    string? verifyText = GetNotepadText();
                                    if (verifyText == newText)
                                    {
                                        Console.WriteLine($"[NotepadTextExtractor] Replaced text via TextPattern (Windows 11): '{replacement}'");
                                        return;
                                    }
                                    else
                                    {
                                        Console.WriteLine($"[NotepadTextExtractor] Windows 11 TextPattern verification failed, falling back to ValuePattern");
                                    }
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"[NotepadTextExtractor] Windows 11 TextPattern exception: {ex.Message}, falling back...");
                        }
                    }
                    
                    // ==========================================================
                    // WINDOWS 11 FALLBACK: Try ValuePattern
                    // ==========================================================
                if (_editElement.TryGetCurrentPattern(ValuePattern.Pattern, out object? valuePattern))
                    {
                        try
                {
                    var vp = (ValuePattern)valuePattern;
                            vp.SetValue(newText);
                            System.Threading.Thread.Sleep(100);
                            
                            // Verify the replacement
                            string? verifyText = GetNotepadText();
                            if (verifyText == newText)
                            {
                                Console.WriteLine($"[NotepadTextExtractor] Replaced text via ValuePattern (Windows 11 fallback): '{replacement}'");
                                return;
                            }
                            else
                            {
                                Console.WriteLine($"[NotepadTextExtractor] ValuePattern verification failed (Windows 11)");
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"[NotepadTextExtractor] ValuePattern exception (Windows 11): {ex.Message}");
                        }
                    }
                }
                else
                {
                    // ==========================================================
                    // WINDOWS 10 → ALWAYS try ValuePattern.SetValue first
                    // ValuePattern IS available for modern Notepad (confirmed via Accessibility Insights)
                    // This is the most reliable method for Windows 10
                    // ==========================================================
                    Console.WriteLine($"[NotepadTextExtractor] Windows 10: Attempting ValuePattern.SetValue (most reliable method)");
                    
                    if (_editElement.TryGetCurrentPattern(ValuePattern.Pattern, out object? valuePattern))
                    {
                        Console.WriteLine($"[NotepadTextExtractor] ✓ ValuePattern is available, attempting SetValue()");
                        try
                        {
                            var vp = (ValuePattern)valuePattern;
                            
                            // Check if it's read-only (shouldn't be, but let's verify)
                            bool isReadOnly = vp.Current.IsReadOnly;
                            Console.WriteLine($"[NotepadTextExtractor] ValuePattern.IsReadOnly = {isReadOnly}");
                            
                            if (isReadOnly)
                            {
                                Console.WriteLine($"[NotepadTextExtractor] WARNING: ValuePattern is read-only, cannot use SetValue()");
                            }
                            else
                            {
                                Console.WriteLine($"[NotepadTextExtractor] Calling ValuePattern.SetValue() with {newText.Length} characters...");
                    vp.SetValue(newText);
                                System.Threading.Thread.Sleep(150); // Slightly longer delay for Windows 10
                                
                                // Verify the replacement worked by checking the text
                                string? verifyText = GetNotepadText();
                                if (verifyText == newText)
                                {
                                    Console.WriteLine($"[NotepadTextExtractor] ✓ Replaced text via ValuePattern.SetValue (Windows 10): '{currentText.Substring(from, to - from)}' -> '{replacement}'");
                                    return;
                }
                else
                {
                                    Console.WriteLine($"[NotepadTextExtractor] ✗ ValuePattern.SetValue verification failed");
                                    Console.WriteLine($"[NotepadTextExtractor] Expected: {newText.Length} chars, Got: {verifyText?.Length ?? 0} chars");
                                    Console.WriteLine($"[NotepadTextExtractor] Expected text: '{newText}'");
                                    Console.WriteLine($"[NotepadTextExtractor] Got text: '{verifyText}'");
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"[NotepadTextExtractor] ✗ ValuePattern.SetValue exception: {ex.Message}");
                            Console.WriteLine($"[NotepadTextExtractor] Stack trace: {ex.StackTrace}");
                        }
                    }
                    else
                    {
                        // ValuePattern not available (unexpected, but handle gracefully)
                        Console.WriteLine($"[NotepadTextExtractor] ✗ ValuePattern not available via TryGetCurrentPattern");
                        Console.WriteLine($"[NotepadTextExtractor] Falling back to SelectAll+Clipboard method");
                        
                        // For modern Windows 10 Notepad, we'll use a workaround:
                        // Since TextPattern.Move() doesn't work, we'll select all and replace the entire text
                        // This is less efficient but more reliable than SendKeys navigation
                        if (_editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPatternObj))
                        {
                            try
                            {
                                var tp = (TextPattern)textPatternObj;
                                var documentRange = tp.DocumentRange;
                                
                                // Select all text
                                documentRange.Select();
                                System.Threading.Thread.Sleep(150);
                                
                                // Use Windows API clipboard (no STA required) - same as ReplaceAllTextInNotepad
                                Console.WriteLine($"[NotepadTextExtractor] Attempting to set clipboard via Windows API...");
                                bool clipboardSet = SetClipboardTextViaAPI(newText);
                                
                                if (!clipboardSet)
                                {
                                    // Fallback to WPF Clipboard if available
                                    try
                                    {
                                        if (System.Windows.Application.Current != null)
                                        {
                                            System.Windows.Application.Current.Dispatcher.Invoke(() =>
                                            {
                                                System.Windows.Clipboard.SetText(newText);
                                            });
                                            clipboardSet = true;
                                            Console.WriteLine($"[NotepadTextExtractor] ✓ Set clipboard via WPF Clipboard");
                                        }
                                    }
                                    catch (Exception wpfEx)
                                    {
                                        Console.WriteLine($"[NotepadTextExtractor] WPF Clipboard failed: {wpfEx.Message}");
                                    }
                                    
                                    // Final fallback to Forms Clipboard (requires STA)
                                    if (!clipboardSet)
                                    {
                                        try
                                        {
                                            System.Windows.Forms.Clipboard.SetText(newText);
                                            clipboardSet = true;
                                            Console.WriteLine($"[NotepadTextExtractor] ✓ Set clipboard via Forms Clipboard");
                                        }
                                        catch (Exception formsEx)
                                        {
                                            Console.WriteLine($"[NotepadTextExtractor] Forms Clipboard failed (STA issue): {formsEx.Message}");
                                        }
                                    }
                                }
                                else
                                {
                                    Console.WriteLine($"[NotepadTextExtractor] ✓ Set clipboard via Windows API");
                                }
                                
                                if (clipboardSet)
                                {
                    System.Threading.Thread.Sleep(50);
                                    
                                    // Paste (replaces all selected text instantly)
                                    SendKeys.SendWait("^v");
                                    System.Threading.Thread.Sleep(200);
                                    
                                    // Verify the replacement
                                    string? verifyText = GetNotepadText();
                                    if (verifyText == newText)
                                    {
                                        Console.WriteLine($"[NotepadTextExtractor] ✓✓ Replaced text via TextPattern SelectAll+Clipboard (INSTANT PASTE): '{textToReplace}' -> '{replacement}'");
                                        return;
                                    }
                                    else
                                    {
                                        Console.WriteLine($"[NotepadTextExtractor] ✗ TextPattern SelectAll+Clipboard verification failed");
                                        Console.WriteLine($"[NotepadTextExtractor] Expected length: {newText.Length} chars, Got: {verifyText?.Length ?? 0} chars");
                                        Console.WriteLine($"[NotepadTextExtractor] Expected text: '{newText}'");
                                        Console.WriteLine($"[NotepadTextExtractor] Got text: '{verifyText}'");
                                    }
                                }
                                else
                                {
                                    Console.WriteLine($"[NotepadTextExtractor] ✗ All clipboard methods failed, falling back to SendKeys");
                                }
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"[NotepadTextExtractor] TextPattern SelectAll method failed: {ex.Message}");
                            }
                        }
                    }
                }

                // Final fallback: SendKeys navigation (last resort - not recommended)
                // Only used if ValuePattern/TextPattern both fail
                Console.WriteLine($"[NotepadTextExtractor] FALLBACK: Using SendKeys navigation (last resort)");
                
                try
                {
                    // Get current text if we don't have it
                    if (string.IsNullOrEmpty(currentText))
                    {
                        currentText = GetNotepadText();
                        if (string.IsNullOrEmpty(currentText))
                            return;
                    }
                    
                    // Navigate to start
                    SendKeys.SendWait("^{HOME}"); // Ctrl+Home to go to start
                    System.Threading.Thread.Sleep(80);
                    
                    // Navigate to position 'from' using Right Arrow
                    for (int i = 0; i < from && i < 1000; i++) // Limit to 1000 chars to avoid infinite loop
                    {
                        SendKeys.SendWait("{RIGHT}");
                        System.Threading.Thread.Sleep(1);
                    }
                    System.Threading.Thread.Sleep(50);
                    
                    // Delete (to - from) characters
                    int deleteCount = to - from;
                    for (int i = 0; i < deleteCount; i++)
                    {
                        SendKeys.SendWait("{DELETE}");
                        System.Threading.Thread.Sleep(2);
                    }
                    System.Threading.Thread.Sleep(50);
                    
                    // Type replacement
                    SendKeys.SendWait(replacement);
                    System.Threading.Thread.Sleep(80);

                    Console.WriteLine($"[NotepadTextExtractor] Replaced text via SendKeys fallback: '{replacement}'");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[NotepadTextExtractor] SendKeys fallback failed: {ex.Message}");
                }
                
                Console.WriteLine($"[NotepadTextExtractor] All replacement methods failed. Text not replaced.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadTextExtractor] Error replacing text: {ex.Message}");
                Console.WriteLine($"[NotepadTextExtractor] Stack trace: {ex.StackTrace}");
            }
        }

        /// <summary>
        /// Replaces all text in Notepad with new text
        /// Optimized for Windows 10: Uses ValuePattern.SetValue() for instant replacement
        /// </summary>
        public void ReplaceAllTextInNotepad(string newText)
        {
            try
            {
                bool isWindows11 = IsWindows11OrLater();
                Console.WriteLine($"[NotepadTextExtractor] ReplaceAllTextInNotepad called: {newText.Length} characters (OS: {(isWindows11 ? "Windows 11" : "Windows 10")})");
                
                _notepadWindow = FindNotepadWindow();
                if (_notepadWindow == null)
                    return;

                _editElement = FindEditElement(_notepadWindow);
                if (_editElement == null)
                    return;

                // Focus the element first
                _editElement.SetFocus();
                System.Threading.Thread.Sleep(100);

                // ==========================================================
                // METHOD 1: ValuePattern.SetValue() - ALWAYS TRY FIRST (instant, no typing)
                // Note: GetSupportedPatterns() may not show ValuePattern even though it's available
                // Accessibility Insights shows ValuePattern IS available, so we try it anyway
                // ==========================================================
                Console.WriteLine($"[NotepadTextExtractor] Attempting ValuePattern.SetValue() (instant replacement)...");
                Console.WriteLine($"[NotepadTextExtractor] Element type: {_editElement.Current.ControlType.ProgrammaticName}");
                Console.WriteLine($"[NotepadTextExtractor] Element name: {_editElement.Current.Name}");
                
                // Try multiple ways to get ValuePattern
                ValuePattern? vp = null;
                
                // Method 1: TryGetCurrentPattern (standard way)
                if (_editElement.TryGetCurrentPattern(ValuePattern.Pattern, out object? valuePatternObj))
                {
                    Console.WriteLine($"[NotepadTextExtractor] ✓ ValuePattern found via TryGetCurrentPattern");
                    vp = (ValuePattern)valuePatternObj;
                }
                else
                {
                    // Method 2: Try GetCurrentPattern directly (might work even if GetSupportedPatterns doesn't show it)
                    try
                    {
                        vp = (ValuePattern)_editElement.GetCurrentPattern(ValuePattern.Pattern);
                        Console.WriteLine($"[NotepadTextExtractor] ✓ ValuePattern found via GetCurrentPattern (direct)");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[NotepadTextExtractor] ✗ ValuePattern not available via GetCurrentPattern: {ex.Message}");
                    }
                }
                
                if (vp != null)
                {
                    try
                    {
                        // Check if read-only
                        bool isReadOnly = vp.Current.IsReadOnly;
                        Console.WriteLine($"[NotepadTextExtractor] ValuePattern.IsReadOnly = {isReadOnly}");
                        
                        if (!isReadOnly)
                        {
                            Console.WriteLine($"[NotepadTextExtractor] Calling ValuePattern.SetValue() with {newText.Length} characters...");
                            Console.WriteLine($"[NotepadTextExtractor] Text preview: '{newText.Substring(0, Math.Min(30, newText.Length))}...'");
                            
                    vp.SetValue(newText);
                            System.Threading.Thread.Sleep(200); // Longer delay to ensure it's applied
                            
                            // Verify
                            string? verifyText = GetNotepadText();
                            if (verifyText == newText)
                            {
                                Console.WriteLine($"[NotepadTextExtractor] ✓✓✓ Replaced all text via ValuePattern.SetValue (INSTANT): {newText.Length} characters");
                                return;
                }
                else
                {
                                Console.WriteLine($"[NotepadTextExtractor] ✗ ValuePattern.SetValue verification failed");
                                Console.WriteLine($"[NotepadTextExtractor] Expected: {newText.Length} chars, Got: {verifyText?.Length ?? 0} chars");
                                if (newText.Length > 0 && (verifyText?.Length ?? 0) > 0)
                                {
                                    Console.WriteLine($"[NotepadTextExtractor] Expected preview: '{newText.Substring(0, Math.Min(50, newText.Length))}...'");
                                    Console.WriteLine($"[NotepadTextExtractor] Got preview: '{verifyText?.Substring(0, Math.Min(50, verifyText?.Length ?? 0))}...'");
                                }
                            }
                        }
                        else
                        {
                            Console.WriteLine($"[NotepadTextExtractor] ✗ ValuePattern is read-only, cannot use SetValue()");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[NotepadTextExtractor] ✗ ValuePattern.SetValue exception: {ex.Message}");
                        Console.WriteLine($"[NotepadTextExtractor] Exception type: {ex.GetType().Name}");
                        Console.WriteLine($"[NotepadTextExtractor] Stack trace: {ex.StackTrace}");
                    }
                }
                else
                {
                    Console.WriteLine($"[NotepadTextExtractor] ✗ ValuePattern not available via any method");
                    Console.WriteLine($"[NotepadTextExtractor] Note: GetSupportedPatterns() may not list ValuePattern even if it's available");
                }

                // ==========================================================
                // METHOD 2: TextPattern SelectAll + Clipboard Paste (fast, instant paste)
                // Try WPF Clipboard first (works in WPF context), fallback to Forms Clipboard
                // ==========================================================
                Console.WriteLine($"[NotepadTextExtractor] Attempting TextPattern SelectAll + Clipboard Paste...");
                
                if (_editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPatternObj))
                {
                    try
                    {
                        var tp = (TextPattern)textPatternObj;
                        var documentRange = tp.DocumentRange;
                        
                        // Select all text
                        documentRange.Select();
                        System.Threading.Thread.Sleep(150);
                        
                        // Try to set clipboard - use Windows API first (no STA required), then WPF, then Forms
                        bool clipboardSet = false;
                        
                        // Method 1: Windows API (works without STA thread)
                        Console.WriteLine($"[NotepadTextExtractor] Attempting to set clipboard via Windows API...");
                        clipboardSet = SetClipboardTextViaAPI(newText);
                        if (clipboardSet)
                        {
                            Console.WriteLine($"[NotepadTextExtractor] ✓ Set clipboard via Windows API");
                        }
                        else
                        {
                            // Method 2: Try WPF Clipboard (if we're in a WPF context)
                            try
                            {
                                if (System.Windows.Application.Current != null)
                                {
                                    System.Windows.Application.Current.Dispatcher.Invoke(() =>
                                    {
                                        System.Windows.Clipboard.SetText(newText);
                                    });
                                    clipboardSet = true;
                                    Console.WriteLine($"[NotepadTextExtractor] ✓ Set clipboard via WPF Clipboard");
                                }
                            }
                            catch (Exception wpfEx)
                            {
                                Console.WriteLine($"[NotepadTextExtractor] WPF Clipboard failed: {wpfEx.Message}");
                            }
                            
                            // Method 3: Fallback to Forms Clipboard (requires STA thread)
                            if (!clipboardSet)
                            {
                                try
                                {
                                    System.Windows.Forms.Clipboard.SetText(newText);
                                    clipboardSet = true;
                                    Console.WriteLine($"[NotepadTextExtractor] ✓ Set clipboard via Forms Clipboard");
                                }
                                catch (Exception formsEx)
                                {
                                    Console.WriteLine($"[NotepadTextExtractor] Forms Clipboard failed (STA issue): {formsEx.Message}");
                                }
                            }
                        }
                        
                        if (clipboardSet)
                        {
                    System.Threading.Thread.Sleep(50);
                            
                            // Paste (replaces all selected text instantly)
                            SendKeys.SendWait("^v");
                            System.Threading.Thread.Sleep(200);
                            
                            // Verify
                            string? verifyText = GetNotepadText();
                            if (verifyText == newText)
                            {
                                Console.WriteLine($"[NotepadTextExtractor] ✓✓ Replaced all text via TextPattern SelectAll+Clipboard (INSTANT PASTE): {newText.Length} characters");
                                return;
                            }
                            else
                            {
                                Console.WriteLine($"[NotepadTextExtractor] ✗ TextPattern SelectAll+Clipboard verification failed");
                            }
                        }
                        
                        // If clipboard failed, use direct type (slower, but works)
                        if (!clipboardSet)
                        {
                            Console.WriteLine($"[NotepadTextExtractor] Using direct type fallback (character-by-character, slower)...");
                    SendKeys.SendWait(newText);
                            System.Threading.Thread.Sleep(150);
                            
                            string? verifyText = GetNotepadText();
                            if (verifyText == newText)
                            {
                                Console.WriteLine($"[NotepadTextExtractor] ✓ Replaced all text via TextPattern SelectAll+Type (SLOW): {newText.Length} characters");
                                return;
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[NotepadTextExtractor] ✗ TextPattern SelectAll method failed: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine($"[NotepadTextExtractor] ✗ TextPattern not available");
                }

                // ==========================================================
                // Fallback: SelectAll + Type (slow, but works as last resort)
                // ==========================================================
                Console.WriteLine($"[NotepadTextExtractor] Falling back to SelectAll+Type (slow method)");
                SendKeys.SendWait("^a"); // Select all
                System.Threading.Thread.Sleep(50);
                SendKeys.SendWait(newText); // Type (character by character - slow)
                System.Threading.Thread.Sleep(100);
                
                Console.WriteLine($"[NotepadTextExtractor] Replaced all text via SelectAll+Type: {newText.Length} characters");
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

