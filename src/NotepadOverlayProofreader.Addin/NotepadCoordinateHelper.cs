using System;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Text;
using System.Windows.Media;

namespace NotepadOverlayProofreader.Addin
{
    /// <summary>
    /// Calculates screen coordinates for text ranges in Notepad edit control
    /// </summary>
    public class NotepadCoordinateHelper
    {
        private NotepadTextExtractor _textExtractor;
        private static readonly double TEXT_TOP_MARGIN = GetTextTopMargin();

        public NotepadCoordinateHelper(NotepadTextExtractor textExtractor)
        {
            _textExtractor = textExtractor;
        }

        /// <summary>
        /// Detects Windows version and returns appropriate text top margin
        /// Windows 10: 10px (or lower)
        /// Windows 11: 20px
        /// </summary>
        private static double GetTextTopMargin()
        {
            try
            {
                // Check if running on Windows 11 or later
                // Windows 11 build number starts from 22000
                // Windows 10 build numbers are 10240-19045
                Version osVersion = Environment.OSVersion.Version;
                int buildNumber = osVersion.Build;

                // Windows 11 and later have build number >= 22000
                if (buildNumber >= 22000)
                {
                    Console.WriteLine($"[NotepadCoord] Windows 11+ detected (Build {buildNumber}), using TEXT_TOP_MARGIN = 20.0");
                    return 20.0;
                }
                else
                {
                    // Windows 10 or earlier
                    Console.WriteLine($"[NotepadCoord] Windows 10 or earlier detected (Build {buildNumber}), using TEXT_TOP_MARGIN = 0.0");
                    return 0.0;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadCoord] Error detecting OS version: {ex.Message}, defaulting to 10.0");
                // Default to Windows 10 margin for safety
                return 10.0;
            }
        }

        /// <summary>
        /// Gets screen rectangle for a text range within the edit control using UI Automation TextPattern
        /// </summary>
        public Rect GetScreenRectForTextRange(Rect editRect, string text, int from, int to)
        {
            try
            {
                if (string.IsNullOrEmpty(text) || from < 0 || to > text.Length || from >= to)
                {
                    Console.WriteLine($"[NotepadCoord] Invalid range: from={from}, to={to}, textLength={text.Length}");
                    return Rect.Empty;
                }

                // Try to get exact coordinates using UI Automation TextPattern
                AutomationElement? editElement = _textExtractor.GetEditAutomationElement();
                if (editElement != null && editElement.TryGetCurrentPattern(TextPattern.Pattern, out object? textPatternObj))
                {
                    try
                    {
                        TextPattern textPattern = (TextPattern)textPatternObj;
                        TextPatternRange documentRange = textPattern.DocumentRange;

                        // Create a text range for the specific 'from' and 'to' offsets
                        TextPatternRange targetRange = documentRange.Clone();

                        // Move to the start position
                        int moved = targetRange.Move(TextUnit.Character, from);
                        if (moved != from)
                        {
                            Console.WriteLine($"[NotepadCoord] WARNING: Could only move {moved} characters instead of {from}");
                        }

                        // Extend to the end position
                        int extended = targetRange.MoveEndpointByUnit(TextPatternRangeEndpoint.End, TextUnit.Character, to - from);
                        if (extended != (to - from))
                        {
                            Console.WriteLine($"[NotepadCoord] WARNING: Could only extend {extended} characters instead of {to - from}");
                        }

                        // Get bounding rectangles for the target range
                        Rect[] rects = targetRange.GetBoundingRectangles();

                        if (rects != null && rects.Length > 0)
                        {
                            // Combine all rectangles into one (in case text wraps to multiple lines)
                            Rect combinedRect = rects[0];
                            for (int i = 1; i < rects.Length; i++)
                            {
                                combinedRect.Union(rects[i]);
                            }

                            // VALIDATION: Check if height or width is unrealistic (UI Automation sometimes returns
                            // the entire text area bounds instead of the specific word bounds)
                            const double MAX_REASONABLE_LINE_HEIGHT = 50.0; // Normal line height is ~22px
                            const double MAX_REASONABLE_WIDTH = 2000.0; // Reasonable max width for a word/phrase (not entire document)

                            string targetText = text.Substring(from, to - from);
                            // Arabic character width estimate: Windows 11 ~10px, Windows 10 ~6.5px, use 12px as safe max
                            double expectedMaxWidth = targetText.Length * 12; // Generous estimate for Arabic characters

                            bool invalidHeight = combinedRect.Height > MAX_REASONABLE_LINE_HEIGHT;
                            bool invalidWidth = combinedRect.Width > MAX_REASONABLE_WIDTH || combinedRect.Width > expectedMaxWidth * 2;

                            if (invalidHeight || invalidWidth)
                            {
                                // The bounds are completely unrealistic - UI Automation returned wrong bounds
                                // Fall back to character estimation for the entire rectangle
                                Console.WriteLine($"[NotepadCoord] ⚠️ INVALID BOUNDS DETECTED:");
                                Console.WriteLine($"[NotepadCoord]   Height: {combinedRect.Height:F1}px (max: {MAX_REASONABLE_LINE_HEIGHT:F1}) - Invalid: {invalidHeight}");
                                Console.WriteLine($"[NotepadCoord]   Width: {combinedRect.Width:F1}px (max: {MAX_REASONABLE_WIDTH:F1}, expected max: {expectedMaxWidth * 2:F1}) - Invalid: {invalidWidth}");
                                Console.WriteLine($"[NotepadCoord]   Text: '{targetText}' ({targetText.Length} chars)");
                                Console.WriteLine($"[NotepadCoord] Falling back to character estimation...");

                                // Don't return here - fall through to the character estimation code below
                            }
                            else
                            {
                                // Bounds look valid - use them
                                Console.WriteLine($"[NotepadCoord] ═══════════════════════════════════════════════════════════");
                                Console.WriteLine($"[NotepadCoord] WIDTH METHOD: TextPattern.GetBoundingRectangles (Exact)");
                                Console.WriteLine($"[NotepadCoord] ═══════════════════════════════════════════════════════════");
                                Console.WriteLine($"[NotepadCoord] Text: '{targetText}' at {from}-{to}");
                                Console.WriteLine($"[NotepadCoord] Width: {combinedRect.Width:F1}px, Height: {combinedRect.Height:F1}px");
                                Console.WriteLine($"[NotepadCoord] Position: ({combinedRect.Left:F1}, {combinedRect.Top:F1})");

                                return combinedRect;
                            }
                        }
                        else
                        {
                            Console.WriteLine($"[NotepadCoord] TextPattern returned no bounding rectangles, falling back to estimation");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[NotepadCoord] Error using TextPattern: {ex.Message}, falling back to estimation");
                    }
                }
                else
                {
                    Console.WriteLine($"[NotepadCoord] TextPattern not available, falling back to estimation");
                }

                // Fallback: Calculate approximate character positions
                string textBefore = text.Substring(0, from);
                string textRange = text.Substring(from, to - from);

                // Estimate character width (pass position for line-based calculation)
                double avgCharWidth = EstimateCharacterWidth(editRect, text, from, to);

                // Calculate width of the word
                double width = textRange.Length * avgCharWidth;
                
                // No width reduction needed - character width estimation is now accurate
                bool isWindows11 = IsWindows11OrLater();

                // Calculate Y position based on line number (must be done before X calculation)
                // LINE_HEIGHT varies by OS version
                // For Windows 10: line 0 Y position 30 is perfect, line 1+ should use 18.0px line height
                double lineHeight = isWindows11 ? 22.0 : 18.0; // Windows 10: use 18.0px for line 1 and onward
                
                // Count newlines before 'from' to determine line number
                int lineNumber = 0;
                int lastNewlinePos = -1;
                for (int i = 0; i < from && i < text.Length; i++)
                {
                    if (text[i] == '\n')
                    {
                        lineNumber++;
                        lastNewlinePos = i;
                    }
                }

                // Find the start of the current logical line (after last newline, or 0 if first line)
                int lineStartPos = lastNewlinePos + 1;
                
                // Find the end of the current logical line
                int lineEndPos = text.Length;
                for (int i = from; i < text.Length; i++)
                {
                    if (text[i] == '\n')
                    {
                        lineEndPos = i;
                        break;
                    }
                }
                
                int charsInLogicalLine = lineEndPos - lineStartPos;
                int charsFromLineStart = from - lineStartPos; // Characters from logical line start to our word
                
                // Calculate how many characters fit per visual line (accounting for edit width and margins)
                // Use 95% of edit width to account for margins/padding
                double usableWidth = editRect.Width * 0.95;
                double charsPerVisualLine = Math.Floor(usableWidth / avgCharWidth);
                if (charsPerVisualLine < 1) charsPerVisualLine = 1;
                
                // For RTL Arabic text, calculate position from the START of the logical line (right side)
                // In RTL, position 0 is at the right, so we count from the start
                
                // For short text that doesn't wrap, visual line is always 0
                // For long text that wraps, calculate which visual line
                int visualLineNumber = 0;
                int charsOnCurrentVisualLine = charsFromLineStart;
                
                // Only calculate visual line wrapping if text is long enough to wrap
                if (charsInLogicalLine > charsPerVisualLine)
                {
                    // Calculate which visual line this word is on (0 = first visual line from right, 1 = second, etc.)
                    visualLineNumber = (int)Math.Floor(charsFromLineStart / charsPerVisualLine);
                    
                    // Calculate position within the current visual line (from the start of that visual line, which is the right side)
                    charsOnCurrentVisualLine = charsFromLineStart - (visualLineNumber * (int)charsPerVisualLine);
                }
                
                // Calculate Y: editRect.Top + margin + (logical line number * line height) + (visual line * line height)
                // For Windows 10, calculate line 2 and onward based on line 1, similar to Windows 11
                double y;
                if (!isWindows11)
                {
                    // Windows 10: Calculate based on line 1 as reference, similar to Windows 11
                    // Line 0 (first line): y = editRect.Top + TEXT_TOP_MARGIN
                    // Line 1 (second line): y = editRect.Top + TEXT_TOP_MARGIN + lineHeight
                    // Line 2 (third line): y = editRect.Top + TEXT_TOP_MARGIN + (2 * lineHeight)
                    // And so on...
                    // This is the same calculation as Windows 11, just with different TEXT_TOP_MARGIN and lineHeight values
                    y = editRect.Top + TEXT_TOP_MARGIN + (lineNumber * lineHeight) + (visualLineNumber * lineHeight);
                }
                else
                {
                    // Windows 11: Standard calculation
                    y = editRect.Top + TEXT_TOP_MARGIN + (lineNumber * lineHeight) + (visualLineNumber * lineHeight);
                }
                
                double height = lineHeight;
                
                // Calculate X position: from right edge, accounting for visual line wrapping
                // For RTL Arabic text in Notepad:
                // - Text is displayed from RIGHT to LEFT
                // - Position 0 (first character) is at the RIGHT side
                // - For a word at position `charsOnCurrentVisualLine`, the word's RIGHT edge is at: editRect.Right - (charsOnCurrentVisualLine * avgCharWidth)
                // - The underline should START at the RIGHT edge of the word and extend LEFT
                // - So X (left edge of underline) = editRect.Right - (charsOnCurrentVisualLine * avgCharWidth) - (textRange.Length * avgCharWidth)
                // - Which simplifies to: X = editRect.Right - (totalCharsOnVisualLine * avgCharWidth)
                double totalCharsOnVisualLine = charsOnCurrentVisualLine + textRange.Length;
                double x;
                if (!isWindows11)
                {
                    // Windows 10: RTL positioning for Arabic
                    // For RTL, position 0 is at the right edge
                    // The word starts at position charsOnCurrentVisualLine from the right
                    // Word's RIGHT edge (where underline should start): editRect.Right - (charsOnCurrentVisualLine * avgCharWidth)
                    // Underline extends LEFT from the right edge by word width
                    // So X (left edge of underline) = editRect.Right - (charsOnCurrentVisualLine * avgCharWidth) - (textRange.Length * avgCharWidth)
                    // But wait - if underlines are appearing on the LEFT when text is on the RIGHT,
                    // it means we're calculating from the wrong reference point
                    // Let's try: X = editRect.Left + (charsOnCurrentVisualLine * avgCharWidth) for testing
                    // Actually, for RTL, text starts at RIGHT, so we should calculate from RIGHT
                    // The issue might be that we need to account for the word starting position differently
                    // For RTL: word at position 0 starts at RIGHT, word at position N starts N*charWidth to the LEFT of RIGHT
                    // So: X = editRect.Right - (charsOnCurrentVisualLine * avgCharWidth) - (textRange.Length * avgCharWidth)
                    x = editRect.Right - (totalCharsOnVisualLine * avgCharWidth);
                    
                    // If X is too small (off to the left), the calculation might be inverted
                    // For RTL, if text is on the right but underlines are on the left, try inverting:
                    if (x < editRect.Left + 50) // If X is way off to the left
                    {
                        Console.WriteLine($"[NotepadCoord] WARNING: X ({x:F1}) seems too far left. Trying inverted calculation...");
                        // Try calculating from left instead: X = editRect.Left + (remaining chars * avgCharWidth)
                        double remainingChars = charsInLogicalLine - totalCharsOnVisualLine;
                        x = editRect.Left + (remainingChars * avgCharWidth);
                        Console.WriteLine($"[NotepadCoord] Inverted X = {x:F1} (remainingChars = {remainingChars})");
                    }
                }
                else
                {
                    // Windows 11: RTL positioning for Arabic
                    x = editRect.Right - (totalCharsOnVisualLine * avgCharWidth) - 2;
                }
                
                Console.WriteLine($"[NotepadCoord] Arabic RTL (Logical Line {lineNumber}, Visual Line {visualLineNumber}):");
                Console.WriteLine($"[NotepadCoord]   Chars per visual line: {charsPerVisualLine:F0} (usable width: {usableWidth:F1}px)");
                Console.WriteLine($"[NotepadCoord]   Chars from line start: {charsFromLineStart}");
                Console.WriteLine($"[NotepadCoord]   Chars on current visual line: {charsOnCurrentVisualLine}");
                Console.WriteLine($"[NotepadCoord]   X = {editRect.Right:F1} - ({charsOnCurrentVisualLine} + {textRange.Length}) * {avgCharWidth:F2} = {x:F1}");

                var rect = new Rect(x, y, width, height);

                Console.WriteLine($"[NotepadCoord] ───────────────────────────────────────────────────────────");
                Console.WriteLine($"[NotepadCoord] WIDTH METHOD: Character Estimation (Fallback)");
                Console.WriteLine($"[NotepadCoord] ───────────────────────────────────────────────────────────");
                Console.WriteLine($"[NotepadCoord] Arabic text: '{textRange}' at {from}-{to}");
                Console.WriteLine($"[NotepadCoord] Logical Line: {lineNumber} (lineStart={lineStartPos}, charsFromLineStart={charsFromLineStart})");
                Console.WriteLine($"[NotepadCoord] Visual Line: {visualLineNumber} (charsOnVisualLine={charsOnCurrentVisualLine})");
                Console.WriteLine($"[NotepadCoord] Calculation: {textRange.Length} chars × {avgCharWidth:F2}px = {width:F1}px");
                Console.WriteLine($"[NotepadCoord] Position: ({x:F1}, {y:F1}), Height: {height:F1}px");
                Console.WriteLine($"[NotepadCoord] Edit bounds: {editRect}");

                return rect;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[NotepadCoord] ERROR: {ex.Message}");
                Console.WriteLine($"[NotepadCoord] Stack trace: {ex.StackTrace}");
                return Rect.Empty;
            }
        }

        /// <summary>
        /// Estimates Arabic character width based on Windows version
        /// Optimized for Arabic-only text processing
        /// Uses line-based calculation for better accuracy with longer text
        /// </summary>
        private double EstimateCharacterWidth(Rect editRect, string text, int from = -1, int to = -1)
        {
            // Arabic text in Notepad - character width varies by Windows version
            // Windows 10: Smaller font sizes, narrower Arabic characters (~6-8px)
            // Windows 11: Larger font sizes, wider Arabic characters (~10-12px)

            bool isWindows11 = IsWindows11OrLater();
            
            // Base Arabic character width estimates (more accurate for Windows 10)
            double avgWidth = isWindows11 ? 10.0 : 4.5; // Windows 10: ~4.5px per Arabic character

            // For better accuracy with longer text, calculate based on current line if position is provided
            if (from >= 0 && to > from && text.Length > 0)
            {
                // Find the current line
                int lineStartPos = 0;
                int lineEndPos = text.Length;
                
                // Find line start (after last newline before 'from')
                for (int i = from - 1; i >= 0; i--)
                {
                    if (text[i] == '\n')
                    {
                        lineStartPos = i + 1;
                        break;
                    }
                }
                
                // Find line end (next newline after 'from', or end of text)
                for (int i = from; i < text.Length; i++)
                {
                    if (text[i] == '\n')
                    {
                        lineEndPos = i;
                        break;
                    }
                }
                
                int charsOnLine = lineEndPos - lineStartPos;
                
                // If we have a reasonable line length, use it for better estimation
                if (charsOnLine > 0 && charsOnLine < text.Length)
                {
                    // Estimate based on line width (more accurate than entire document)
                    // Assume line takes up most of edit width (with some margin)
                    double estimatedWidthFromLine = (editRect.Width * 0.95) / charsOnLine; // 95% of edit width for line
                    
                    // Use weighted average - more weight on line-based estimate
                    double weight = isWindows11 ? 0.4 : 0.5; // More weight for Windows 10
                    avgWidth = (avgWidth * (1.0 - weight)) + (estimatedWidthFromLine * weight);
                    
                    Console.WriteLine($"[NotepadCoord] Line-based estimation: {charsOnLine} chars on line, estimated {estimatedWidthFromLine:F2}px per char");
                }
            }
            else if (editRect.Width > 100 && text.Length > 0)
            {
                // Fallback: Use entire document (less accurate for long text)
                double estimatedWidthFromEdit = editRect.Width / Math.Max(text.Length, 1);
                // Use minimal weight to avoid underestimation for long text
                double weight = isWindows11 ? 0.2 : 0.15;
                avgWidth = (avgWidth * (1.0 - weight)) + (estimatedWidthFromEdit * weight);
            }

            // Clamp to reasonable values
            double minWidth = isWindows11 ? 5.0 : 5.0; // Increased min for Windows 10
            double maxWidth = isWindows11 ? 15.0 : 10.0; // Increased max for Windows 10
            avgWidth = Math.Max(minWidth, Math.Min(maxWidth, avgWidth));

            Console.WriteLine($"[NotepadCoord] Arabic character width: {avgWidth:F2}px (OS: {(isWindows11 ? "Windows 11" : "Windows 10")})");
            return avgWidth;
        }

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
    }
}

