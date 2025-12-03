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
                            double expectedMaxWidth = targetText.Length * 20; // Very generous estimate: 20px per character max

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

                // Estimate character width
                double avgCharWidth = EstimateCharacterWidth(editRect, text);

                // Calculate width of the word
                double width = textRange.Length * avgCharWidth;

                // Determine if text is primarily RTL (Arabic)
                bool isRTL = IsPrimarilyArabic(text);

                double x;
                if (isRTL)
                {
                    // RTL text: starts from the right side of the edit control
                    // Characters before 'from' push the word to the LEFT
                    // So X = editRect.Right - (chars_from_start * avgCharWidth) - width
                    double charsFromStart = from; // characters before our word
                    // Subtract 2px adjustment to align underlines precisely under words
                    x = editRect.Right - ((charsFromStart + textRange.Length) * avgCharWidth) - 2;
                    Console.WriteLine($"[NotepadCoord] RTL mode: X = {editRect.Right:F1} - ({charsFromStart} + {textRange.Length}) * {avgCharWidth:F2} - 2 = {x:F1}");
                }
                else
                {
                    // LTR text: starts from the left side
                    x = editRect.Left + (textBefore.Length * avgCharWidth);
                }

                // Calculate Y position based on line number
                const double LINE_HEIGHT = 22.0;
                // TEXT_TOP_MARGIN accounts for padding before the first line of text
                // Windows 11: Based on observations: line 2 is at Y≈124, so line 1 is at Y≈102
                //             editRect.Top is around 82, so margin is 102 - 82 = 20
                // Windows 10: Lower margin needed (10px or lower)
                // Value is set dynamically based on OS version detection

                // Count newlines before 'from' to determine line number
                int lineNumber = 0;
                for (int i = 0; i < from && i < text.Length; i++)
                {
                    if (text[i] == '\n') lineNumber++;
                }

                // Calculate Y: editRect.Top + margin + (line number * line height)
                double y = editRect.Top + TEXT_TOP_MARGIN + (lineNumber * LINE_HEIGHT);
                double height = LINE_HEIGHT;

                var rect = new Rect(x, y, width, height);

                Console.WriteLine($"[NotepadCoord] ───────────────────────────────────────────────────────────");
                Console.WriteLine($"[NotepadCoord] WIDTH METHOD: Character Estimation (Fallback)");
                Console.WriteLine($"[NotepadCoord] ───────────────────────────────────────────────────────────");
                Console.WriteLine($"[NotepadCoord] Text: '{textRange}' at {from}-{to}");
                Console.WriteLine($"[NotepadCoord] RTL: {isRTL}, Line: {lineNumber}");
                Console.WriteLine($"[NotepadCoord] Calculation: {textRange.Length} chars × {avgCharWidth:F2}px = {width:F1}px");
                Console.WriteLine($"[NotepadCoord] Position: ({x:F1}, {y:F1})");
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

        private bool IsPrimarilyArabic(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;

            int arabicCount = 0;
            int otherCount = 0;

            foreach (char c in text)
            {
                if (c >= 0x0600 && c <= 0x06FF) // Arabic Unicode range
                    arabicCount++;
                else if (char.IsLetterOrDigit(c))
                    otherCount++;
            }

            return arabicCount > otherCount;
        }

        private double EstimateCharacterWidth(Rect editRect, string text)
        {
            // Notepad typically uses a monospace font (Consolas or Courier New)
            // Average character width is typically 7-9 pixels at normal font sizes

            if (string.IsNullOrEmpty(text))
                return 8; // Default estimate for monospace

            // Count Arabic vs English characters
            int arabicCount = 0;
            int englishCount = 0;

            foreach (char c in text)
            {
                if (c >= 0x0600 && c <= 0x06FF) // Arabic Unicode range
                    arabicCount++;
                else if (char.IsLetterOrDigit(c))
                    englishCount++;
            }

            // Estimate based on character mix
            double avgWidth;
            if (arabicCount > englishCount)
            {
                // Mostly Arabic
                avgWidth = 10; // Arabic characters are wider
            }
            else if (englishCount > arabicCount)
            {
                // Mostly English
                avgWidth = 7; // English characters in monospace
            }
            else
            {
                // Mixed
                avgWidth = 8.5;
            }

            // Adjust based on edit width (if we have a reasonable estimate)
            if (editRect.Width > 100 && text.Length > 0)
            {
                double estimatedWidthFromEdit = editRect.Width / Math.Max(text.Length, 1);
                // Use a weighted average
                avgWidth = (avgWidth * 0.7) + (estimatedWidthFromEdit * 0.3);
            }

            // Clamp to reasonable values
            avgWidth = Math.Max(5, Math.Min(15, avgWidth));

            return avgWidth;
        }
    }
}

