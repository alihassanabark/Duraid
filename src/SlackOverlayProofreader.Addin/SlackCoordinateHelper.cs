using System;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Text;
using System.Windows.Media;

namespace SlackOverlayProofreader.Addin
{
    /// <summary>
    /// Calculates screen coordinates for text ranges in Slack composer
    /// </summary>
    public class SlackCoordinateHelper
    {
        private SlackTextExtractor _textExtractor;

        public SlackCoordinateHelper(SlackTextExtractor textExtractor)
        {
            _textExtractor = textExtractor;
        }

        /// <summary>
        /// Gets screen rectangle for a text range within the composer using UI Automation TextPattern
        /// </summary>
        public Rect GetScreenRectForTextRange(Rect composerRect, string text, int from, int to)
        {
            try
            {
                if (string.IsNullOrEmpty(text) || from < 0 || to > text.Length || from >= to)
                {
                    Console.WriteLine($"[SlackCoord] Invalid range: from={from}, to={to}, textLength={text.Length}");
                    return Rect.Empty;
                }

                // Try to get exact coordinates using UI Automation TextPattern
                AutomationElement? composer = _textExtractor.GetComposerAutomationElement();
                if (composer != null && composer.TryGetCurrentPattern(TextPattern.Pattern, out object? textPatternObj))
                {
                    try
                    {
                        TextPattern textPattern = (TextPattern)textPatternObj;
                        TextPatternRange documentRange = textPattern.DocumentRange;

                        // For RTL text, try a different approach: get start and end positions separately
                        bool textIsRTL = IsPrimarilyArabic(text);
                        
                        TextPatternRange targetRange = documentRange.Clone();
                        
                        if (textIsRTL)
                        {
                            // For RTL, try to get positions by moving from the document start
                            // First, collapse to start and move to 'from' position
                            targetRange.MoveEndpointByRange(TextPatternRangeEndpoint.Start, documentRange, TextPatternRangeEndpoint.Start);
                            targetRange.MoveEndpointByRange(TextPatternRangeEndpoint.End, documentRange, TextPatternRangeEndpoint.Start);
                            
                            // Move to start position
                            int moved = targetRange.Move(TextUnit.Character, from);
                            if (moved != from)
                            {
                                Console.WriteLine($"[SlackCoord] WARNING: Could only move {moved} characters instead of {from}");
                            }

                            // Extend to end position
                            int extended = targetRange.MoveEndpointByUnit(TextPatternRangeEndpoint.End, TextUnit.Character, to - from);
                            if (extended != (to - from))
                            {
                                Console.WriteLine($"[SlackCoord] WARNING: Could only extend {extended} characters instead of {to - from}");
                            }
                        }
                        else
                        {
                            // For LTR, use standard approach
                            int moved = targetRange.Move(TextUnit.Character, from);
                            if (moved != from)
                            {
                                Console.WriteLine($"[SlackCoord] WARNING: Could only move {moved} characters instead of {from}");
                            }

                            int extended = targetRange.MoveEndpointByUnit(TextPatternRangeEndpoint.End, TextUnit.Character, to - from);
                            if (extended != (to - from))
                            {
                                Console.WriteLine($"[SlackCoord] WARNING: Could only extend {extended} characters instead of {to - from}");
                            }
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

                            // Validate that the coordinates are within the composer bounds
                            // For RTL text, coordinates might be incorrect, so validate
                            bool isValid = combinedRect.Left >= composerRect.Left - 50 && // Allow some margin
                                          combinedRect.Right <= composerRect.Right + 50 &&
                                          combinedRect.Top >= composerRect.Top - 10 &&
                                          combinedRect.Bottom <= composerRect.Bottom + 10 &&
                                          combinedRect.Width > 0 &&
                                          combinedRect.Height > 0;

                            if (isValid)
                            {
                                Console.WriteLine($"[SlackCoord] ═══════════════════════════════════════════════════════════");
                                Console.WriteLine($"[SlackCoord] WIDTH METHOD: TextPattern.GetBoundingRectangles (Exact)");
                                Console.WriteLine($"[SlackCoord] ═══════════════════════════════════════════════════════════");
                                Console.WriteLine($"[SlackCoord] Text: '{text.Substring(from, to - from)}' at {from}-{to}");
                                Console.WriteLine($"[SlackCoord] Width: {combinedRect.Width:F1}px, Height: {combinedRect.Height:F1}px");
                                Console.WriteLine($"[SlackCoord] Position: ({combinedRect.Left:F1}, {combinedRect.Top:F1})");
                                return combinedRect;
                            }
                            else
                            {
                                Console.WriteLine($"[SlackCoord] TextPattern coordinates invalid (outside composer bounds), using fallback");
                                Console.WriteLine($"[SlackCoord]   TextPattern rect: {combinedRect}, Composer rect: {composerRect}");
                            }
                        }
                        else
                        {
                            Console.WriteLine($"[SlackCoord] TextPattern returned no bounding rectangles, falling back to estimation");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[SlackCoord] Error using TextPattern: {ex.Message}, falling back to estimation");
                    }
                }
                else
                {
                    Console.WriteLine($"[SlackCoord] TextPattern not available, falling back to estimation");
                }

                // Fallback: Calculate approximate character positions
                // For RTL Arabic text, we need to handle positioning differently
                string textBefore = text.Substring(0, from);
                string textRange = text.Substring(from, to - from);

                // Check if text is primarily Arabic (RTL)
                bool isRTL = IsPrimarilyArabic(text);

                // Estimate character width (average for monospace/mixed fonts)
                double avgCharWidth = EstimateCharacterWidth(composerRect, text);

                // Calculate width based on matched text length first
                double width = textRange.Length * avgCharWidth;
                double height, y, x;

                if (isRTL)
                {
                    // For RTL text in Slack, the text might still be stored LTR in the string
                    // but displayed RTL. We need to account for Slack's text rendering.
                    // Try to use a more accurate calculation based on actual text width
                    
                    // Get the actual text width by measuring the full text
                    double fullTextWidth = text.Length * avgCharWidth;
                    
                    // Calculate how much space the text before takes
                    double textBeforeWidth = textBefore.Length * avgCharWidth;
                    
                    // For RTL, text is displayed right-aligned or flows RTL
                    // The position should be: right edge - (text after width) - (range width)
                    int textAfter = text.Length - to;
                    double textAfterWidth = textAfter * avgCharWidth;
                    
                    // Calculate from the right edge, accounting for text padding
                    // Slack composer might have padding on the left for buttons/toolbar
                    double composerTextStart = composerRect.Left + 10; // Account for left padding
                    double composerTextEnd = composerRect.Right - 10; // Account for right padding
                    double availableWidth = composerTextEnd - composerTextStart;
                    
                    // If full text width is less than available width, text starts from left
                    // Otherwise, it might be right-aligned or wrapped
                    if (fullTextWidth <= availableWidth)
                    {
                        // Text fits, calculate from right edge
                        x = composerTextEnd - textAfterWidth - width;
                    }
                    else
                    {
                        // Text might wrap or be right-aligned, use simpler calculation
                        x = composerTextStart + textBeforeWidth;
                    }
                    
                    // Ensure x is within composer bounds
                    x = Math.Max(composerRect.Left, Math.Min(composerRect.Right - width, x));
                }
                else
                {
                    // For LTR text, calculate from left to right (normal)
                    x = composerRect.Left + (textBefore.Length * avgCharWidth);
                }

                // Use composer height for text height
                height = Math.Max(composerRect.Height * 0.8, 16); // 80% of composer height, min 16px

                // Y position is near the top of composer (text baseline)
                y = composerRect.Top + (composerRect.Height - height) / 2;

                var rect = new Rect(x, y, width, height);

                Console.WriteLine($"[SlackCoord] ───────────────────────────────────────────────────────────");
                Console.WriteLine($"[SlackCoord] WIDTH METHOD: Character Estimation (Fallback) - RTL: {isRTL}");
                Console.WriteLine($"[SlackCoord] ───────────────────────────────────────────────────────────");
                Console.WriteLine($"[SlackCoord] Text: '{textRange}' at {from}-{to}");
                Console.WriteLine($"[SlackCoord] Calculation: {textRange.Length} chars × {avgCharWidth:F2}px = {width:F1}px");
                Console.WriteLine($"[SlackCoord] Composer bounds: {composerRect}");

                return rect;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[SlackCoord] ERROR: {ex.Message}");
                Console.WriteLine($"[SlackCoord] Stack trace: {ex.StackTrace}");
                return Rect.Empty;
            }
        }

        private bool IsPrimarilyArabic(string text)
        {
            if (string.IsNullOrEmpty(text))
                return false;

            int arabicCount = 0;
            int totalChars = 0;

            foreach (char c in text)
            {
                if (!char.IsWhiteSpace(c) && !char.IsPunctuation(c))
                {
                    totalChars++;
                    if (c >= 0x0600 && c <= 0x06FF) // Arabic Unicode range
                        arabicCount++;
                }
            }

            // Consider it RTL if more than 50% of characters are Arabic
            return totalChars > 0 && (arabicCount * 100.0 / totalChars) > 50;
        }

        private double EstimateCharacterWidth(Rect composerRect, string text)
        {
            // Estimate average character width
            // For Arabic/mixed text, average is typically 8-12 pixels
            // For English, average is 6-8 pixels

            if (string.IsNullOrEmpty(text))
                return 10; // Default estimate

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
                avgWidth = 7; // English characters are narrower
            }
            else
            {
                // Mixed
                avgWidth = 8.5;
            }

            // Adjust based on composer width (if we have a reasonable estimate)
            if (composerRect.Width > 100 && text.Length > 0)
            {
                double estimatedWidthFromComposer = composerRect.Width / Math.Max(text.Length, 1);
                // Use a weighted average
                avgWidth = (avgWidth * 0.7) + (estimatedWidthFromComposer * 0.3);
            }

            // Clamp to reasonable values
            avgWidth = Math.Max(5, Math.Min(15, avgWidth));

            return avgWidth;
        }
    }
}

