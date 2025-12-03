using System;
using Word = Microsoft.Office.Interop.Word;

namespace WordOverlayProofreader.Addin
{
    public class WordCoordinateHelper
    {
        private Word.Application _app;

        public WordCoordinateHelper(Word.Application app)
        {
            _app = app;
        }

        public System.Windows.Rect GetScreenRect(Word.Range range)
        {
            try 
            {
                Console.WriteLine($"[Coord] Getting screen rect for range: {range.Text?.Trim()}");
                if (range == null || _app.ActiveWindow == null)
                {
                    Console.WriteLine($"[Coord] ERROR: Range or window is null");
                    return System.Windows.Rect.Empty;
                }
                
                // Get the bounding rectangle for the range
                int left = 0, top = 0, width = 0, height = 0;
                
                // Method 1: Try to get full range dimensions first
                int rangeLeft = 0, rangeTop = 0, rangeWidth = 0, rangeHeight = 0;
                _app.ActiveWindow.GetPoint(out rangeLeft, out rangeTop, out rangeWidth, out rangeHeight, range);
                
                Console.WriteLine($"[Coord] Full range GetPoint: Screen({rangeLeft},{rangeTop}) Size({rangeWidth}x{rangeHeight})");

                // Validate width from GetPoint - it might be incorrect for RTL text or complex layouts
                // Check if width seems reasonable (not more than ~15 pixels per character for normal text)
                string rangeText = range.Text ?? "";
                int rangeTextLength = rangeText.Length;
                // For Arabic text, typical character width is 8-12 pixels at normal font sizes
                // Use 15 pixels per char as max reasonable, with a minimum of 50 pixels for very short text
                int maxReasonableWidth = rangeTextLength > 0 ? Math.Max(rangeTextLength * 15, 50) : 500;

                // If we got valid width AND it seems reasonable, use it
                if (rangeWidth > 0 && rangeHeight > 0 && rangeWidth <= maxReasonableWidth)
                {
                    Console.WriteLine($"[Coord] ═══════════════════════════════════════════════════════════");
                    Console.WriteLine($"[Coord] WIDTH METHOD: Method 1 - Word GetPoint (Full Range)");
                    Console.WriteLine($"[Coord] ═══════════════════════════════════════════════════════════");
                    Console.WriteLine($"[Coord] Text: '{rangeText}' ({rangeTextLength} chars)");
                    Console.WriteLine($"[Coord] Width: {rangeWidth}px (max reasonable: {maxReasonableWidth}px)");
                    Console.WriteLine($"[Coord] Height: {rangeHeight}px");
                    left = rangeLeft;
                    top = rangeTop;
                    width = rangeWidth;
                    height = rangeHeight;
                }
                else if (rangeWidth > maxReasonableWidth)
                {
                    Console.WriteLine($"[Coord] WARNING: GetPoint width ({rangeWidth}) seems too large for {rangeTextLength} chars (max reasonable: {maxReasonableWidth})");
                    Console.WriteLine($"[Coord] ═══════════════════════════════════════════════════════════");
                    Console.WriteLine($"[Coord] WIDTH METHOD: Method 2 - Word Start/End Positions");
                    Console.WriteLine($"[Coord] ═══════════════════════════════════════════════════════════");
                    // Use Method 1's position (it's usually correct), but recalculate width using Method 2
                    left = rangeLeft;
                    top = rangeTop;
                    height = rangeHeight;
                    var startRange = range.Duplicate;
                    startRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                    _app.ActiveWindow.GetPoint(out int startLeft, out int startTop, out int startWidth, out int startHeight, startRange);

                    var endRange = range.Duplicate;
                    endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    _app.ActiveWindow.GetPoint(out int endLeft, out int endTop, out int endWidth, out int endHeight, endRange);

                    Console.WriteLine($"[Coord] Start: Screen({startLeft},{startTop}) Size({startWidth}x{startHeight})");
                    Console.WriteLine($"[Coord] End: Screen({endLeft},{endTop}) Size({endWidth}x{endHeight})");

                    // If Method 2 got valid positions, use them; otherwise keep Method 1's position
                    if (startLeft > 0 || endLeft > 0)
                    {
                        // Use the leftmost position for RTL, or leftmost for LTR
                        if (endLeft < startLeft && endLeft > 0)
                        {
                            // RTL: end is to the left
                            left = endLeft;
                        }
                        else if (startLeft > 0)
                        {
                            left = startLeft;
                        }
                        // else keep Method 1's left position
                    }

                    // Calculate width: distance from start to end, plus the width of the last character
                    int calculatedWidth = 0;
                    bool useCharacterEstimateForMethod2 = false;
                    
                    if (endLeft >= startLeft && startLeft > 0 && endLeft > 0)
                    {
                        // Normal left-to-right text
                        int distance = endLeft - startLeft;
                        calculatedWidth = distance + (endWidth > 0 ? endWidth : startWidth);
                        
                        // Validate: if distance is way too large, the end position is likely wrong
                        int maxReasonableDistance = rangeTextLength * 20; // Allow up to 20 pixels per char for distance
                        if (distance > maxReasonableDistance)
                        {
                            Console.WriteLine($"[Coord] WARNING: LTR end position seems wrong - distance ({distance}) too large for {rangeTextLength} chars (max: {maxReasonableDistance})");
                            Console.WriteLine($"[Coord]   Start: {startLeft}, End: {endLeft} - using character-based estimate instead");
                            useCharacterEstimateForMethod2 = true;
                        }
                    }
                    else if (startLeft > endLeft && startLeft > 0 && endLeft > 0)
                    {
                        // Right-to-left text (Arabic) - end is to the left of start
                        int distance = startLeft - endLeft;
                        calculatedWidth = distance + (endWidth > 0 ? endWidth : startWidth);
                        
                        // Validate: if distance is way too large, the positions might be wrong
                        int maxReasonableDistance = rangeTextLength * 20; // Allow up to 20 pixels per char for distance
                        if (distance > maxReasonableDistance)
                        {
                            Console.WriteLine($"[Coord] WARNING: RTL end position seems wrong - distance ({distance}) too large for {rangeTextLength} chars (max: {maxReasonableDistance})");
                            Console.WriteLine($"[Coord]   Start: {startLeft}, End: {endLeft} - using character-based estimate instead");
                            useCharacterEstimateForMethod2 = true;
                        }
                        // Also check if distance is 0 or too small - Word might return same position for collapsed ranges
                        else if (distance == 0 || calculatedWidth <= 0)
                        {
                            Console.WriteLine($"[Coord] WARNING: RTL distance is 0 or calculated width is invalid - using character-based estimate");
                            useCharacterEstimateForMethod2 = true;
                        }
                    }
                    else if (startLeft == endLeft && startLeft > 0)
                    {
                        // Start and end have same X position - Word's GetPoint returned same position
                        // This can happen with collapsed ranges or RTL text issues
                        Console.WriteLine($"[Coord] WARNING: Start and end have same X position ({startLeft}) - using character-based estimate");
                        useCharacterEstimateForMethod2 = true;
                    }
                    else
                    {
                        // Fallback: use Method 1's position but estimate width
                        Console.WriteLine($"[Coord] Method 2 positions invalid, using estimated width");
                        useCharacterEstimateForMethod2 = true;
                    }

                    // Calculate character-based estimate as a sanity check
                    int charBasedEstimate = rangeTextLength * 12; // 12 pixels per character
                    int charBasedMax = (int)(charBasedEstimate * 1.1); // Allow 10% padding for safety

                    // If end position was wrong, use character-based estimate
                    if (useCharacterEstimateForMethod2)
                    {
                        calculatedWidth = charBasedEstimate;
                        Console.WriteLine($"[Coord] ───────────────────────────────────────────────────────────");
                        Console.WriteLine($"[Coord] WIDTH METHOD: Method 2 FALLBACK - Character Estimate");
                        Console.WriteLine($"[Coord] ───────────────────────────────────────────────────────────");
                        Console.WriteLine($"[Coord] Calculation: {rangeTextLength} chars × 12px = {calculatedWidth}px");
                    }
                    // Otherwise, validate the calculated width
                    else if (calculatedWidth > charBasedMax)
                    {
                        Console.WriteLine($"[Coord] WARNING: Method 2 calculated width ({calculatedWidth}) exceeds character-based max ({charBasedMax}), capping to max");
                        calculatedWidth = charBasedMax;
                    }

                    // Final validation - if still too large, cap it to base estimate
                    if (calculatedWidth > maxReasonableWidth)
                    {
                        Console.WriteLine($"[Coord] WARNING: Calculated width ({calculatedWidth}) exceeds max reasonable ({maxReasonableWidth}), capping to character-based estimate");
                        calculatedWidth = charBasedEstimate;
                    }

                    width = calculatedWidth;

                    // Use the maximum height
                    if (startHeight > 0 || endHeight > 0)
                    {
                        height = Math.Max(startHeight, endHeight);
                    }
                    if (rangeHeight > 0) height = Math.Max(height, rangeHeight);

                    Console.WriteLine($"[Coord] Calculated from start/end: {width}x{height}, position: ({left},{top})");
                }
                else
                {
                    // Method 2: Calculate from start and end positions (more accurate)
                    Console.WriteLine($"[Coord] ═══════════════════════════════════════════════════════════");
                    Console.WriteLine($"[Coord] WIDTH METHOD: Method 2 - Word Start/End Positions (Primary)");
                    Console.WriteLine($"[Coord] ═══════════════════════════════════════════════════════════");
                    var startRange = range.Duplicate;
                    startRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                    _app.ActiveWindow.GetPoint(out left, out top, out int startWidth, out int startHeight, startRange);

                    var endRange = range.Duplicate;
                    endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    _app.ActiveWindow.GetPoint(out int endLeft, out int endTop, out int endWidth, out int endHeight, endRange);

                    Console.WriteLine($"[Coord] Start: Screen({left},{top}) Size({startWidth}x{startHeight})");
                    Console.WriteLine($"[Coord] End: Screen({endLeft},{endTop}) Size({endWidth}x{endHeight})");

                    // Validate coordinates - if both are (0,0), use Method 1's position
                    if (left == 0 && top == 0 && endLeft == 0 && endTop == 0 && rangeLeft > 0 && rangeTop > 0)
                    {
                        Console.WriteLine($"[Coord] WARNING: Method 2 returned (0,0), using Method 1's position: ({rangeLeft},{rangeTop})");
                        left = rangeLeft;
                        top = rangeTop;
                    }

                    // Calculate width: distance from start to end, plus the width of the last character
                    int calculatedWidth2 = 0;
                    bool useCharacterEstimate = false;
                    
                    if (endLeft >= left && left > 0 && endLeft > 0)
                    {
                        // Normal left-to-right text
                        calculatedWidth2 = (endLeft - left) + (endWidth > 0 ? endWidth : startWidth);
                        
                        // Validate: if width seems too large, the end position might be wrong
                        if (calculatedWidth2 > maxReasonableWidth)
                        {
                            Console.WriteLine($"[Coord] WARNING: LTR calculated width ({calculatedWidth2}) exceeds max reasonable ({maxReasonableWidth}), end position may be incorrect");
                            Console.WriteLine($"[Coord]   Start: {left}, End: {endLeft}, Distance: {endLeft - left}");
                            useCharacterEstimate = true;
                        }
                    }
                    else if (left > endLeft && left > 0 && endLeft > 0)
                    {
                        // Right-to-left text (Arabic) - end is to the left of start
                        // For RTL: start is at higher X, end is at lower X
                        // Width = distance from end to start + width of the character at start (rightmost)
                        // Since startWidth is 0 (collapsed), we need to get the actual character width
                        // Use endWidth as fallback, or calculate from the range itself
                        int distance = left - endLeft;
                        if (startWidth > 0)
                        {
                            calculatedWidth2 = distance + startWidth;
                        }
                        else if (endWidth > 0)
                        {
                            calculatedWidth2 = distance + endWidth;
                        }
                        else
                        {
                            // Both are 0, calculate from positions only
                            calculatedWidth2 = distance;
                        }
                        
                        // If distance is 0 or calculated width is invalid, use character-based estimate
                        if (distance == 0 || calculatedWidth2 <= 0)
                        {
                            Console.WriteLine($"[Coord] WARNING: RTL distance is 0 or calculated width invalid - using character-based estimate");
                            useCharacterEstimate = true;
                        }
                        // Validate: if width seems too large, the positions might be wrong
                        else if (calculatedWidth2 > maxReasonableWidth)
                        {
                            Console.WriteLine($"[Coord] WARNING: RTL calculated width ({calculatedWidth2}) exceeds max reasonable ({maxReasonableWidth}), positions may be incorrect");
                            Console.WriteLine($"[Coord]   Start: {left}, End: {endLeft}, Distance: {distance}");
                            useCharacterEstimate = true;
                        }
                        else
                        {
                            left = endLeft; // Use the leftmost position
                            Console.WriteLine($"[Coord] RTL calculation: startX={left}, endX={endLeft}, startWidth={startWidth}, endWidth={endWidth}, calculatedWidth={calculatedWidth2}");
                        }
                    }
                    else if (left == 0 && endLeft == 0)
                    {
                        // Both positions invalid, use Method 1's position if available
                        if (rangeLeft > 0 && rangeTop > 0)
                        {
                            left = rangeLeft;
                            top = rangeTop;
                            Console.WriteLine($"[Coord] Using Method 1's position as fallback: ({left},{top})");
                        }
                        // Estimate width
                        useCharacterEstimate = true;
                    }
                    else
                    {
                        // Fallback: estimate width
                        useCharacterEstimate = true;
                    }
                    
                    // If we determined that character-based estimate should be used, calculate it
                    if (useCharacterEstimate)
                    {
                        calculatedWidth2 = rangeTextLength * 12;
                        Console.WriteLine($"[Coord] ───────────────────────────────────────────────────────────");
                        Console.WriteLine($"[Coord] WIDTH METHOD: Method 2 Primary FALLBACK - Character Estimate");
                        Console.WriteLine($"[Coord] ───────────────────────────────────────────────────────────");
                        Console.WriteLine($"[Coord] Calculation: {rangeTextLength} chars × 12px = {calculatedWidth2}px");
                    }

                    // Calculate character-based estimate as a sanity check
                    int charBasedEstimate2 = rangeTextLength * 12; // 12 pixels per character
                    int charBasedMax2 = (int)(charBasedEstimate2 * 1.1); // Allow 10% padding for safety

                    // Use the minimum of calculated width and character-based max to prevent oversized widths
                    // This helps when Method 2 includes extra spacing or formatting
                    if (calculatedWidth2 > charBasedMax2)
                    {
                        Console.WriteLine($"[Coord] WARNING: Method 2 calculated width ({calculatedWidth2}) exceeds character-based max ({charBasedMax2}), capping to max");
                        calculatedWidth2 = charBasedMax2;
                    }

                    // Final validation - if still too large, cap it to base estimate
                    if (calculatedWidth2 > maxReasonableWidth)
                    {
                        Console.WriteLine($"[Coord] WARNING: Calculated width ({calculatedWidth2}) exceeds max reasonable ({maxReasonableWidth}), capping to character-based estimate");
                        calculatedWidth2 = charBasedEstimate2;
                    }

                    width = calculatedWidth2;

                    // Use the maximum height
                    height = Math.Max(startHeight, endHeight);
                    if (rangeHeight > 0) height = Math.Max(height, rangeHeight);

                    Console.WriteLine($"[Coord] Calculated from start/end: {width}x{height}");
                }

                // Method 3: If still no valid width, measure actual character width using "ی"
                if (width <= 0)
                {
                    try
                    {
                        Console.WriteLine($"[Coord] Method 3: Measuring character width using 'ی'=======>>>>>>");
                        string text = range.Text ?? "";
                        int textLength = text.Length;

                        if (textLength > 0)
                        {
                            // Create a temporary range with the character "ی" to measure its width
                            var measureRange = range.Duplicate;
                            measureRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);

                            // Try to find "ی" in the document to measure, or use the first character of the range
                            // First, try to measure using the first character of the actual range
                            var firstCharRange = range.Duplicate;
                            firstCharRange.SetRange(firstCharRange.Start, firstCharRange.Start + 1);

                            int charLeft = 0, charTop = 0, charWidth = 0, charHeight = 0;
                            _app.ActiveWindow.GetPoint(out charLeft, out charTop, out charWidth, out charHeight, firstCharRange);

                            if (charWidth > 0)
                            {
                                // Use the measured character width
                                width = charWidth * textLength;
                                Console.WriteLine($"[Coord] Measured from first char: charWidth={charWidth}, textLength={textLength}, totalWidth={width}");
                            }
                            else
                            {
                                // Fallback: Try to find and measure "ی" character in the document
                                var doc = _app.ActiveDocument;
                                if (doc != null)
                                {
                                    var findRange = doc.Range(1, 1);
                                    findRange.Find.ClearFormatting();
                                    findRange.Find.Text = "ی";

                                    if (findRange.Find.Execute())
                                    {
                                        // Found "ی", measure its width
                                        int yehLeft = 0, yehTop = 0, yehWidth = 0, yehHeight = 0;
                                        _app.ActiveWindow.GetPoint(out yehLeft, out yehTop, out yehWidth, out yehHeight, findRange);

                                        if (yehWidth > 0)
                                        {
                                            width = yehWidth * textLength;
                                            Console.WriteLine($"[Coord] Measured from 'ی' character: yehWidth={yehWidth}, textLength={textLength}, totalWidth={width}");
                                        }
                                    }
                                }
                            }

                            // If still no width, use font-based estimation
                            if (width <= 0)
                            {
                                float fontSize = range.Font.Size;
                                // Estimate: font size in points * pixels per point * character count
                                // For Arabic, characters are typically 0.6-0.8x the font size in width
                                // At 96 DPI, 1 point = 1.33 pixels
                                double pixelsPerPoint = 1.33;
                                double charWidthRatio = 0.7; // Arabic characters are about 70% of font size
                                double estimatedWidth = fontSize * pixelsPerPoint * charWidthRatio * textLength;

                                width = (int)Math.Max(estimatedWidth, textLength * 8); // Minimum 8 pixels per char

                                Console.WriteLine($"[Coord] Estimated from font size: fontSize={fontSize}, textLength={textLength}, estimatedWidth={width}");
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[Coord] Error in fallback calculation: {ex.Message}");
                    }
                }

                // Final fallback: simple character-based estimation
                if (width <= 0)
                {
                    Console.WriteLine($"Final fallback=======>>>>>>");
                    int textLength = range.Text?.Length ?? 0;
                    width = Math.Max(textLength * 12, 30); // 12 pixels per char, minimum 30
                    Console.WriteLine($"[Coord] Final fallback estimation: {width} (text length: {textLength})");
                }

                if (height <= 0)
                {
                    height = 20;
                    Console.WriteLine($"[Coord] Using default height: {height}");
                }

                Console.WriteLine($"[Coord] Final Range '{range.Text?.Trim()}': Screen({left},{top}) Size({width}x{height})");
                
                return new System.Windows.Rect(left, top, width, height);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Coord] ERROR: {ex.Message}");
                Console.WriteLine($"[Coord] Stack: {ex.StackTrace}");
                return System.Windows.Rect.Empty;
            }
        }
    }
}
