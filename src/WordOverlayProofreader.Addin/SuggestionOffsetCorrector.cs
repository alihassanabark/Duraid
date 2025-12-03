using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace WordOverlayProofreader.Addin
{
    /// <summary>
    /// Advanced suggestion offset corrector with Arabic-aware matching.
    /// Ported from TipTap implementation for accurate text positioning.
    /// </summary>
    public class SuggestionOffsetCorrector
    {
        private const int SEARCH_WINDOW = 10;
        private const double MIN_SIMILARITY = 0.75;
        private const double EXACT_BOOST = 0.25;
        private const double PROXIMITY_WEIGHT = 0.6;
        private const double SIMILARITY_WEIGHT = 0.4;

        public static List<Suggestion> CorrectSuggestions(List<Suggestion> suggestions, string documentText)
        {
            if (suggestions == null || suggestions.Count == 0 || string.IsNullOrEmpty(documentText))
                return suggestions ?? new List<Suggestion>();

            var correctedSuggestions = new List<Suggestion>();
            var occurrenceTracker = new Dictionary<string, int>();
            
            // Build position mapping for accurate normalized-to-original conversion
            var positionMap = BuildPositionMap(documentText);

            foreach (var suggestion in suggestions)
            {
                try
                {
                    var corrected = CorrectSingleSuggestion(suggestion, documentText, occurrenceTracker, positionMap);
                    if (corrected != null)
                    {
                        correctedSuggestions.Add(corrected);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("[OffsetCorrector] Error correcting suggestion '" + suggestion.text + "': " + ex.Message);
                    correctedSuggestions.Add(suggestion);
                }
            }

            return correctedSuggestions;
        }

        private static Suggestion CorrectSingleSuggestion(Suggestion original, string docText, 
            Dictionary<string, int> occurrenceTracker, PositionMap positionMap)
        {
            if (string.IsNullOrEmpty(original.text))
                return original;

            var searchText = ArabicTextNormalizer.Normalize(original.text);
            var normalizedDoc = positionMap.NormalizedText;

            var key = searchText.ToLower();
            if (!occurrenceTracker.ContainsKey(key))
                occurrenceTracker[key] = 0;
            occurrenceTracker[key]++;
            var targetOccurrence = occurrenceTracker[key];

            int centerPos = original.from > 0 ? original.from : (original.to > 0 ? original.to : 0);
            
            // Convert center position to normalized space
            int normalizedCenter = positionMap.OriginalToNormalized(centerPos);
            
            // Try exact whole-word match first
            var match = FindBestMatch(normalizedDoc, searchText, original.text, normalizedCenter, SEARCH_WINDOW);

            if (match != null)
            {
                var actualFrom = positionMap.NormalizedToOriginal(match.Start);
                var actualTo = positionMap.NormalizedToOriginal(match.End);

                Console.WriteLine("[OffsetCorrector] '" + original.text + "' corrected: " + original.from + "-" + original.to + " → " + actualFrom + "-" + actualTo + " (match type: " + (match.IsExact ? "exact" : "fuzzy") + ")");

                return new Suggestion
                {
                    id = original.id,
                    type = original.type,
                    text = original.text,
                    suggestion = original.suggestion,
                    from = actualFrom,
                    to = actualTo,
                    occurence = targetOccurrence,
                    requestId = original.requestId
                };
            }

            // Fallback: global whole-word search with occurrence tracking
            var globalMatch = FindNthOccurrenceWholeWord(normalizedDoc, searchText, original.text, targetOccurrence);
            if (globalMatch != null)
            {
                var actualFrom = positionMap.NormalizedToOriginal(globalMatch.Start);
                var actualTo = positionMap.NormalizedToOriginal(globalMatch.End);

                Console.WriteLine("[OffsetCorrector] '" + original.text + "' found via global search: " + actualFrom + "-" + actualTo);

                return new Suggestion
                {
                    id = original.id,
                    type = original.type,
                    text = original.text,
                    suggestion = original.suggestion,
                    from = actualFrom,
                    to = actualTo,
                    occurence = targetOccurrence,
                    requestId = original.requestId
                };
            }

            Console.WriteLine("[OffsetCorrector] '" + original.text + "' could not be matched, using original offsets");
            return original;
        }

        private static MatchResult FindBestMatch(string text, string normalizedPattern, string rawPattern, int centerPos, int window)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(normalizedPattern))
                return null;

            int searchStart = Math.Max(0, centerPos - window);
            int searchEnd = Math.Min(text.Length, centerPos + window + normalizedPattern.Length);

            if (searchStart >= text.Length || searchEnd <= searchStart)
                return null;

            string windowText = text.Substring(searchStart, searchEnd - searchStart);
            var candidates = new List<MatchCandidate>();

            // 1) Try exact whole-word matches first
            var exactRegex = BuildWholeWordRegex(rawPattern);
            if (exactRegex != null)
            {
                var matches = exactRegex.Matches(windowText);
                foreach (Match m in matches)
                {
                    int matchStart = searchStart + m.Index;
                    int matchEnd = matchStart + m.Length;
                    
                    double proximity = 1.0 - Math.Min(1.0, Math.Abs((matchStart + matchEnd) / 2.0 - centerPos) / Math.Max(1, window));
                    double score = EXACT_BOOST + PROXIMITY_WEIGHT * proximity + SIMILARITY_WEIGHT * 1.0;

                    candidates.Add(new MatchCandidate
                    {
                        Start = matchStart,
                        End = matchEnd,
                        Score = score,
                        IsExact = true
                    });
                }
            }

            // Also try simple substring match if regex didn't find anything
            if (candidates.Count == 0)
            {
                int exactPos = text.IndexOf(normalizedPattern, searchStart, searchEnd - searchStart, StringComparison.OrdinalIgnoreCase);
                if (exactPos >= 0)
                {
                    double proximity = 1.0 - Math.Min(1.0, Math.Abs(exactPos - centerPos) / (double)Math.Max(1, window));
                    double score = EXACT_BOOST + PROXIMITY_WEIGHT * proximity + SIMILARITY_WEIGHT * 1.0;

                    candidates.Add(new MatchCandidate
                    {
                        Start = exactPos,
                        End = exactPos + normalizedPattern.Length,
                        Score = score,
                        IsExact = true
                    });
                }
            }

            // 2) Fuzzy matching if no exact matches found
            if (candidates.Count == 0)
            {
                int patternLen = normalizedPattern.Length;
                int fuzzPad = Math.Min(2, (int)(patternLen * 0.15));
                int minLen = Math.Max(1, patternLen - fuzzPad);
                int maxLen = Math.Min(windowText.Length, patternLen + fuzzPad);

                for (int len = minLen; len <= maxLen; len++)
                {
                    for (int i = 0; i + len <= windowText.Length; i++)
                    {
                        var chunk = windowText.Substring(i, len);

                        // Quick first-char check to skip obviously different chunks
                        if (chunk.Length > 0 && normalizedPattern.Length > 0 &&
                            !char.ToLowerInvariant(chunk[0]).Equals(char.ToLowerInvariant(normalizedPattern[0])))
                            continue;

                        var chunkNormalized = ArabicTextNormalizer.Normalize(chunk);
                        double similarity = CalculateSimilarity(normalizedPattern, chunkNormalized);
                        
                        if (similarity >= MIN_SIMILARITY)
                        {
                            int matchStart = searchStart + i;
                            double proximity = 1.0 - Math.Min(1.0, Math.Abs((matchStart + matchStart + len) / 2.0 - centerPos) / Math.Max(1, window));
                            double score = PROXIMITY_WEIGHT * proximity + SIMILARITY_WEIGHT * similarity;

                            candidates.Add(new MatchCandidate
                            {
                                Start = matchStart,
                                End = matchStart + len,
                                Score = score,
                                IsExact = false
                            });
                        }
                    }
                }
            }

            if (candidates.Count == 0)
                return null;

            // Pick best: highest score, prefer exact, then closest to center
            var best = candidates.OrderByDescending(c => c.Score)
                                 .ThenByDescending(c => c.IsExact)
                                 .ThenBy(c => Math.Abs((c.Start + c.End) / 2 - centerPos))
                                 .First();

            return new MatchResult { Start = best.Start, End = best.End, IsExact = best.IsExact };
        }

        private static MatchResult FindNthOccurrenceWholeWord(string text, string normalizedPattern, string rawPattern, int n)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(normalizedPattern) || n < 1)
                return null;

            // Try whole-word regex first
            var regex = BuildWholeWordRegex(rawPattern);
            if (regex != null)
            {
                int currentOccurrence = 0;
                var matches = regex.Matches(text);
                foreach (Match m in matches)
                {
                    currentOccurrence++;
                    if (currentOccurrence == n)
                    {
                        return new MatchResult { Start = m.Index, End = m.Index + m.Length, IsExact = true };
                    }
                }
            }

            // Fallback to simple substring search
            int occurrenceCount = 0;
            int searchPos = 0;

            while (searchPos < text.Length)
            {
                int found = text.IndexOf(normalizedPattern, searchPos, StringComparison.OrdinalIgnoreCase);
                if (found < 0)
                    break;

                occurrenceCount++;
                if (occurrenceCount == n)
                {
                    return new MatchResult { Start = found, End = found + normalizedPattern.Length, IsExact = false };
                }

                searchPos = found + 1;
            }

            return null;
        }

        /// <summary>
        /// Builds a whole-word regex with Unicode support for Arabic text.
        /// </summary>
        private static Regex BuildWholeWordRegex(string pattern)
        {
            if (string.IsNullOrEmpty(pattern))
                return null;

            try
            {
                // Escape special regex characters
                string escaped = Regex.Escape(pattern);
                
                // Try different word boundary patterns (from most strict to least)
                string[] patterns = new[]
                {
                    @"(?<![^\s\p{P}])(" + escaped + @")(?![^\s\p{P}])",  // Word boundaries with punctuation
                    @"(?:^|\s|\p{P})(" + escaped + @")(?=$|\s|\p{P})",   // Start/end or whitespace/punctuation
                    @"(" + escaped + @")"                                 // Simple match (fallback)
                };

                foreach (var p in patterns)
                {
                    try
                    {
                        return new Regex(p, RegexOptions.IgnoreCase | RegexOptions.Compiled);
                    }
                    catch
                    {
                        // Try next pattern
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("[OffsetCorrector] Error building regex for '" + pattern + "': " + ex.Message);
            }

            return null;
        }

        private static double CalculateSimilarity(string s1, string s2)
        {
            if (string.IsNullOrEmpty(s1) && string.IsNullOrEmpty(s2))
                return 1.0;

            if (string.IsNullOrEmpty(s1) || string.IsNullOrEmpty(s2))
                return 0.0;

            int distance = LevenshteinDistance(s1, s2);
            int maxLen = Math.Max(s1.Length, s2.Length);
            return 1.0 - (double)distance / Math.Max(1, maxLen);
        }

        /// <summary>
        /// Optimized Levenshtein distance using single array (like TipTap implementation).
        /// </summary>
        private static int LevenshteinDistance(string s1, string s2)
        {
            int m = s1.Length;
            int n = s2.Length;
            
            if (m == 0) return n;
            if (n == 0) return m;

            int[] dp = new int[n + 1];
            for (int j = 0; j <= n; j++)
                dp[j] = j;

            for (int i = 1; i <= m; i++)
            {
                int prev = dp[0];
                dp[0] = i;
                
                for (int j = 1; j <= n; j++)
                {
                    int tmp = dp[j];
                    if (s1[i - 1] == s2[j - 1])
                    {
                        dp[j] = prev;
                    }
                    else
                    {
                        dp[j] = Math.Min(Math.Min(prev + 1, dp[j] + 1), dp[j - 1] + 1);
                    }
                    prev = tmp;
                }
            }

            return dp[n];
        }

        /// <summary>
        /// Builds a character-by-character position mapping between original and normalized text.
        /// This provides accurate position conversion instead of ratio-based estimation.
        /// </summary>
        private static PositionMap BuildPositionMap(string original)
        {
            var normalizedBuilder = new StringBuilder();
            var originalToNormalized = new List<int>();
            var normalizedToOriginal = new List<int>();

            for (int i = 0; i < original.Length; i++)
            {
                char c = original[i];
                string normalized = ArabicTextNormalizer.NormalizeChar(c);
                
                originalToNormalized.Add(normalizedBuilder.Length);
                
                foreach (char nc in normalized)
                {
                    normalizedToOriginal.Add(i);
                    normalizedBuilder.Append(nc);
                }
            }
            
            // Add end position
            originalToNormalized.Add(normalizedBuilder.Length);
            normalizedToOriginal.Add(original.Length);

            return new PositionMap
            {
                OriginalText = original,
                NormalizedText = normalizedBuilder.ToString(),
                OrigToNorm = originalToNormalized,
                NormToOrig = normalizedToOriginal
            };
        }

        private class PositionMap
        {
            public string OriginalText { get; set; }
            public string NormalizedText { get; set; }
            public List<int> OrigToNorm { get; set; }
            public List<int> NormToOrig { get; set; }

            public PositionMap()
            {
                OriginalText = "";
                NormalizedText = "";
                OrigToNorm = new List<int>();
                NormToOrig = new List<int>();
            }

            public int OriginalToNormalized(int origPos)
            {
                if (origPos < 0) return 0;
                if (origPos >= OrigToNorm.Count) return NormalizedText.Length;
                return OrigToNorm[origPos];
            }

            public int NormalizedToOriginal(int normPos)
            {
                if (normPos < 0) return 0;
                if (normPos >= NormToOrig.Count) return OriginalText.Length;
                return NormToOrig[normPos];
            }
        }

        private class MatchCandidate
        {
            public int Start { get; set; }
            public int End { get; set; }
            public double Score { get; set; }
            public bool IsExact { get; set; }
        }

        private class MatchResult
        {
            public int Start { get; set; }
            public int End { get; set; }
            public bool IsExact { get; set; }
        }
    }

    /// <summary>
    /// Arabic text normalizer for fuzzy matching.
    /// Removes diacritics and unifies character variants.
    /// </summary>
    public static class ArabicTextNormalizer
    {
        private static readonly Regex ArabicDiacritics = new Regex(@"[\u064B-\u0652\u0670\u0640]", RegexOptions.Compiled);

        public static string Normalize(string text)
        {
            if (string.IsNullOrEmpty(text))
                return text;

            text = ArabicDiacritics.Replace(text, "");

            text = text.Replace("أ", "ا")
                       .Replace("إ", "ا")
                       .Replace("آ", "ا");

            text = text.Replace("ى", "ي");
            text = text.Replace("ة", "ه");

            return text;
        }

        /// <summary>
        /// Normalizes a single character, returning empty string if it should be removed.
        /// Used for building accurate position maps.
        /// </summary>
        public static string NormalizeChar(char c)
        {
            // Remove diacritics (tashkeel + tatweel)
            if ((c >= '\u064B' && c <= '\u0652') || c == '\u0670' || c == '\u0640')
                return "";

            // Normalize alef variants
            if (c == 'أ' || c == 'إ' || c == 'آ')
                return "ا";

            // Normalize yaa
            if (c == 'ى')
                return "ي";

            // Normalize taa marbuta
            if (c == 'ة')
                return "ه";

            return c.ToString();
        }
    }
}
