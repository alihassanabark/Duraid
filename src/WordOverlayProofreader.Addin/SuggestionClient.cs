using System;
using System.Collections.Generic;
using System.IO;
using System.Net.WebSockets;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization; // Using standard .NET Framework serializer for simplicity

namespace WordOverlayProofreader.Addin
{
    public class SuggestionClient : IDisposable
    {
        private ClientWebSocket _ws;
        private const string ApiUrl = "wss://arabicdemo.abark.tech/ws/analyze";
        private bool _isFirstChunk = true;
        private string _currentRequestId;

        // *** MOCK MODE - Set to true when NLP service is down ***
        private const bool USE_MOCK_DATA = false;
        private const int MOCK_CHUNK_DELAY_MS = 500; // Delay between chunks to simulate streaming

        // Fallback static tokens (used when user is not logged in)
        private const string FallbackAccessToken = "6c640104b56419ccfe17becd076521120445063cf4c9c6c30a60da45f89ec259fe74f46372279c505237f98db5230273fadee9fb5ea18924fa1a5b9f40b3dc92249933afc7e531a735216dddd9e1c17f9a5e9f515432e9a1a1c615c89924843acda8c5e570ff053a770bf467e348063d167ed90955946a000bf089ea5db683c5dbcbac2767049e4d7a57a6e2f074223624b822650677718e2d43c5055d12750c796bd9953ed810847356cf2e2ce70d0d8f1d0604946e90cc5cb649deeb7ff7a075d75e2a9bf3cb448312401a924bf413";
        private const string FallbackRefreshToken = "2ae62ce9f3c5834f126db18886ac7f4f965b80e4627b4d5d5b6a5f847360890126fe46e4b53eabf69588bcacfee06cfcaa8a8b4a3d0b1fefa19a4a5956714c63";

        /// <summary>
        /// Fired when suggestions are received (for each streaming chunk).
        /// </summary>
        public event EventHandler<SuggestionChunkEventArgs> SuggestionsReceived;

        private static (string accessToken, string refreshToken) GetTokens()
        {
            try
            {
                var appDataPath = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                var settingsPath = Path.Combine(appDataPath, "Duraid", "settings.json");

                if (File.Exists(settingsPath))
                {
                    var json = File.ReadAllText(settingsPath);
                    var serializer = new JavaScriptSerializer();
                    var settings = serializer.Deserialize<Dictionary<string, object>>(json);

                    var accessToken = settings.ContainsKey("AccessToken") ? settings["AccessToken"]?.ToString() ?? "" : "";
                    var refreshToken = settings.ContainsKey("RefreshToken") ? settings["RefreshToken"]?.ToString() ?? "" : "";

                    if (!string.IsNullOrEmpty(accessToken))
                    {
                        Console.WriteLine("[SuggestionClient] Using tokens from settings (AccessToken: True, RefreshToken: " + !string.IsNullOrEmpty(refreshToken) + ")");
                        return (accessToken, refreshToken);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("[SuggestionClient] Error loading tokens: " + ex.Message);
            }

            // Fallback to static tokens
            Console.WriteLine("[SuggestionClient] No user tokens found, using fallback static tokens");
            return (FallbackAccessToken, FallbackRefreshToken);
        }

        public async Task ScanAsync(string text)
        {
            try
            {
                // Reset first chunk flag for new request
                _isFirstChunk = true;
                _currentRequestId = Guid.NewGuid().ToString().Substring(0, 8);

                Console.WriteLine("[SuggestionClient] ScanAsync called with " + text.Length + " chars, requestId: " + _currentRequestId);

                // *** USE MOCK DATA IF ENABLED ***
                if (USE_MOCK_DATA)
                {
                    Console.WriteLine("[SuggestionClient] MOCK MODE ENABLED - Using static corrections");
                    _ = SimulateMockStreaming();
                    return;
                }

                var tokens = GetTokens();
                var accessToken = tokens.accessToken;
                var refreshToken = tokens.refreshToken;

                if (_ws == null || _ws.State != WebSocketState.Open)
                {
                    Console.WriteLine("[SuggestionClient] Connecting to " + ApiUrl + "...");
                    _ws = new ClientWebSocket();
                    _ws.Options.SetRequestHeader("Authorization", "Bearer " + accessToken);
                    await _ws.ConnectAsync(new Uri(ApiUrl), CancellationToken.None);
                    Console.WriteLine("[SuggestionClient] Connected to AI server");
                    _ = ReceiveLoop();
                }

                var request = new
                {
                    text = text,
                    requestId = _currentRequestId,
                    accessToken = accessToken,
                    refreshToken = refreshToken
                };

                var serializer = new JavaScriptSerializer();
                var json = serializer.Serialize(request);
                Console.WriteLine("[SuggestionClient] Sending request: " + json.Substring(0, Math.Min(100, json.Length)) + "...");
                var bytes = Encoding.UTF8.GetBytes(json);
                await _ws.SendAsync(new ArraySegment<byte>(bytes), WebSocketMessageType.Text, true, CancellationToken.None);
                Console.WriteLine("[SuggestionClient] Request sent, waiting for streaming response...");
            }
            catch (Exception ex)
            {
                Console.WriteLine("[SuggestionClient] Error scanning text: " + ex.Message);
                System.Diagnostics.Debug.WriteLine("Error scanning text: " + ex.Message);
                throw;
            }
        }

        private async Task SimulateMockStreaming()
        {
            var chunks = GetMockChunks();

            foreach (var chunk in chunks)
            {
                bool isFirst = _isFirstChunk;
                _isFirstChunk = false;

                Console.WriteLine("\n[SuggestionClient] ===== MOCK CHUNK (isFirst: " + isFirst + ") =====");
                Console.WriteLine("[SuggestionClient] Sending " + chunk.Count + " suggestions");

                if (SuggestionsReceived != null)
                {
                    SuggestionsReceived(this, new SuggestionChunkEventArgs
                    {
                        Suggestions = chunk,
                        IsFirstChunk = isFirst,
                        RequestId = _currentRequestId ?? ""
                    });
                }

                // Simulate streaming delay between chunks
                await Task.Delay(MOCK_CHUNK_DELAY_MS);
            }

            Console.WriteLine("[SuggestionClient] Mock streaming complete");
        }

        private List<List<Suggestion>> GetMockChunks()
        {
            return new List<List<Suggestion>>
            {
                // Chunk 1
                new List<Suggestion>
                {
                    new Suggestion { type = "spelling", text = "عصرٍ", suggestion = "عصر", from = 1716, to = 1720, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "جديدٍ", suggestion = "جديد", from = 1721, to = 1726, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" }
                },
                // Chunk 2
                new List<Suggestion>
                {
                    new Suggestion { type = "spelling", text = "عصرٍ", suggestion = "عصر", from = 1716, to = 1720, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "جديدٍ", suggestion = "جديد", from = 1721, to = 1726, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "عالمٍ", suggestion = "عالم", from = 2131, to = 2136, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "الأماني،", suggestion = "الأمان.", from = 2140, to = 2148, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "أنّ", suggestion = "أن", from = 2235, to = 2238, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "إسرافٍ", suggestion = "إسراف", from = 2399, to = 2405, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "أثرٌ", suggestion = "أثر", from = 2533, to = 2537, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" }
                },
                // Chunk 3 (final)
                new List<Suggestion>
                {
                    new Suggestion { type = "spelling", text = "عصرٍ", suggestion = "عصر", from = 1716, to = 1720, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "جديدٍ", suggestion = "جديد", from = 1721, to = 1726, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "عالمٍ", suggestion = "عالم", from = 2131, to = 2136, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "الأماني،", suggestion = "الأمان.", from = 2140, to = 2148, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "أنّ", suggestion = "أن", from = 2235, to = 2238, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "إسرافٍ", suggestion = "إسراف", from = 2399, to = 2405, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "أثرٌ", suggestion = "أثر", from = 2533, to = 2537, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "أحدًا.", suggestion = "أحدا.", from = 2657, to = 2663, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "بشعورٍ", suggestion = "بشعور", from = 2674, to = 2680, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "دائمٍ", suggestion = "دائم", from = 2681, to = 2686, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "قدوةً", suggestion = "قدوة", from = 2732, to = 2737, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" },
                    new Suggestion { type = "spelling", text = "حسنةً", suggestion = "حسنة", from = 2738, to = 2743, occurence = 0, id = Guid.NewGuid().ToString(), requestId = _currentRequestId ?? "" }
                }
            };
        }

        private async Task ReceiveLoop()
        {
            var buffer = new byte[1024 * 64]; // Larger buffer for big responses
            var messageBuilder = new StringBuilder();

            try
            {
                while (_ws.State == WebSocketState.Open)
                {
                    var result = await _ws.ReceiveAsync(new ArraySegment<byte>(buffer), CancellationToken.None);

                    if (result.MessageType == WebSocketMessageType.Close)
                    {
                        await _ws.CloseAsync(WebSocketCloseStatus.NormalClosure, string.Empty, CancellationToken.None);
                        break;
                    }

                    if (result.MessageType == WebSocketMessageType.Text)
                    {
                        var chunk = Encoding.UTF8.GetString(buffer, 0, result.Count);
                        messageBuilder.Append(chunk);

                        if (result.EndOfMessage)
                        {
                            var json = messageBuilder.ToString();
                            messageBuilder.Clear();

                            try
                            {
                                bool isFirst = _isFirstChunk;
                                _isFirstChunk = false;

                                Console.WriteLine("\n[SuggestionClient] ===== CHUNK RECEIVED (isFirst: " + isFirst + ") =====");
                                Console.WriteLine("[SuggestionClient] JSON length: " + json.Length + " chars");
                                Console.WriteLine("[SuggestionClient] ================================\n");

                                var serializer = new JavaScriptSerializer();
                                var suggestions = serializer.Deserialize<List<Suggestion>>(json) ?? new List<Suggestion>();

                                Console.WriteLine("[SuggestionClient] Parsed " + suggestions.Count + " suggestions (isFirstChunk: " + isFirst + ")");

                                // Always fire the event - first chunk stops loader, subsequent chunks update underlines
                                if (SuggestionsReceived != null)
                                {
                                    SuggestionsReceived(this, new SuggestionChunkEventArgs
                                    {
                                        Suggestions = suggestions,
                                        IsFirstChunk = isFirst,
                                        RequestId = _currentRequestId ?? ""
                                    });
                                }
                                Console.WriteLine("[SuggestionClient] Invoked SuggestionsReceived event with " + suggestions.Count + " suggestions");
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine("[SuggestionClient] Error parsing suggestions: " + ex.Message + "\nJSON: " + json);
                                System.Diagnostics.Debug.WriteLine("Error parsing suggestions: " + ex.Message + "\nJSON: " + json);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("ReceiveLoop error: " + ex.Message);
            }
        }

        public void Dispose()
        {
            if (_ws != null)
            {
                _ws.Dispose();
            }
        }
    }

    /// <summary>
    /// Event args for streaming suggestion chunks.
    /// </summary>
    public class SuggestionChunkEventArgs : EventArgs
    {
        public List<Suggestion> Suggestions { get; set; }
        public bool IsFirstChunk { get; set; }
        public string RequestId { get; set; }

        public SuggestionChunkEventArgs()
        {
            Suggestions = new List<Suggestion>();
            RequestId = "";
        }
    }

    public class Suggestion
    {
        public string type { get; set; }
        public string text { get; set; }
        public string suggestion { get; set; }
        public int from { get; set; }
        public int to { get; set; }
        public int occurence { get; set; }
        public string id { get; set; }
        public string requestId { get; set; }
    }
}
