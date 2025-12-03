using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Text.Json;
using System.Threading.Tasks;
using System.Web;

namespace ServiceLauncher
{
    public class DeepLinkHandler
    {
        private static readonly HttpClient _httpClient = new HttpClient();
        private const string API_BASE_URL = "https://ebana.abark.com.pk";

        public event EventHandler<AuthSuccessEventArgs>? AuthSuccess;
        public event EventHandler<string>? AuthError;

        public class AuthSuccessEventArgs : EventArgs
        {
            public string? Token { get; set; }
            public string? UserName { get; set; }
            public string? Email { get; set; }
        }

        public async Task ProcessDeepLinkAsync(string url)
        {
            Console.WriteLine($"[DeepLink] Processing URL: {url}");

            try
            {
                // Parse the URL: ebanah://auth?token=xxx
                if (!url.StartsWith("ebanah://", StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("[DeepLink] Invalid scheme, expected 'ebanah://'");
                    return;
                }

                // Extract path and query
                // Handle ebanah://auth/?accessToken=xxx&refreshToken=yyy
                var uri = new Uri(url.Replace("ebanah://", "http://localhost/"));

                // Get path from AbsolutePath (e.g., "/auth/" -> "auth")
                var path = uri.AbsolutePath.Trim('/').Split('/')[0];
                if (string.IsNullOrEmpty(path))
                {
                    path = uri.Host; // Fallback
                }

                var query = HttpUtility.ParseQueryString(uri.Query);

                Console.WriteLine($"[DeepLink] Path: '{path}'");
                Console.WriteLine($"[DeepLink] Query: '{uri.Query}'");

                if (path.Equals("auth", StringComparison.OrdinalIgnoreCase))
                {
                    // Support both "token" and "accessToken" parameters
                    var token = query["accessToken"] ?? query["token"];
                    var refreshToken = query["refreshToken"];

                    Console.WriteLine($"[DeepLink] AccessToken found: {!string.IsNullOrEmpty(token)}");
                    Console.WriteLine($"[DeepLink] RefreshToken found: {!string.IsNullOrEmpty(refreshToken)}");

                    // Save refresh token if provided
                    if (!string.IsNullOrEmpty(refreshToken))
                    {
                        Settings.Default.RefreshToken = refreshToken;
                        Settings.Default.Save();
                    }

                    if (!string.IsNullOrEmpty(token))
                    {
                        Console.WriteLine($"[DeepLink] Token received: {token.Substring(0, Math.Min(10, token.Length))}...");
                        Console.WriteLine($"[DeepLink] AuthSuccess event has {(AuthSuccess != null ? "subscribers" : "NO subscribers")}");
                        await VerifyTokenAsync(token);
                    }
                    else
                    {
                        Console.WriteLine("[DeepLink] No token in auth callback");
                        AuthError?.Invoke(this, "No authentication token received");
                    }
                }
                else
                {
                    Console.WriteLine($"[DeepLink] Unknown path: {path}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[DeepLink] Error processing deep link: {ex.Message}");
                AuthError?.Invoke(this, ex.Message);
            }
        }

        private async Task VerifyTokenAsync(string token)
        {
            try
            {
                // Store token for later use
                Settings.Default.AccessToken = token;
                Settings.Default.Save();

                // Verify token with the server
                var request = new HttpRequestMessage(HttpMethod.Get, $"{API_BASE_URL}/api/auth/verify");
                request.Headers.Add("Authorization", $"Bearer {token}");

                var response = await _httpClient.SendAsync(request);

                if (response.IsSuccessStatusCode)
                {
                    var json = await response.Content.ReadAsStringAsync();
                    Console.WriteLine($"[DeepLink] Token verified successfully");

                    // Parse user info from response
                    var userInfo = JsonSerializer.Deserialize<UserInfoResponse>(json, new JsonSerializerOptions
                    {
                        PropertyNameCaseInsensitive = true
                    });

                    Settings.Default.UserName = userInfo?.Name ?? userInfo?.Email ?? "User";
                    Settings.Default.UserEmail = userInfo?.Email ?? "";
                    Settings.Default.IsLoggedIn = true;
                    Settings.Default.Save();

                    Console.WriteLine($"[DeepLink] Invoking AuthSuccess event...");
                    System.Windows.MessageBox.Show($"Auth Success! User: {userInfo?.Name ?? userInfo?.Email ?? "Unknown"}", "AuthSuccess Debug");
                    AuthSuccess?.Invoke(this, new AuthSuccessEventArgs
                    {
                        Token = token,
                        UserName = userInfo?.Name,
                        Email = userInfo?.Email
                    });
                    Console.WriteLine($"[DeepLink] AuthSuccess event invoked");
                }
                else
                {
                    Console.WriteLine($"[DeepLink] Token verification failed: {response.StatusCode}");

                    // Even if verification fails, proceed with the token (offline mode)
                    Settings.Default.IsLoggedIn = true;
                    Settings.Default.Save();

                    AuthSuccess?.Invoke(this, new AuthSuccessEventArgs
                    {
                        Token = token
                    });
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[DeepLink] Token verification error: {ex.Message}");

                // Proceed anyway (offline mode)
                Settings.Default.IsLoggedIn = true;
                Settings.Default.Save();

                AuthSuccess?.Invoke(this, new AuthSuccessEventArgs
                {
                    Token = token
                });
            }
        }

        private class UserInfoResponse
        {
            public string? Name { get; set; }
            public string? Email { get; set; }
            public string? Id { get; set; }
        }
    }
}

