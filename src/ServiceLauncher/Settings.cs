using System;
using System.IO;
using System.Text.Json;

namespace ServiceLauncher
{
    /// <summary>
    /// Application settings stored in a JSON file
    /// </summary>
    public class Settings
    {
        private static Settings? _default;
        private static readonly string SettingsPath;

        static Settings()
        {
            var appDataPath = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            var duraidFolder = Path.Combine(appDataPath, "Duraid");
            Directory.CreateDirectory(duraidFolder);
            SettingsPath = Path.Combine(duraidFolder, "settings.json");
        }

        public static Settings Default
        {
            get
            {
                if (_default == null)
                {
                    _default = Load();
                }
                return _default;
            }
        }

        // User authentication
        public string AccessToken { get; set; } = "";
        public string RefreshToken { get; set; } = "";
        public string UserName { get; set; } = "";
        public string UserEmail { get; set; } = "";
        public bool IsLoggedIn { get; set; } = false;
        public DateTime? TokenExpiry { get; set; }

        // App settings
        public bool StartWithWindows { get; set; } = false;
        public bool MinimizeToTray { get; set; } = true;
        public string Language { get; set; } = "en";

        public void Save()
        {
            try
            {
                var json = JsonSerializer.Serialize(this, new JsonSerializerOptions
                {
                    WriteIndented = true
                });
                File.WriteAllText(SettingsPath, json);
                Console.WriteLine($"[Settings] Saved to {SettingsPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Settings] Error saving: {ex.Message}");
            }
        }

        private static Settings Load()
        {
            try
            {
                if (File.Exists(SettingsPath))
                {
                    var json = File.ReadAllText(SettingsPath);
                    var settings = JsonSerializer.Deserialize<Settings>(json);
                    if (settings != null)
                    {
                        Console.WriteLine($"[Settings] Loaded from {SettingsPath}");
                        return settings;
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Settings] Error loading: {ex.Message}");
            }

            Console.WriteLine("[Settings] Using default settings");
            return new Settings();
        }

        public void Logout()
        {
            AccessToken = "";
            RefreshToken = "";
            UserName = "";
            UserEmail = "";
            IsLoggedIn = false;
            TokenExpiry = null;
            Save();
        }
    }
}

