using System;
using Microsoft.Win32;

namespace ServiceLauncher
{
    /// <summary>
    /// Helper class to register/unregister the ebanah:// URL protocol
    /// </summary>
    public static class UrlProtocolHelper
    {
        private const string ProtocolName = "ebanah";
        private const string ProtocolDescription = "URL:Ebanah Protocol";

        /// <summary>
        /// Checks if the URL protocol is registered
        /// </summary>
        public static bool IsProtocolRegistered()
        {
            try
            {
                using var key = Registry.CurrentUser.OpenSubKey($@"Software\Classes\{ProtocolName}");
                return key != null;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// Registers the ebanah:// URL protocol for the current user
        /// </summary>
        public static bool RegisterProtocol()
        {
            try
            {
                string exePath = System.Diagnostics.Process.GetCurrentProcess().MainModule?.FileName 
                    ?? AppDomain.CurrentDomain.BaseDirectory + "Duraid.exe";

                Console.WriteLine($"[UrlProtocol] Registering protocol with exe: {exePath}");

                // Create the protocol key
                using var protocolKey = Registry.CurrentUser.CreateSubKey($@"Software\Classes\{ProtocolName}");
                protocolKey.SetValue("", ProtocolDescription);
                protocolKey.SetValue("URL Protocol", "");

                // Set the default icon
                using var iconKey = protocolKey.CreateSubKey("DefaultIcon");
                iconKey.SetValue("", $"\"{exePath}\",0");

                // Set the shell command
                using var shellKey = protocolKey.CreateSubKey(@"shell\open\command");
                shellKey.SetValue("", $"\"{exePath}\" \"%1\"");

                Console.WriteLine("[UrlProtocol] Protocol registered successfully");
                return true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[UrlProtocol] Failed to register protocol: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Unregisters the ebanah:// URL protocol
        /// </summary>
        public static bool UnregisterProtocol()
        {
            try
            {
                Registry.CurrentUser.DeleteSubKeyTree($@"Software\Classes\{ProtocolName}", false);
                Console.WriteLine("[UrlProtocol] Protocol unregistered successfully");
                return true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[UrlProtocol] Failed to unregister protocol: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Ensures the protocol is registered (registers if not already)
        /// </summary>
        public static void EnsureProtocolRegistered()
        {
            if (!IsProtocolRegistered())
            {
                Console.WriteLine("[UrlProtocol] Protocol not registered, registering now...");
                RegisterProtocol();
            }
            else
            {
                Console.WriteLine("[UrlProtocol] Protocol already registered");
            }
        }
    }
}

