using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Word = Microsoft.Office.Interop.Word;

namespace WordOverlayProofreader.Addin
{
    /// <summary>
    /// Console application to test the add-in functionality without VSTO
    /// </summary>
    class Program
    {
        [DllImport("kernel32.dll")]
        private static extern bool AllocConsole();

        [DllImport("kernel32.dll")]
        private static extern bool FreeConsole();

        [DllImport("kernel32.dll")]
        private static extern IntPtr GetConsoleWindow();

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        private const int SW_HIDE = 0;

        /// <summary>
        /// Waits for Word to become available and then connects to it
        /// </summary>
        private static async Task WaitForWordAndConnect()
        {
            const int retryIntervalMs = 2000; // Check every 2 seconds
            const int maxRetries = 300; // Wait up to 10 minutes (300 * 2 seconds)
            
            for (int retry = 0; retry < maxRetries; retry++)
            {
                await Task.Delay(retryIntervalMs);
                
                try
                {
                    Word.Application wordApp = (Word.Application)System.Runtime.InteropServices.Marshal.GetActiveObject("Word.Application");
                    Console.WriteLine($"[WordService] Word detected after {retry * retryIntervalMs / 1000} seconds, connecting...");
                    
                    // Create add-in instance
                    var addIn = new ThisAddIn();
                    addIn.Application = wordApp;
                    
                    // Initialize
                    addIn.ThisAddIn_Startup(null, EventArgs.Empty);
                    
                    Console.WriteLine("[WordService] Add-in initialized successfully");
                    
                    // Keep running until process is terminated
                    await Task.Delay(Timeout.Infinite);
                    return;
                }
                catch
                {
                    // Word still not available, continue waiting
                    if (retry % 15 == 0) // Log every 30 seconds
                    {
                        Console.WriteLine($"[WordService] Waiting for Word to open... ({retry * retryIntervalMs / 1000}s)");
                    }
                }
            }
            
            Console.WriteLine("[WordService] Timeout waiting for Word. Exiting...");
        }

        static async Task Main(string[] args)
        {
            try
            {
                // Allocate console window if not already attached (for when started without console)
                // Then immediately hide it so it doesn't show on screen
                try
                {
                    AllocConsole();
                    Console.OutputEncoding = System.Text.Encoding.UTF8;
                    
                    // Immediately hide the console window
                    IntPtr consoleWindow = GetConsoleWindow();
                    if (consoleWindow != IntPtr.Zero)
                    {
                        ShowWindow(consoleWindow, SW_HIDE);
                    }
                }
                catch
                {
                    // Console already exists or allocation failed - continue anyway
                }

                // Try to connect to running Word instance
                Word.Application wordApp = null;
                try
                {
                    wordApp = (Word.Application)System.Runtime.InteropServices.Marshal.GetActiveObject("Word.Application");
                    Console.WriteLine("[WordService] Connected to existing Word application");
                }
                catch
                {
                    // Word not running - wait for user to open it
                    Console.WriteLine("[WordService] Word not running, waiting for Word to be opened...");
                    
                    // Keep running and periodically check for Word
                    await WaitForWordAndConnect();
                    return;
                }

                // Create add-in instance
                var addIn = new ThisAddIn();
                addIn.Application = wordApp;
                
                // Initialize
                addIn.ThisAddIn_Startup(null, EventArgs.Empty);

                Console.WriteLine("[WordService] Add-in initialized successfully");

                // Keep running until process is terminated
                await Task.Delay(Timeout.Infinite);
            }
            catch (Exception ex)
            {
                // Log to file or event log in production
                System.Diagnostics.Debug.WriteLine($"Error: {ex.Message}");
                System.Diagnostics.Debug.WriteLine(ex.StackTrace);
            }
        }
    }
}
