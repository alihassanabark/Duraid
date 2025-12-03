using System;
using System.Threading;
using System.Threading.Tasks;

namespace SlackOverlayProofreader.Addin
{
    /// <summary>
    /// Main entry point for Slack Overlay Proofreader service
    /// </summary>
    class Program
    {
        private static SlackService? _service;

        static async Task Main(string[] args)
        {
            try
            {
                _service = new SlackService();
                await _service.StartAsync();

                // Keep running until process is terminated
                await Task.Delay(Timeout.Infinite);
            }
            catch (Exception ex)
            {
                // Log to file or event log in production
                System.Diagnostics.Debug.WriteLine($"Fatal error: {ex.Message}");
                System.Diagnostics.Debug.WriteLine(ex.StackTrace);
            }
            finally
            {
                if (_service != null)
                {
                    await _service.StopAsync();
                }
            }
        }
    }
}

