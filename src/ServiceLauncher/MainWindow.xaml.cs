using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Threading;

namespace ServiceLauncher
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        private Process? _overlayProcess;
        private Process? _wordServiceProcess;
        private Process? _slackServiceProcess;
        private Process? _notepadServiceProcess;

        // Windows API declarations for hiding console window
        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        private const int SW_HIDE = 0;

        public MainWindow()
        {
            InitializeComponent();
            LoadLogo();
            LoadWindowIcon();
        }

        private void LoadLogo()
        {
            LoadImage(LogoImage, "logo.png");
            LoadImage(TextLogoImage, "text-logo.png");
        }

        private void LoadWindowIcon()
        {
            try
            {
                // Try to load icon from resources first
                var iconUri = new Uri("pack://application:,,,/Resources/logo.png");
                Icon = new System.Windows.Media.Imaging.BitmapImage(iconUri);
            }
            catch
            {
                try
                {
                    // Fallback: try to load from same directory as executable
                    string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                    string iconPath = Path.Combine(baseDir, "Resources", "logo.png");

                    if (File.Exists(iconPath))
                    {
                        var iconUri = new Uri(iconPath, UriKind.Absolute);
                        Icon = new System.Windows.Media.Imaging.BitmapImage(iconUri);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading window icon: {ex.Message}");
                }
            }
        }

        private void LoadImage(System.Windows.Controls.Image imageControl, string fileName)
        {
            try
            {
                // Try to load logo from resources first
                var logoUri = new Uri($"pack://application:,,,/Resources/{fileName}");
                var logoBitmap = new System.Windows.Media.Imaging.BitmapImage(logoUri);
                imageControl.Source = logoBitmap;
            }
            catch
            {
                try
                {
                    // Fallback: try to load from same directory as executable
                    string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                    string logoPath = Path.Combine(baseDir, "Resources", fileName);

                    if (File.Exists(logoPath))
                    {
                        var logoUri = new Uri(logoPath, UriKind.Absolute);
                        var logoBitmap = new System.Windows.Media.Imaging.BitmapImage(logoUri);
                        imageControl.Source = logoBitmap;
                    }
                    else
                    {
                        // If logo not found, hide the image
                        imageControl.Visibility = Visibility.Collapsed;
                        Console.WriteLine($"Logo not found at: {logoPath}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading logo {fileName}: {ex.Message}");
                    imageControl.Visibility = Visibility.Collapsed;
                }
            }
        }

        private void SettingsButton_Click(object sender, RoutedEventArgs e)
        {
            // Placeholder for settings functionality
            System.Windows.MessageBox.Show("Settings feature coming soon!", "Settings", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void LogoutButton_Click(object sender, RoutedEventArgs e)
        {
            var result = System.Windows.MessageBox.Show(
                "Are you sure you want to logout?",
                "Confirm Logout",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (result == MessageBoxResult.Yes)
            {
                // Stop all services first
                StopAllServices();

                // Clear user session
                Settings.Default.Logout();

                // Show login window
                var loginWindow = new LoginWindow();
                System.Windows.Application.Current.MainWindow = loginWindow;
                loginWindow.Show();

                // Close this window
                this.Close();
            }
        }

        private void StopAllServices()
        {
            try
            {
                // Kill all running service processes
                if (_overlayProcess != null && !_overlayProcess.HasExited)
                {
                    _overlayProcess.Kill();
                    _overlayProcess.WaitForExit(2000);
                }
                if (_wordServiceProcess != null && !_wordServiceProcess.HasExited)
                {
                    _wordServiceProcess.Kill();
                    _wordServiceProcess.WaitForExit(2000);
                }
                if (_slackServiceProcess != null && !_slackServiceProcess.HasExited)
                {
                    _slackServiceProcess.Kill();
                    _slackServiceProcess.WaitForExit(2000);
                }
                if (_notepadServiceProcess != null && !_notepadServiceProcess.HasExited)
                {
                    _notepadServiceProcess.Kill();
                    _notepadServiceProcess.WaitForExit(2000);
                }

                // Also kill by process name as fallback
                KillProcessByName("WordOverlayProofreader.Overlay");
                KillProcessByName("Overlay");
                KillProcessByName("WordOverlayProofreader.Addin");
                KillProcessByName("WordService");
                KillProcessByName("SlackOverlayProofreader.Addin");
                KillProcessByName("SlackService");
                KillProcessByName("NotepadOverlayProofreader.Addin");
                KillProcessByName("NotepadService");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error stopping services during logout: {ex.Message}");
            }
        }

        private async void StartButton_Click(object sender, RoutedEventArgs e)
        {
            // Disable button and show "Starting" text
            StartButton.IsEnabled = false;
            string originalButtonText = StartButton.Content?.ToString() ?? "Start Services";
            StartButton.Content = "Starting... please wait";
            StatusMainText.Text = "Starting services...";
            StatusMainText.Foreground = System.Windows.Media.Brushes.Black;

            try
            {
                // Get the base directory (executable location)
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;

                // Determine service paths based on deployment mode
                string overlayPath, wordPath, slackPath, notepadPath;

                // Check if we're in a published deployment (Services folder exists)
                if (Directory.Exists(Path.Combine(baseDir, "Services")))
                {
                    // Published deployment - services in Services folder
                    string servicesFolder = Path.Combine(baseDir, "Services");
                    overlayPath = Path.Combine(servicesFolder, "Overlay.exe");
                    wordPath = Path.Combine(servicesFolder, "WordService.exe");
                    slackPath = Path.Combine(servicesFolder, "SlackService.exe");
                    notepadPath = Path.Combine(servicesFolder, "NotepadService.exe");
                }
                else
                {
                    // Development mode - find project root by looking for src folder
                    string currentDir = baseDir;
                    string projectRoot = currentDir;

                    for (int i = 0; i < 10; i++) // Max 10 levels up
                    {
                        string srcPath = Path.Combine(currentDir, "src");
                        if (Directory.Exists(srcPath))
                        {
                            projectRoot = currentDir;
                            break;
                        }

                        string? parent = Path.GetDirectoryName(currentDir);
                        if (string.IsNullOrEmpty(parent) || parent == currentDir)
                            break;
                        currentDir = parent;
                    }

                    // Development mode - use bin/Debug paths
                    overlayPath = Path.Combine(projectRoot, "src", "WordOverlayProofreader.Overlay", "bin", "Debug", "net8.0-windows", "WordOverlayProofreader.Overlay.exe");
                    wordPath = Path.Combine(projectRoot, "src", "WordOverlayProofreader.Addin", "bin", "Debug", "net48", "WordOverlayProofreader.Addin.exe");
                    slackPath = Path.Combine(projectRoot, "src", "SlackOverlayProofreader.Addin", "bin", "Debug", "net8.0-windows", "SlackOverlayProofreader.Addin.exe");
                    notepadPath = Path.Combine(projectRoot, "src", "NotepadOverlayProofreader.Addin", "bin", "Debug", "net8.0-windows", "NotepadOverlayProofreader.Addin.exe");
                }

                // Verify overlay exists
                if (!File.Exists(overlayPath))
                {
                    throw new FileNotFoundException($"Could not find overlay service. Expected at: {overlayPath}");
                }

                // Start services sequentially with delays
                _overlayProcess = await StartServiceAsync("Overlay", overlayPath);
                await Task.Delay(2000);

                _wordServiceProcess = await StartServiceAsync("Word Service", wordPath);
                // Give Word service extra time to initialize and connect to Word
                await Task.Delay(3000);

                _slackServiceProcess = await StartServiceAsync("Slack Service", slackPath);
                await Task.Delay(2000);

                _notepadServiceProcess = await StartServiceAsync("Notepad Service", notepadPath);

                StatusMainText.Text = "Duraid is perfecting your words in the background.";
                StatusMainText.Foreground = System.Windows.Media.Brushes.Black;

                // Show Close button and hide Start button
                Dispatcher.Invoke(() =>
                {
                    StartButton.Visibility = Visibility.Collapsed;
                    CloseButton.Visibility = Visibility.Visible;
                });
            }
            catch (Exception ex)
            {
                StatusMainText.Text = $"Error: {ex.Message}";
                StatusMainText.Foreground = System.Windows.Media.Brushes.Red;
                // Restore button state on error
                StartButton.IsEnabled = true;
                StartButton.Content = originalButtonText;
            }
        }

        private async Task<Process?> StartServiceAsync(string serviceName, string exePath)
        {
            try
            {
                Dispatcher.Invoke(() =>
                {
                    StatusMainText.Text = $"Starting {serviceName}...";
                });

                if (!File.Exists(exePath))
                {
                    throw new FileNotFoundException($"Service executable not found: {exePath}");
                }

                var startInfo = new ProcessStartInfo
                {
                    FileName = exePath,
                    WorkingDirectory = Path.GetDirectoryName(exePath),
                    // Use UseShellExecute = false for Word Service to prevent console window
                    // The console allocation in Program.cs will hide itself immediately
                    UseShellExecute = false,
                    CreateNoWindow = true, // Don't create console window
                    WindowStyle = ProcessWindowStyle.Hidden
                };

                var process = Process.Start(startInfo);

                if (process == null)
                {
                    throw new Exception($"Failed to start {serviceName}");
                }

                await Task.Delay(500); // Small delay to ensure process starts
                return process;
            }
            catch (Exception ex)
            {
                throw new Exception($"Failed to start {serviceName}: {ex.Message}", ex);
            }
        }

        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                StatusMainText.Text = "Stopping services...";
                StatusMainText.Foreground = System.Windows.Media.Brushes.Black;
                CloseButton.IsEnabled = false;

                // Kill all service processes
                bool allStopped = true;

                // Kill Overlay
                try
                {
                    if (_overlayProcess != null)
                    {
                        try
                        {
                            if (!_overlayProcess.HasExited)
                            {
                                _overlayProcess.Kill();
                                _overlayProcess.WaitForExit(3000);
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error killing stored Overlay process: {ex.Message}");
                        }
                    }
                    // Fallback: find and kill by process name
                    KillProcessByName("WordOverlayProofreader.Overlay");
                    KillProcessByName("Overlay");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error stopping Overlay: {ex.Message}");
                    allStopped = false;
                }

                // Kill Word Service
                try
                {
                    if (_wordServiceProcess != null)
                    {
                        try
                        {
                            if (!_wordServiceProcess.HasExited)
                            {
                                _wordServiceProcess.Kill();
                                _wordServiceProcess.WaitForExit(3000);
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error killing stored Word Service process: {ex.Message}");
                        }
                    }
                    // Fallback: find and kill by process name
                    KillProcessByName("WordOverlayProofreader.Addin");
                    KillProcessByName("WordService");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error stopping Word Service: {ex.Message}");
                    allStopped = false;
                }

                // Kill Slack Service
                try
                {
                    if (_slackServiceProcess != null)
                    {
                        try
                        {
                            if (!_slackServiceProcess.HasExited)
                            {
                                _slackServiceProcess.Kill();
                                _slackServiceProcess.WaitForExit(3000);
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error killing stored Slack Service process: {ex.Message}");
                        }
                    }
                    // Fallback: find and kill by process name
                    KillProcessByName("SlackOverlayProofreader.Addin");
                    KillProcessByName("SlackService");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error stopping Slack Service: {ex.Message}");
                    allStopped = false;
                }

                // Kill Notepad Service
                try
                {
                    if (_notepadServiceProcess != null)
                    {
                        try
                        {
                            if (!_notepadServiceProcess.HasExited)
                            {
                                _notepadServiceProcess.Kill();
                                _notepadServiceProcess.WaitForExit(3000);
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error killing stored Notepad Service process: {ex.Message}");
                        }
                    }
                    // Fallback: find and kill by process name
                    KillProcessByName("NotepadOverlayProofreader.Addin");
                    KillProcessByName("NotepadService");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error stopping Notepad Service: {ex.Message}");
                    allStopped = false;
                }

                if (allStopped)
                {
                    StatusMainText.Text = "Duraid is perfecting your words in the background.";
                    StatusMainText.Foreground = System.Windows.Media.Brushes.Black;

                    // Reset UI
                    StartButton.Visibility = Visibility.Visible;
                    CloseButton.Visibility = Visibility.Collapsed;
                    StartButton.IsEnabled = true;
                    StartButton.Content = "Start Services"; // Reset button text

                    // Clear process references
                    _overlayProcess = null;
                    _wordServiceProcess = null;
                    _slackServiceProcess = null;
                    _notepadServiceProcess = null;
                }
                else
                {
                    StatusMainText.Text = "Some services may still be running. Check Task Manager.";
                    StatusMainText.Foreground = System.Windows.Media.Brushes.Orange;
                    CloseButton.IsEnabled = true;
                }
            }
            catch (Exception ex)
            {
                StatusMainText.Text = $"Error stopping services: {ex.Message}";
                StatusMainText.Foreground = System.Windows.Media.Brushes.Red;
                CloseButton.IsEnabled = true;
            }
        }

        private void KillProcessByName(string processName)
        {
            try
            {
                var processes = Process.GetProcessesByName(processName);
                foreach (var process in processes)
                {
                    try
                    {
                        if (!process.HasExited)
                        {
                            process.Kill();
                            process.WaitForExit(2000);
                            Console.WriteLine($"Killed process: {processName} (PID: {process.Id})");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error killing process {processName} (PID: {process.Id}): {ex.Message}");
                    }
                    finally
                    {
                        process?.Dispose();
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error finding processes by name {processName}: {ex.Message}");
            }
        }

        /// <summary>
        /// Hides the console window for a process if it exists
        /// </summary>
        private void HideConsoleWindow(Process process)
        {
            try
            {
                // Try to find and hide the console window
                IntPtr hWnd = process.MainWindowHandle;
                if (hWnd != IntPtr.Zero)
                {
                    ShowWindow(hWnd, SW_HIDE);
                }
            }
            catch
            {
                // Ignore errors - window might already be hidden or not exist
            }
        }

        protected override void OnStateChanged(EventArgs e)
        {
            // Minimize to tray
            if (WindowState == WindowState.Minimized)
            {
                this.Hide();
            }
            base.OnStateChanged(e);
        }

        protected override void OnClosed(EventArgs e)
        {
            // Services keep running in the background when window is closed
            // Tray icon is managed by App and stays visible
            base.OnClosed(e);
        }

        /// <summary>
        /// Called by App when user clicks "Quit Duraid" from tray menu
        /// </summary>
        public void StopAllServicesForQuit()
        {
            StopAllServices();
        }
    }
}
