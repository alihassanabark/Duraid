using System;
using System.Drawing;
using System.IO;
using System.IO.Pipes;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using Forms = System.Windows.Forms;

namespace ServiceLauncher
{
    /// <summary>
    /// Interaction logic for App.xaml
    /// </summary>
    public partial class App : System.Windows.Application
    {
        private const string MutexName = "DuraidServiceLauncher_SingleInstance";
        private const string PipeName = "DuraidDeepLinkPipe";

        private static Mutex? _mutex;
        private CancellationTokenSource? _pipeServerCts;
        private System.Windows.Threading.DispatcherTimer? _deepLinkPollingTimer;
        private static Forms.NotifyIcon? _notifyIcon;
        private static string DeepLinkFilePath => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Duraid", "pending_deeplink.txt");

        public static DeepLinkHandler DeepLinkHandler { get; } = new DeepLinkHandler();
        public static string? PendingDeepLink { get; private set; }

        protected override void OnStartup(StartupEventArgs e)
        {
            // Check for single instance
            _mutex = new Mutex(true, MutexName, out bool isNewInstance);

            // Check if launched with a deep link argument
            string? deepLinkArg = null;
            if (e.Args.Length > 0)
            {
                var arg = e.Args[0];
                if (arg.StartsWith("ebanah://", StringComparison.OrdinalIgnoreCase))
                {
                    deepLinkArg = arg;
                }
            }

            if (!isNewInstance)
            {
                // Another instance is running, save deep link to file for it to pick up
                var linkToSend = !string.IsNullOrEmpty(deepLinkArg) ? deepLinkArg : "ebanah://activate";

                SaveDeepLinkToFile(linkToSend);

                // Also try pipe (backup method)
                SendDeepLinkToRunningInstance(linkToSend);

                // Exit this instance
                Current.Shutdown();
                return;
            }

            base.OnStartup(e);

            // Ensure URL protocol is registered (for deep linking)
            UrlProtocolHelper.EnsureProtocolRegistered();

            // Start polling for deep link file
            StartDeepLinkPolling();

            // Start named pipe server as backup
            StartPipeServer();

            // Setup system tray icon (only once at app level)
            SetupTrayIcon();

            // Subscribe to auth success to automatically show MainWindow after authentication
            DeepLinkHandler.AuthSuccess += OnGlobalAuthSuccess;

            // If launched with a deep link, store it for processing
            if (!string.IsNullOrEmpty(deepLinkArg))
            {
                PendingDeepLink = deepLinkArg;
            }

            // Check if user is already logged in
            if (Settings.Default.IsLoggedIn && !string.IsNullOrEmpty(Settings.Default.AccessToken))
            {
                var mainWindow = new MainWindow();
                MainWindow = mainWindow;
                mainWindow.Show();
            }
            else
            {
                var loginWindow = new LoginWindow();
                MainWindow = loginWindow;
                loginWindow.Show();
            }
        }

        private void StartDeepLinkPolling()
        {
            try
            {
                // Ensure directory exists
                var dir = Path.GetDirectoryName(DeepLinkFilePath);
                if (!string.IsNullOrEmpty(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                // Poll every 500ms for the deep link file
                _deepLinkPollingTimer = new System.Windows.Threading.DispatcherTimer();
                _deepLinkPollingTimer.Interval = TimeSpan.FromMilliseconds(500);
                _deepLinkPollingTimer.Tick += OnDeepLinkPollingTick;
                _deepLinkPollingTimer.Start();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[App] Failed to start polling: {ex.Message}");
            }
        }

        private void OnDeepLinkPollingTick(object? sender, EventArgs e)
        {
            try
            {
                if (File.Exists(DeepLinkFilePath))
                {
                    var deepLink = File.ReadAllText(DeepLinkFilePath).Trim();
                    File.Delete(DeepLinkFilePath);

                    if (!string.IsNullOrEmpty(deepLink))
                    {
                        if (deepLink == "ebanah://activate")
                        {
                            ActivateMainWindow();
                        }
                        else
                        {
                            _ = ProcessDeepLinkOnUIThread(deepLink);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[App] Polling error: {ex.Message}");
            }
        }

        private static void SaveDeepLinkToFile(string deepLink)
        {
            try
            {
                var dir = Path.GetDirectoryName(DeepLinkFilePath);
                if (!string.IsNullOrEmpty(dir))
                {
                    Directory.CreateDirectory(dir);
                }
                File.WriteAllText(DeepLinkFilePath, deepLink);
            }
            catch
            {
                // Ignore errors - pipe should work as backup
            }
        }

        private void StartPipeServer()
        {
            _pipeServerCts = new CancellationTokenSource();
            var token = _pipeServerCts.Token;

            Task.Run(async () =>
            {
                while (!token.IsCancellationRequested)
                {
                    try
                    {
                        using var server = new NamedPipeServerStream(PipeName, PipeDirection.In);
                        await server.WaitForConnectionAsync(token);

                        using var reader = new StreamReader(server);
                        var deepLink = await reader.ReadLineAsync();

                        if (!string.IsNullOrEmpty(deepLink))
                        {
                            Dispatcher.Invoke(() =>
                            {
                                if (deepLink == "ebanah://activate")
                                {
                                    ActivateMainWindow();
                                }
                                else
                                {
                                    _ = ProcessDeepLinkOnUIThread(deepLink);
                                }
                            });
                        }
                    }
                    catch (OperationCanceledException)
                    {
                        break;
                    }
                    catch
                    {
                        await Task.Delay(1000, token);
                    }
                }
            }, token);
        }

        private async Task ProcessDeepLinkOnUIThread(string deepLink)
        {
            try
            {
                await DeepLinkHandler.ProcessDeepLinkAsync(deepLink);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[App] Error processing deep link: {ex.Message}");
            }
        }

        private void OnGlobalAuthSuccess(object? sender, DeepLinkHandler.AuthSuccessEventArgs e)
        {
            // After successful authentication, ensure MainWindow is shown
            Dispatcher.Invoke(() =>
            {
                Console.WriteLine("[App] Global auth success - ensuring MainWindow is shown");
                
                // If current MainWindow is LoginWindow, it will handle showing MainWindow
                // But if MainWindow was closed, we need to create a new one
                var currentWindow = Current.MainWindow;
                if (currentWindow is LoginWindow)
                {
                    // LoginWindow will handle showing MainWindow via ProceedToMainWindow()
                    Console.WriteLine("[App] LoginWindow will handle showing MainWindow");
                    return;
                }
                
                // If MainWindow doesn't exist or is not MainWindow type, create/show it
                if (currentWindow == null || !(currentWindow is MainWindow))
                {
                    Console.WriteLine("[App] Creating new MainWindow after auth success");
                    var mainWindow = new MainWindow();
                    Current.MainWindow = mainWindow;
                    mainWindow.Show();
                }
                else
                {
                    // MainWindow exists, just activate it
                    Console.WriteLine("[App] Activating existing MainWindow after auth success");
                    ActivateMainWindow();
                }
            });
        }

        private void ActivateMainWindow()
        {
            Dispatcher.Invoke(() =>
            {
                var mainWindow = Current.MainWindow;
                
                // If MainWindow doesn't exist or was closed, create a new one
                if (mainWindow == null || !mainWindow.IsLoaded)
                {
                    Console.WriteLine("[App] MainWindow is null or closed, creating new MainWindow");
                    
                    // Check if user is logged in
                    if (Settings.Default.IsLoggedIn && !string.IsNullOrEmpty(Settings.Default.AccessToken))
                    {
                        mainWindow = new MainWindow();
                        Current.MainWindow = mainWindow;
                        mainWindow.Show();
                    }
                    else
                    {
                        // User not logged in, show login window
                        Console.WriteLine("[App] User not logged in, showing LoginWindow");
                        var loginWindow = new LoginWindow();
                        Current.MainWindow = loginWindow;
                        loginWindow.Show();
                    }
                }
                else
                {
                    // MainWindow exists, just activate it
                    if (mainWindow.WindowState == WindowState.Minimized)
                    {
                        mainWindow.WindowState = WindowState.Normal;
                    }
                    mainWindow.Activate();
                    mainWindow.Topmost = true;
                    mainWindow.Topmost = false;
                    mainWindow.Focus();
                    Console.WriteLine("[App] MainWindow activated");
                }
            });
        }

        private static void SendDeepLinkToRunningInstance(string deepLink)
        {
            try
            {
                using var client = new NamedPipeClientStream(".", PipeName, PipeDirection.Out);
                client.Connect(1000);

                using var writer = new StreamWriter(client) { AutoFlush = true };
                writer.WriteLine(deepLink);
            }
            catch
            {
                // Pipe failed, but file-based approach should work
            }
        }

        private void SetupTrayIcon()
        {
            // Only create one tray icon
            if (_notifyIcon != null) return;

            _notifyIcon = new Forms.NotifyIcon();
            _notifyIcon.Text = "Duraid";
            _notifyIcon.Visible = true;

            // Load icon from logo.png
            LoadTrayIcon();

            // Create context menu
            var contextMenu = new Forms.ContextMenuStrip();

            // Open Duraid
            var openItem = new Forms.ToolStripMenuItem("Open Duraid");
            openItem.Click += (s, e) => ShowMainWindow();
            contextMenu.Items.Add(openItem);

            contextMenu.Items.Add(new Forms.ToolStripSeparator());

            // Quit Duraid
            var quitItem = new Forms.ToolStripMenuItem("Quit Duraid");
            quitItem.Click += (s, e) => QuitApplication();
            contextMenu.Items.Add(quitItem);

            _notifyIcon.ContextMenuStrip = contextMenu;

            // Double-click to open
            _notifyIcon.DoubleClick += (s, e) => ShowMainWindow();
        }

        private void LoadTrayIcon()
        {
            if (_notifyIcon == null) return;

            try
            {
                // Try to load from Resources folder first
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                string iconPath = Path.Combine(baseDir, "Resources", "logo.png");

                if (File.Exists(iconPath))
                {
                    using var bitmap = new Bitmap(iconPath);
                    using var resizedBitmap = new Bitmap(bitmap, new System.Drawing.Size(32, 32));
                    IntPtr hIcon = resizedBitmap.GetHicon();
                    _notifyIcon.Icon = Icon.FromHandle(hIcon);
                    return;
                }

                // Try to load from embedded resource
                var resourceStream = GetResourceStream(new Uri("pack://application:,,,/Resources/logo.png"));
                if (resourceStream != null)
                {
                    using var bitmap = new Bitmap(resourceStream.Stream);
                    using var resizedBitmap = new Bitmap(bitmap, new System.Drawing.Size(32, 32));
                    IntPtr hIcon = resizedBitmap.GetHicon();
                    _notifyIcon.Icon = Icon.FromHandle(hIcon);
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading tray icon: {ex.Message}");
            }

            // Fallback to system icon
            _notifyIcon.Icon = SystemIcons.Application;
        }

        private void ShowMainWindow()
        {
            var window = Current.MainWindow;
            if (window != null)
            {
                window.Show();
                window.WindowState = WindowState.Normal;
                window.Activate();
                window.Topmost = true;
                window.Topmost = false;
                window.Focus();
            }
        }

        public static void QuitApplication()
        {
            // Stop all services via MainWindow if it exists
            if (Current.MainWindow is MainWindow mainWindow)
            {
                mainWindow.StopAllServicesForQuit();
            }

            // Dispose tray icon
            if (_notifyIcon != null)
            {
                _notifyIcon.Visible = false;
                _notifyIcon.Dispose();
                _notifyIcon = null;
            }

            // Shutdown application
            Current.Shutdown();
        }

        protected override void OnExit(ExitEventArgs e)
        {
            _pipeServerCts?.Cancel();
            _deepLinkPollingTimer?.Stop();

            // Dispose tray icon on exit
            if (_notifyIcon != null)
            {
                _notifyIcon.Visible = false;
                _notifyIcon.Dispose();
                _notifyIcon = null;
            }

            _mutex?.ReleaseMutex();
            _mutex?.Dispose();
            base.OnExit(e);
        }
    }
}
