using System;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media.Imaging;

namespace ServiceLauncher
{
    public partial class LoginWindow : Window
    {
        private const string WEB_APP_URL = "https://ebana.abark.com.pk";
        private bool _isWaitingForAuth = false;

        public LoginWindow()
        {
            InitializeComponent();
            LoadLogo();
            SetupDeepLinkHandler();
            ProcessPendingDeepLink();
        }

        private void SetupDeepLinkHandler()
        {
            // Subscribe to deep link events
            App.DeepLinkHandler.AuthSuccess += OnAuthSuccess;
            App.DeepLinkHandler.AuthError += OnAuthError;
        }

        private async void ProcessPendingDeepLink()
        {
            // Check if app was launched with a deep link
            if (!string.IsNullOrEmpty(App.PendingDeepLink))
            {
                Console.WriteLine($"[Login] Processing pending deep link: {App.PendingDeepLink}");
                ShowLoadingState("Authenticating...");
                await App.DeepLinkHandler.ProcessDeepLinkAsync(App.PendingDeepLink);
            }
        }

        private void OnAuthSuccess(object? sender, DeepLinkHandler.AuthSuccessEventArgs e)
        {
            Dispatcher.Invoke(() =>
            {
                Console.WriteLine($"[Login] Auth success! User: {e.UserName ?? "Unknown"}");
                HideLoadingState();
                ProceedToMainWindow();
            });
        }

        private void OnAuthError(object? sender, string error)
        {
            Dispatcher.Invoke(() =>
            {
                Console.WriteLine($"[Login] Auth error: {error}");
                HideLoadingState();
                System.Windows.MessageBox.Show($"Authentication failed: {error}", "Error", MessageBoxButton.OK, MessageBoxImage.Warning);
            });
        }

        private void ShowLoadingState(string message)
        {
            _isWaitingForAuth = true;
            SignInButton.IsEnabled = false;
            SignInButton.Content = message;
        }

        private void HideLoadingState()
        {
            _isWaitingForAuth = false;
            SignInButton.IsEnabled = true;
            SignInButton.Content = "Sign in to existing account";
        }

        private void LoadLogo()
        {
            try
            {
                // Try to load logo from resources first
                var logoUri = new Uri("pack://application:,,,/Resources/logo.png");
                var textLogoUri = new Uri("pack://application:,,,/Resources/text-logo.png");
                var logoBitmap = new BitmapImage(logoUri);
                var textLogoBitmap = new BitmapImage(textLogoUri);
                LogoImage.Source = logoBitmap;
                TextLogoImage.Source = textLogoBitmap;
            }
            catch
            {
                try
                {
                    // Fallback: try to load from same directory as executable
                    string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                    string logoPath = Path.Combine(baseDir, "Resources", "logo.png");
                    string textLogoPath = Path.Combine(baseDir, "Resources", "text-logo.png");
                    if (File.Exists(logoPath))
                    {
                        var logoUri = new Uri(logoPath, UriKind.Absolute);
                        var textLogoUri = new Uri(textLogoPath, UriKind.Absolute);
                        var logoBitmap = new BitmapImage(logoUri);
                        var textLogoBitmap = new BitmapImage(textLogoUri);
                        LogoImage.Source = logoBitmap;
                        TextLogoImage.Source = textLogoBitmap;
                    }
                    else
                    {
                        // If logo not found, hide the image
                        TextLogoImage.Visibility = Visibility.Collapsed;
                        Console.WriteLine($"Text logo not found at: {textLogoPath}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading logo: {ex.Message}");
                    TextLogoImage.Visibility = Visibility.Collapsed;
                }
            }
        }

        private void TitleBar_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (e.ClickCount == 2)
            {
                // Double-click to toggle maximize (disabled for this window)
                return;
            }
            this.DragMove();
        }

        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            // Unsubscribe from events
            App.DeepLinkHandler.AuthSuccess -= OnAuthSuccess;
            App.DeepLinkHandler.AuthError -= OnAuthError;

            System.Windows.Application.Current.Shutdown();
        }

        private void SignInButton_Click(object sender, RoutedEventArgs e)
        {
            if (_isWaitingForAuth)
                return;

            // Open sign in page in browser - this page will redirect back with ebanah://auth?token=xxx
            try
            {
                // Use /desktop endpoint which handles the deep link redirect
                var authUrl = $"{WEB_APP_URL}/desktop";
                Console.WriteLine($"[Login] Opening auth URL: {authUrl}");

                Process.Start(new ProcessStartInfo
                {
                    FileName = authUrl,
                    UseShellExecute = true
                });

                ShowLoadingState("Waiting for browser...");

                // The user will authenticate in the browser
                // After auth, the website redirects to ebanah://auth?token=xxx
                // Windows will launch our app (or send to running instance via pipe)
                // Then OnAuthSuccess will be called
            }
            catch (Exception ex)
            {
                HideLoadingState();
                System.Windows.MessageBox.Show($"Could not open browser: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void SignUpButton_Click(object sender, RoutedEventArgs e)
        {
            // Open sign up page in browser
            try
            {
                var signUpUrl = $"{WEB_APP_URL}/signup";
                Console.WriteLine($"[Login] Opening signup URL: {signUpUrl}");

                Process.Start(new ProcessStartInfo
                {
                    FileName = signUpUrl,
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show($"Could not open browser: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ProceedToMainWindow()
        {
            // Unsubscribe from events
            App.DeepLinkHandler.AuthSuccess -= OnAuthSuccess;
            App.DeepLinkHandler.AuthError -= OnAuthError;

            // Create and show the main window
            var mainWindow = new MainWindow();
            System.Windows.Application.Current.MainWindow = mainWindow;
            mainWindow.Show();

            // Close this login window
            this.Close();
        }

        // Allow pressing Enter to sign in
        protected override void OnKeyDown(System.Windows.Input.KeyEventArgs e)
        {
            if (e.Key == Key.Enter && !_isWaitingForAuth)
            {
                SignInButton_Click(this, new RoutedEventArgs());
            }
            else if (e.Key == Key.Escape)
            {
                CloseButton_Click(this, new RoutedEventArgs());
            }
            base.OnKeyDown(e);
        }

        protected override void OnClosed(EventArgs e)
        {
            // Ensure we unsubscribe from events
            App.DeepLinkHandler.AuthSuccess -= OnAuthSuccess;
            App.DeepLinkHandler.AuthError -= OnAuthError;
            base.OnClosed(e);
        }
    }
}
