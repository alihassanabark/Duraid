using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;

namespace WordOverlayProofreader.Overlay
{
    public partial class FloatingButton : Window
    {
        public event EventHandler ButtonClicked;

        private bool _isDragging = false;
        private Point _dragStart;
        private int _mistakeCount = 0;

        public int MistakeCount => _mistakeCount;
        public bool HasSuggestions => _mistakeCount > 0;

        public FloatingButton()
        {
            InitializeComponent();
            PositionAtBottomRight();
            LoadLogo();
            Console.WriteLine("[FloatingButton] Initialized");
        }

        private void LoadLogo()
        {
            try
            {
                // Try to load logo from resources first
                var logoUri = new Uri("pack://application:,,,/Resources/logo.png");
                var logoBitmap = new System.Windows.Media.Imaging.BitmapImage(logoUri);
                LogoImage.Source = logoBitmap;
            }
            catch
            {
                try
                {
                    // Fallback: try to load from same directory as executable
                    string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                    string logoPath = System.IO.Path.Combine(baseDir, "Resources", "logo.png");

                    if (System.IO.File.Exists(logoPath))
                    {
                        var logoUri = new Uri(logoPath, UriKind.Absolute);
                        var logoBitmap = new System.Windows.Media.Imaging.BitmapImage(logoUri);
                        LogoImage.Source = logoBitmap;
                    }
                    else
                    {
                        // If logo not found, hide the image and show count text
                        LogoImage.Visibility = Visibility.Collapsed;
                        CountText.Visibility = Visibility.Visible;
                        Console.WriteLine($"Logo not found at: {logoPath}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading logo: {ex.Message}");
                    LogoImage.Visibility = Visibility.Collapsed;
                    CountText.Visibility = Visibility.Visible;
                }
            }
        }

        private void PositionAtBottomRight()
        {
            var workArea = SystemParameters.WorkArea;
            this.Left = workArea.Right - this.Width - 20;
            this.Top = workArea.Bottom - this.Height - 20;
        }

        public void UpdateCount(int count)
        {
            _mistakeCount = count;
            CountText.Text = count.ToString();

            // Show logo when count is 0, show count text when count > 0
            Dispatcher.Invoke(() =>
            {
                if (count == 0)
            {
                    LogoImage.Visibility = Visibility.Visible;
                    CountText.Visibility = Visibility.Collapsed;
                }
                else
                {
                    LogoImage.Visibility = Visibility.Collapsed;
                    CountText.Visibility = Visibility.Visible;
                }
            });

            // Always show the floating button, even when there are no suggestions
                this.Show();
                Console.WriteLine($"[FloatingButton] Showing with count: {count}");
            }

        public void ShowLoader()
        {
            Dispatcher.Invoke(() =>
            {
                ContentPanel.Visibility = Visibility.Collapsed;
                LoaderPanel.Visibility = Visibility.Visible;

                // Start the rotation animation
                var storyboard = LoaderCircle.Resources["LoaderAnimation"] as System.Windows.Media.Animation.Storyboard;
                if (storyboard != null)
                {
                    storyboard.Begin(LoaderCircle, true);
                }

                Console.WriteLine("[FloatingButton] Loader shown");
            });
        }

        public void HideLoader()
        {
            Dispatcher.Invoke(() =>
            {
                // Stop the rotation animation
                var storyboard = LoaderCircle.Resources["LoaderAnimation"] as System.Windows.Media.Animation.Storyboard;
                if (storyboard != null)
                {
                    storyboard.Stop(LoaderCircle);
                }

                ContentPanel.Visibility = Visibility.Visible;
                LoaderPanel.Visibility = Visibility.Collapsed;
                Console.WriteLine("[FloatingButton] Loader hidden");
            });
        }

        private void Grid_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (e.LeftButton == MouseButtonState.Pressed)
            {
                _isDragging = true;
                _dragStart = e.GetPosition(this);
                ((Grid)sender).CaptureMouse();
                e.Handled = true;
            }
        }

        private void Grid_MouseMove(object sender, MouseEventArgs e)
        {
            if (_isDragging && e.LeftButton == MouseButtonState.Pressed)
            {
                var currentPos = e.GetPosition(this);
                var offset = currentPos - _dragStart;

                this.Left += offset.X;
                this.Top += offset.Y;

                e.Handled = true;
            }
        }

        private void Grid_MouseUp(object sender, MouseButtonEventArgs e)
        {
            if (_isDragging)
            {
                _isDragging = false;
                ((Grid)sender).ReleaseMouseCapture();

                // If it was a click (not a drag), trigger the button event
                var currentPos = e.GetPosition(this);
                var distance = Math.Sqrt(Math.Pow(currentPos.X - _dragStart.X, 2) + Math.Pow(currentPos.Y - _dragStart.Y, 2));

                if (distance < 5) // It was a click
                {
                    Console.WriteLine($"[FloatingButton] Clicked! Opening sidebar...");
                    ButtonClicked?.Invoke(this, EventArgs.Empty);
                }

                e.Handled = true;
            }
        }
    }
}
