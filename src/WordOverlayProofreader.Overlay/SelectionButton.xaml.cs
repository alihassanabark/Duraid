using System;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;

namespace WordOverlayProofreader.Overlay
{
    public partial class SelectionButton : Window
    {
        public event EventHandler ButtonClicked;

        private bool _isDragging = false;
        private Point _dragStart;

        public SelectionButton()
        {
            InitializeComponent();
            this.Hide(); // Start hidden
            Console.WriteLine("[SelectionButton] Initialized (hidden)");
        }

        public void ShowAtPosition(double x, double y)
        {
            Console.WriteLine($"[SelectionButton] ShowAtPosition called with ({x}, {y})");
            
            // Don't show if we're in cooldown period after a click
            if (App.IsButtonClickCooldownActive())
            {
                Console.WriteLine($"[SelectionButton] Skipping show - cooldown active");
                return;
            }
            
            // Don't show if this selection has already been processed
            if (App.IsSelectionProcessed(x, y))
            {
                Console.WriteLine($"[SelectionButton] Skipping show - selection already processed at ({x}, {y})");
                return;
            }
            
            // Position the button above the selection (y is bottom of selection)
            this.Left = x - (this.Width / 2); // Center horizontally
            this.Top = y - this.Height - 5; // Position above with 5px gap
            
            // Ensure button stays on screen
            var workArea = SystemParameters.WorkArea;
            if (this.Left < workArea.Left)
                this.Left = workArea.Left + 10;
            if (this.Left + this.Width > workArea.Right)
                this.Left = workArea.Right - this.Width - 10;
            if (this.Top < workArea.Top)
                this.Top = y + 5; // Show below if not enough space above
            
            this.Show();
            Console.WriteLine($"[SelectionButton] ✓ Button shown at ({this.Left}, {this.Top})");
        }

        public void HideButton()
        {
            this.Hide();
            Console.WriteLine("[SelectionButton] Hidden");
        }

        private void Button_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            Console.WriteLine("[SelectionButton] Button clicked");
            ButtonClicked?.Invoke(this, EventArgs.Empty);
            e.Handled = true;
        }

        private void Window_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (e.LeftButton == MouseButtonState.Pressed && e.ClickCount == 1)
            {
                _isDragging = true;
                _dragStart = e.GetPosition(this);
                this.CaptureMouse();
            }
        }

        private void Window_MouseMove(object sender, MouseEventArgs e)
        {
            if (_isDragging && e.LeftButton == MouseButtonState.Pressed)
            {
                Point currentPos = e.GetPosition(this);
                Point offset = new Point(currentPos.X - _dragStart.X, currentPos.Y - _dragStart.Y);
                
                this.Left += offset.X;
                this.Top += offset.Y;
            }
        }

        private void Window_MouseUp(object sender, MouseButtonEventArgs e)
        {
            if (_isDragging)
            {
                _isDragging = false;
                this.ReleaseMouseCapture();
            }
        }
    }
}

