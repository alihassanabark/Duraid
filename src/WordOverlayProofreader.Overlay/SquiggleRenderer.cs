using System;
using System.Windows;
using System.Windows.Media;
using System.Windows.Shapes;

namespace WordOverlayProofreader.Overlay
{
    public static class SquiggleRenderer
    {
        public static UIElement CreateSquiggle(Rect rect, string type)
        {
            Console.WriteLine($"[SquiggleRenderer] Creating underline at {rect} for type {type}");

            // Ensure minimum width
            double width = Math.Max(rect.Width, 10);
            
            // Log if minimum width was applied
            if (rect.Width < 10)
            {
                Console.WriteLine($"[SquiggleRenderer] ───────────────────────────────────────────────────────────");
                Console.WriteLine($"[SquiggleRenderer] WIDTH METHOD: Minimum Width Enforcement");
                Console.WriteLine($"[SquiggleRenderer] ───────────────────────────────────────────────────────────");
                Console.WriteLine($"[SquiggleRenderer] Original width: {rect.Width:F1}px → Applied minimum: {width:F1}px");
            }

            // Create a container to hold both the visual line and hit area
            var container = new System.Windows.Controls.Canvas();
            container.Width = width;
            container.Height = 12; // Increased height for better click area

            // Create the visible underline (bold like Grammarly)
            var path = new Path();
            path.Stroke = GetBrushForType(type);
            path.StrokeThickness = 3.5; // Bolder line like Grammarly
            path.StrokeDashArray = null; // Solid line
            path.IsHitTestVisible = false; // Let the container handle hits

            // Create straight underline
            var pathFigure = new PathFigure();
            pathFigure.StartPoint = new Point(0, 0);
            pathFigure.Segments.Add(new LineSegment(new Point(width, 0), true));

            var pathGeometry = new PathGeometry();
            pathGeometry.Figures.Add(pathFigure);
            path.Data = pathGeometry;

            // Add path to container
            container.Children.Add(path);

            // Create an invisible hit area above the line for easier clicking
            var hitArea = new System.Windows.Shapes.Rectangle();
            hitArea.Width = width;
            hitArea.Height = 12; // Large click area
            hitArea.Fill = Brushes.Transparent;
            hitArea.Cursor = System.Windows.Input.Cursors.Hand;
            hitArea.IsHitTestVisible = true;

            System.Windows.Controls.Canvas.SetTop(hitArea, -6); // Center the hit area around the line
            container.Children.Add(hitArea);

            // Position container on canvas
            // rect.Y is the top of the text, rect.Bottom is the bottom
            // We want to position the underline at the baseline (near bottom of text)
            // For Slack, the rect.Y is already at the top of the text, so we position at bottom
            double leftPos = rect.Left;
            
            // VALIDATION: Check if Height is unrealistic (> 50px)
            // This can happen when UI Automation returns the entire text area bounds
            // instead of the specific word bounds (common for certain text ranges in Notepad)
            const double MAX_REASONABLE_HEIGHT = 50.0;
            const double DEFAULT_LINE_HEIGHT = 17.6; // ~22px before DPI scaling at 1.25x
            
            double topPos;
            if (rect.Height > MAX_REASONABLE_HEIGHT)
            {
                // Height is unrealistic - use Y + default line height instead of rect.Bottom
                topPos = rect.Y + DEFAULT_LINE_HEIGHT - 2;
                Console.WriteLine($"[SquiggleRenderer] ⚠️ HEIGHT CORRECTED: rect.Height={rect.Height:F1}px is unrealistic, using Y+{DEFAULT_LINE_HEIGHT}={topPos:F1}");
            }
            else
            {
                topPos = rect.Bottom - 2; // Normal case: position at baseline with slight offset
            }

            System.Windows.Controls.Canvas.SetLeft(container, leftPos);
            System.Windows.Controls.Canvas.SetTop(container, topPos);

            Console.WriteLine($"[SquiggleRenderer] Positioning container: Left={leftPos}, Top={topPos} (rect: {rect})");

            // Use a high Z-index to ensure visibility
            // Use a unique Z-index based on position to prevent overlap issues
            // Multiply by a larger factor to ensure more variation
            int zIndex = 1000 + (int)((rect.Left * 7 + rect.Top * 3) % 100); // More variation based on both X and Y
            System.Windows.Controls.Canvas.SetZIndex(container, zIndex);
            Console.WriteLine($"[SquiggleRenderer] Z-index: {zIndex} for position ({rect.Left}, {rect.Top})");

            container.Cursor = System.Windows.Input.Cursors.Hand;
            container.IsHitTestVisible = true;

            Console.WriteLine($"[SquiggleRenderer] ✓ Created underline: pos=({rect.Left:F1},{rect.Bottom:F1}) width={width:F1}px (input: {rect.Width:F1}px)");
            return container;
        }

        private static Brush GetBrushForType(string type)
        {
            switch (type?.ToLower())
            {
                case "spelling": return new SolidColorBrush(Color.FromRgb(228, 0, 0)); // #E40000
                case "grammar": return new SolidColorBrush(Color.FromRgb(1, 151, 213)); // #0197D5
                case "acronym": return new SolidColorBrush(Color.FromRgb(246, 110, 18)); // #F66E12
                case "morphology": return new SolidColorBrush(Color.FromArgb(207, 50, 1, 213)); // #3201D5D0
                case "structure": return new SolidColorBrush(Color.FromRgb(243, 178, 0)); // #F3B200
                case "style": return new SolidColorBrush(Color.FromRgb(180, 73, 242)); // #B449F2
                case "formatting": return new SolidColorBrush(Color.FromRgb(7, 158, 82)); // #079E52
                case "dialect": return Brushes.Teal;
                case "quranic": return Brushes.Gold;
                case "synonyms": return Brushes.Olive;
                case "linguistic": return Brushes.Cyan;
                default: return new SolidColorBrush(Color.FromRgb(228, 0, 0)); // Default to red
            }
        }
    }
}
