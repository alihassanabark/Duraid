using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace WordOverlayProofreader.Overlay
{
    public partial class SuggestionsSidebar : Window
    {
        public event EventHandler<string> SuggestionAccepted;
        public event EventHandler<string> SuggestionDismissed;
        public event EventHandler<List<string>> SuggestionsAccepted; // For Apply All
        public event EventHandler ApplyDiacriticsRequested; // For Apply Diacritics
        public event EventHandler CloseRequested; // For collapsing back to floating button

        private List<SuggestionVisual> _allSuggestions = new List<SuggestionVisual>();
        private bool _isDiacritizing = false;

        public SuggestionsSidebar()
        {
            InitializeComponent();
            PositionAtRightSide();
            Console.WriteLine("[Sidebar] Initialized");
        }

        private void PositionAtRightSide()
        {
            // Position at right edge of screen
            var workArea = SystemParameters.WorkArea;
            this.Left = workArea.Right - this.Width;
            this.Top = workArea.Top + 50;
            this.Height = workArea.Height - 100;
        }

        public int SuggestionCount => _allSuggestions.Count;

        /// <summary>
        /// Remove a suggestion by ID (called when accepting/dismissing from tooltip)
        /// </summary>
        public void RemoveSuggestionById(string suggestionId)
        {
            if (string.IsNullOrEmpty(suggestionId))
                return;

            Console.WriteLine($"[Sidebar] RemoveSuggestionById: {suggestionId}");
            int removed = _allSuggestions.RemoveAll(s => s.id == suggestionId);

            if (removed > 0)
            {
                Console.WriteLine($"[Sidebar] Removed {removed} suggestion(s), remaining: {_allSuggestions.Count}");

                // Rebuild UI
                Dispatcher.Invoke(() =>
                {
                    SuggestionsPanel.Children.Clear();

                    // Update badge FIRST (even when count is 0)
                    SuggestionCountBadge.Text = _allSuggestions.Count.ToString();
                    Console.WriteLine($"[Sidebar] Updated suggestion count badge to: {_allSuggestions.Count}");

                    if (_allSuggestions.Count == 0)
                    {
                        Console.WriteLine("[Sidebar] No suggestions remaining, showing empty state");
                        NoSuggestionsMessage.Visibility = Visibility.Visible;
                        SuggestionsPanel.Visibility = Visibility.Collapsed;
                        this.Show();
                        return;
                    }

                    // Hide empty state message and show suggestions panel
                    NoSuggestionsMessage.Visibility = Visibility.Collapsed;
                    SuggestionsPanel.Visibility = Visibility.Visible;
                    UpdateMetrics(_allSuggestions);

                    int index = 0;
                    foreach (var suggestion in _allSuggestions)
                    {
                        var card = CreateSuggestionCard(suggestion, index);
                        SuggestionsPanel.Children.Add(card);
                        index++;
                    }
                });
            }
            else
            {
                Console.WriteLine($"[Sidebar] Suggestion not found: {suggestionId}");
            }
        }

        public void UpdateSuggestions(List<SuggestionVisual> suggestions)
        {
            Console.WriteLine($"[Sidebar] UpdateSuggestions called with {suggestions?.Count ?? 0} items");

            _allSuggestions = suggestions ?? new List<SuggestionVisual>();

            // Ensure all UI operations happen on the UI thread
            Dispatcher.Invoke(() =>
            {
                SuggestionsPanel.Children.Clear();

                // Update suggestion count badge FIRST (even when count is 0)
                SuggestionCountBadge.Text = _allSuggestions.Count.ToString();
                Console.WriteLine($"[Sidebar] Updated suggestion count badge to: {_allSuggestions.Count}");

                if (_allSuggestions.Count == 0)
                {
                    Console.WriteLine("[Sidebar] No suggestions, showing empty state");
                    NoSuggestionsMessage.Visibility = Visibility.Visible;
                    SuggestionsPanel.Visibility = Visibility.Collapsed;
                    this.Show();
                    return;
                }

                Console.WriteLine($"[Sidebar] Building UI for {_allSuggestions.Count} suggestions");

                // Hide empty state message and show suggestions panel
                NoSuggestionsMessage.Visibility = Visibility.Collapsed;
                SuggestionsPanel.Visibility = Visibility.Visible;

                // Update metrics (mock values for now - can be calculated from suggestions)
                UpdateMetrics(_allSuggestions);

                int index = 0;
                foreach (var suggestion in _allSuggestions)
                {
                    try
                    {
                        var card = CreateSuggestionCard(suggestion, index);
                        if (card != null)
                        {
                            SuggestionsPanel.Children.Add(card);
                            Console.WriteLine($"[Sidebar] Added card #{index} for suggestion: '{suggestion.OriginalText}' -> '{suggestion.suggestion}'");
                        }
                        else
                        {
                            Console.WriteLine($"[Sidebar] WARNING: CreateSuggestionCard returned null for suggestion #{index}");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[Sidebar] ERROR creating card for suggestion #{index}: {ex.Message}");
                        Console.WriteLine($"[Sidebar] Stack trace: {ex.StackTrace}");
                    }
                    index++;
                }

                Console.WriteLine($"[Sidebar] Total cards in panel: {SuggestionsPanel.Children.Count}");
                this.Show();
                Console.WriteLine("[Sidebar] Sidebar shown with all suggestions");
            });
        }

        private void UpdateMetrics(List<SuggestionVisual> suggestions)
        {
            // Calculate metrics based on suggestions
            // For now, using mock calculations - can be enhanced with real AI metrics
            int totalSuggestions = suggestions.Count;
            int spellingCount = suggestions.Count(s => s.type?.ToLower() == "spelling");
            int grammarCount = suggestions.Count(s => s.type?.ToLower() == "grammar");
            int structureCount = suggestions.Count(s => s.type?.ToLower() == "structure");

            // Mock score calculation (0-100)
            int score = Math.Max(0, 100 - (totalSuggestions * 10));
            ScoreText.Text = score.ToString();

            // Mock relevancy (lower is worse, shown in red)
            int relevancy = Math.Max(0, 100 - (spellingCount * 20) - (grammarCount * 15));
            RelevancyText.Text = relevancy.ToString();

            // Mock clarity (lower is worse, shown in orange)
            int clarity = Math.Max(0, 100 - (grammarCount * 15) - (structureCount * 10));
            ClarityText.Text = clarity.ToString();

            // Structure is usually high
            StructureText.Text = "100";
        }

        private Border CreateSuggestionCard(SuggestionVisual suggestion, int index)
        {
            if (suggestion == null)
            {
                Console.WriteLine($"[Sidebar] WARNING: CreateSuggestionCard called with null suggestion at index {index}");
                return new Border { Background = Brushes.Transparent, Height = 0 };
            }

            var border = new Border
            {
                Background = Brushes.White,
                BorderBrush = new SolidColorBrush(Color.FromRgb(224, 224, 224)),
                BorderThickness = new Thickness(0, 0, 0, 1),
                Margin = new Thickness(0, 0, 0, 0),
                Padding = new Thickness(0)
            };

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(4) }); // Colored bar
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) }); // Content
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(32) }); // Info icon

            // Colored vertical bar on left
            var colorBar = new Border
            {
                Background = GetBrushForType(suggestion.type),
                Width = 4
            };
            Grid.SetColumn(colorBar, 0);
            grid.Children.Add(colorBar);

            // Content area
            var contentPanel = new StackPanel
            {
                Margin = new Thickness(16, 12, 12, 12)
            };
            Grid.SetColumn(contentPanel, 1);
            grid.Children.Add(contentPanel);

            // Title text (e.g., "Spelling mistake detected")
            var titleText = GetTitleForType(suggestion.type);
            var titleBlock = new TextBlock
            {
                Text = titleText,
                FontSize = 13,
                FontWeight = FontWeights.Medium,
                Foreground = new SolidColorBrush(Color.FromRgb(26, 26, 26)),
                Margin = new Thickness(0, 0, 0, 10)
            };
            contentPanel.Children.Add(titleBlock);

            // Original text → Suggested text with arrow
            var textPanel = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                Margin = new Thickness(0, 0, 0, 12)
            };

            // Original text in quotes with color
            var originalColor = GetBrushForType(suggestion.type);
            var originalRun = new System.Windows.Documents.Run($"\"{suggestion.OriginalText ?? ""}\"");
            originalRun.Foreground = originalColor;

            var originalTextBlock = new TextBlock
            {
                FontSize = 13,
                FontWeight = FontWeights.Regular
            };
            originalTextBlock.Inlines.Add(originalRun);
            textPanel.Children.Add(originalTextBlock);

            // Arrow
            var arrowText = new TextBlock
            {
                Text = " → ",
                FontSize = 13,
                Foreground = new SolidColorBrush(Color.FromRgb(128, 128, 128)),
                Margin = new Thickness(4, 0, 4, 0)
            };
            textPanel.Children.Add(arrowText);

            // Suggested text in quotes with color
            var suggestionRun = new System.Windows.Documents.Run($"\"{suggestion.suggestion ?? ""}\"");
            suggestionRun.Foreground = originalColor;

            var suggestionTextBlock = new TextBlock
            {
                FontSize = 13,
                FontWeight = FontWeights.Regular
            };
            suggestionTextBlock.Inlines.Add(suggestionRun);
            textPanel.Children.Add(suggestionTextBlock);

            contentPanel.Children.Add(textPanel);

            // Buttons
            var buttonPanel = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                HorizontalAlignment = HorizontalAlignment.Left
            };

            // Accept button with rounded corners using Border wrapper
            var acceptBorderWrapper = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(227, 242, 253)),
                CornerRadius = new CornerRadius(4),
                Padding = new Thickness(16, 8, 16, 8),
                Margin = new Thickness(0, 0, 8, 0),
                Cursor = System.Windows.Input.Cursors.Hand
            };
            var acceptButton = new Button
            {
                Content = "Accept",
                Background = Brushes.Transparent,
                Foreground = new SolidColorBrush(Color.FromRgb(25, 118, 210)),
                FontWeight = FontWeights.Medium,
                FontSize = 12,
                BorderThickness = new Thickness(0),
                Cursor = System.Windows.Input.Cursors.Hand,
                Padding = new Thickness(0)
            };
            acceptButton.Tag = suggestion.id;
            acceptButton.Click += AcceptButton_Click;
            acceptBorderWrapper.Child = acceptButton;

            // Dismiss button with rounded corners using Border wrapper
            var dismissBorderWrapper = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(245, 245, 245)),
                CornerRadius = new CornerRadius(4),
                Padding = new Thickness(16, 8, 16, 8),
                Cursor = System.Windows.Input.Cursors.Hand
            };
            var dismissButton = new Button
            {
                Content = "Dismiss",
                Background = Brushes.Transparent,
                Foreground = new SolidColorBrush(Color.FromRgb(97, 97, 97)),
                FontWeight = FontWeights.Medium,
                FontSize = 12,
                BorderThickness = new Thickness(0),
                Cursor = System.Windows.Input.Cursors.Hand,
                Padding = new Thickness(0)
            };
            dismissButton.Tag = suggestion.id;
            dismissButton.Click += DismissButton_Click;
            dismissBorderWrapper.Child = dismissButton;

            buttonPanel.Children.Add(acceptBorderWrapper);
            buttonPanel.Children.Add(dismissBorderWrapper);
            contentPanel.Children.Add(buttonPanel);

            // Info icon on right
            var infoButton = new Button
            {
                Content = "ⓘ",
                Width = 24,
                Height = 24,
                Background = Brushes.Transparent,
                BorderThickness = new Thickness(0),
                Foreground = new SolidColorBrush(Color.FromRgb(128, 128, 128)),
                FontSize = 14,
                Cursor = System.Windows.Input.Cursors.Hand,
                Padding = new Thickness(0),
                Margin = new Thickness(0, 12, 12, 0),
                VerticalAlignment = VerticalAlignment.Top
            };
            Grid.SetColumn(infoButton, 2);
            grid.Children.Add(infoButton);

            border.Child = grid;
            return border;
        }

        private string GetTitleForType(string type)
        {
            switch (type?.ToLower())
            {
                case "spelling": return "Spelling mistake detected";
                case "grammar": return "Grammar error found";
                case "style": return "Style suggestion";
                case "punctuation": return "Formatting issue";
                case "dialect": return "Dialect suggestion";
                case "morphology": return "Morphology issue";
                case "structure": return "Structure improvement";
                case "formatting": return "Formatting issue";
                case "acronym": return "Acronym suggestion";
                default: return "Error detected";
            }
        }

        private void AcceptButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            var suggestionId = button?.Tag as string;

            Console.WriteLine($"[Sidebar] ========================================");
            Console.WriteLine($"[Sidebar] ACCEPT clicked for ID: {suggestionId}");

            if (!string.IsNullOrEmpty(suggestionId))
            {
                SuggestionAccepted?.Invoke(this, suggestionId);

                // Remove from list and rebuild UI
                _allSuggestions.RemoveAll(s => s.id == suggestionId);
                UpdateSuggestions(_allSuggestions);

                // Update floating button count
                App.FloatingBtn?.UpdateCount(_allSuggestions.Count);
                Console.WriteLine($"[Sidebar] Updated floating button count to: {_allSuggestions.Count}");

                // Close sidebar immediately after acceptance as requested
                this.Hide();
                Console.WriteLine("[Sidebar] Suggestion accepted, sidebar hidden");
            }
            Console.WriteLine($"[Sidebar] ========================================");
        }

        private void DismissButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            var suggestionId = button?.Tag as string;

            Console.WriteLine($"[Sidebar] Dismiss clicked for ID: {suggestionId}");

            if (!string.IsNullOrEmpty(suggestionId))
            {
                SuggestionDismissed?.Invoke(this, suggestionId);

                // Remove from list and rebuild UI
                _allSuggestions.RemoveAll(s => s.id == suggestionId);
                UpdateSuggestions(_allSuggestions);

                // Update floating button count
                App.FloatingBtn?.UpdateCount(_allSuggestions.Count);
                Console.WriteLine($"[Sidebar] Updated floating button count to: {_allSuggestions.Count}");
            }
        }

        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            Console.WriteLine("[Sidebar] Close button clicked - collapsing to floating button");
            CloseRequested?.Invoke(this, EventArgs.Empty);
        }

        private void ApplyAllButton_MouseLeftButtonDown(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            Console.WriteLine($"[Sidebar] Apply All button clicked - {_allSuggestions.Count} suggestions");
            // Collect all suggestion IDs
            var allIds = _allSuggestions.Select(s => s.id).ToList();
            if (allIds.Count > 0)
            {
                // Send all IDs at once via the new event
                SuggestionsAccepted?.Invoke(this, allIds);
            }

            // Clear all suggestions
            _allSuggestions.Clear();
            SuggestionsPanel.Children.Clear();

            // Update floating button count to 0
            App.FloatingBtn?.UpdateCount(0);
            Console.WriteLine("[Sidebar] All suggestions applied, count set to 0");

            // Hide sidebar after applying all
            this.Hide();
        }

        private void ApplyDiacriticsButton_MouseLeftButtonDown(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            // Prevent multiple clicks while processing
            if (_isDiacritizing)
            {
                Console.WriteLine("[Sidebar] Diacritics already in progress, ignoring click");
                return;
            }

            Console.WriteLine("[Sidebar] Apply Diacritics button clicked");

            // Show "Diacritizing..." and disable button
            ShowDiacritizingState();

            // Invoke the event to trigger API call
            ApplyDiacriticsRequested?.Invoke(this, EventArgs.Empty);
        }

        /// <summary>
        /// Shows "Diacritizing..." text and disables the button
        /// </summary>
        public void ShowDiacritizingState()
        {
            Dispatcher.Invoke(() =>
            {
                _isDiacritizing = true;

                if (ApplyDiacriticsText != null)
                {
                    ApplyDiacriticsText.Text = "Diacritizing...";
                }
                if (ApplyDiacriticsButton != null)
                {
                    ApplyDiacriticsButton.Cursor = System.Windows.Input.Cursors.Wait;
                    ApplyDiacriticsButton.Opacity = 0.7; // Dim to indicate disabled state
                    // Change background to indicate processing
                    ApplyDiacriticsButton.Background = new SolidColorBrush(Color.FromRgb(200, 220, 240)); // Lighter blue
                }
                Console.WriteLine("[Sidebar] Diacritics button set to 'Diacritizing...' state");
            });
        }

        /// <summary>
        /// Resets the button to normal "Apply Diacritics" state
        /// </summary>
        public void ResetDiacriticsButton()
        {
            Dispatcher.Invoke(() =>
            {
                _isDiacritizing = false;

                if (ApplyDiacriticsText != null)
                {
                    ApplyDiacriticsText.Text = "Apply Diacritics";
                }
                if (ApplyDiacriticsButton != null)
                {
                    ApplyDiacriticsButton.Cursor = System.Windows.Input.Cursors.Hand;
                    ApplyDiacriticsButton.Opacity = 1.0; // Full opacity
                    // Reset background to original color
                    ApplyDiacriticsButton.Background = new SolidColorBrush(Color.FromRgb(227, 242, 253)); // #E3F2FD
                }
                Console.WriteLine("[Sidebar] Diacritics button reset to normal state");
            });
        }

        private Brush GetBrushForType(string type)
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
                default: return Brushes.DarkGray;
            }
        }

        private Brush GetBorderBrushForType(string type)
        {
            var brush = GetBrushForType(type);
            if (brush is SolidColorBrush solidBrush)
            {
                var color = solidBrush.Color;
                var lighterColor = Color.FromArgb(100, color.R, color.G, color.B);
                return new SolidColorBrush(lighterColor);
            }
            return Brushes.LightGray;
        }
    }
}
