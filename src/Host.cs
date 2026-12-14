using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using QuickLook.Common.Plugin;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed partial class Host : Grid, IDisposable
    {
        private readonly string path;
        private readonly ContextObject context;
        private readonly Plugin owner;
        private readonly bool conversion;
        private readonly CancellationTokenSource lifetime = new CancellationTokenSource();
        private WindowKeys keys;
        private ReviewManuscript manuscript;
        private ReviewPane review;
        private bool disposed;

        internal Host(string path, ContextObject context, Plugin owner, bool conversion)
        {
            this.path = path;
            this.context = context;
            this.owner = owner;
            this.conversion = conversion;
            Background = Brushes.White;
            TextElement.SetForeground(this, Brushes.Black);
            TextElement.SetFontFamily(this, new FontFamily("Microsoft YaHei UI"));
            Loaded += OnLoaded;
            Unloaded += OnUnloaded;
        }

        private void OnLoaded(object sender, RoutedEventArgs e)
        {
            if (keys == null && !disposed) keys = new WindowKeys(this, Command);
        }

        private void OnUnloaded(object sender, RoutedEventArgs e)
        {
            if (keys != null) keys.Dispose();
            keys = null;
        }

        private static Button Button(string label, Action action)
        {
            var button = new Button { Content = label, Margin = new Thickness(4), Padding = new Thickness(12, 5, 12, 5),
                Background = Brushes.White, Foreground = Brushes.Black, BorderBrush = Brushes.LightGray };
            button.Click += (sender, args) => action();
            return button;
        }

        private static TextBlock Label(string text)
        {
            return new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap, Foreground = Brushes.Black, Margin = new Thickness(8) };
        }

        internal async void Start()
        {
            if (conversion)
            {
                ShowConversion();
                context.IsBusy = false;
                return;
            }
            var token = lifetime.Token;
            try
            {
                var loaded = await Task.Run(() => ReviewReader.Read(path, token), token);
                PreviewTiming.Mark("read");
                if (disposed)
                {
                    loaded.Dispose();
                    return;
                }
                manuscript = loaded;
                review = new ReviewPane(manuscript);
                Children.Clear();
                Children.Add(review);
            }
            catch (Exception error)
            {
                if (disposed) return;
                if (manuscript != null) { manuscript.Dispose(); manuscript = null; }
                review = null;
                var panel = new StackPanel { Margin = new Thickness(28) };
                panel.Children.Add(Label(error.GetBaseException().Message));
                panel.Children.Add(Button("重新加载", () => { Children.Clear(); context.IsBusy = true; Start(); }));
                Children.Clear();
                Children.Add(panel);
            }
            finally
            {
                if (!disposed) context.IsBusy = false;
            }
        }

        private Action Command(int key, bool ctrl, bool shift, bool alt)
        {
            if (disposed) return null;
            if (conversion)
                return ctrl && shift && !alt && key == 68 ? (Action)StartConversion : null;
            if (review != null && review.FilterOpen)
                return key == 27 ? (Action)review.CloseFilter : null;
            if (!ctrl && !alt && !shift && (key == 27 || key == 32))
                return () => { var window = Window.GetWindow(this); if (window != null) window.Close(); };
            if (review != null && ctrl && !shift && !alt && key == 67) return review.CopySelection;
            return null;
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            lifetime.Cancel();
            lifetime.Dispose();
            OnUnloaded(null, null);
            Loaded -= OnLoaded;
            Unloaded -= OnUnloaded;
            Children.Clear();
            review = null;
            if (manuscript != null) { manuscript.Dispose(); manuscript = null; }
        }
    }
}
