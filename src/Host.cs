using System;
using System.IO;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using QuickLook.Common.Plugin;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class Host : Grid, IDisposable
    {
        private readonly string path;
        private readonly ContextObject context;
        private readonly Plugin owner;
        private readonly bool conversion;
        private CancellationTokenSource lifetime;
        private Window attachedWindow;
        private bool closeArmed;
        private ReviewManuscript manuscript;
        private ReviewPane review;
        private bool disposed;

        private OfficeConverter job;
        private string targetPath;
        private Button convertButton, existingButton, cancelButton;
        private TextBlock statusText;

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
            if (disposed || attachedWindow != null) return;
            attachedWindow = Window.GetWindow(this);
            if (attachedWindow != null)
            {
                attachedWindow.PreviewKeyDown += OnWindowKeyDown;
                attachedWindow.PreviewKeyUp += OnWindowKeyUp;
            }
        }

        private void OnUnloaded(object sender, RoutedEventArgs e)
        {
            closeArmed = false;
            if (attachedWindow != null)
            {
                attachedWindow.PreviewKeyDown -= OnWindowKeyDown;
                attachedWindow.PreviewKeyUp -= OnWindowKeyUp;
                attachedWindow = null;
            }
        }

        private void OnWindowKeyDown(object sender, KeyEventArgs e)
        {
            if (disposed || !IsVisible) return;
            var mods = Keyboard.Modifiers;
            if (conversion)
            {
                if (mods == (ModifierKeys.Control | ModifierKeys.Shift) && e.Key == Key.D)
                {
                    StartConversion();
                    e.Handled = true;
                }
                return;
            }
            if (review != null && mods == ModifierKeys.Control && e.Key == Key.C)
            {
                review.CopySelection();
                e.Handled = true;
                return;
            }
            if (review != null && review.FilterOpen && mods == ModifierKeys.None && e.Key == Key.Escape)
            {
                review.CloseFilter();
                closeArmed = false;
                e.Handled = true;
                return;
            }
            if (mods == ModifierKeys.None && (e.Key == Key.Escape || e.Key == Key.Space))
            {
                if (e.Key == Key.Space && Keyboard.FocusedElement is Button) return;
                if (!e.IsRepeat) closeArmed = true;
                if (e.Key == Key.Space) e.Handled = true;
            }
        }

        private void OnWindowKeyUp(object sender, KeyEventArgs e)
        {
            if (!closeArmed || (e.Key != Key.Escape && e.Key != Key.Space)) return;
            closeArmed = false;
            if (disposed || Keyboard.Modifiers != ModifierKeys.None || attachedWindow == null) return;
            attachedWindow.Close();
            e.Handled = true;
        }

        private static Button MakeButton(string label, Action action)
        {
            var button = new Button {
                Content = label, Margin = new Thickness(4), Padding = new Thickness(12, 5, 12, 5),
                Background = Brushes.White, Foreground = Brushes.Black, BorderBrush = Brushes.LightGray
            };
            button.Click += (sender, args) => action();
            return button;
        }

        private static TextBlock MakeLabel(string text)
        {
            return new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap, Foreground = Brushes.Black, Margin = new Thickness(8) };
        }

        internal void Start()
        {
            if (conversion)
            {
                ShowConversion();
                context.IsBusy = false;
                return;
            }
            Task<ReviewManuscript> task;
            owner.TakePreload(path, out lifetime, out task);
            if (task.Status == TaskStatus.RanToCompletion)
            {
                AttachManuscript(task.Result);
                context.IsBusy = false;
                return;
            }
            AwaitRead(task);
        }

        private void Reload()
        {
            if (disposed) return;
            if (lifetime != null) { lifetime.Cancel(); lifetime.Dispose(); }
            lifetime = new CancellationTokenSource();
            var token = lifetime.Token;
            if (review != null) { review.Dispose(); review = null; }
            Children.Clear();
            context.IsBusy = true;
            AwaitRead(Task.Run(() => ReviewReader.Read(path, token), token));
        }

        private void AttachManuscript(ReviewManuscript loaded)
        {
            if (disposed)
            {
                if (loaded != null) loaded.Dispose();
                return;
            }
            if (review != null) { review.Dispose(); review = null; }
            if (manuscript != null) manuscript.Dispose();
            manuscript = loaded;
            review = new ReviewPane(manuscript);
            Children.Clear();
            Children.Add(review);
        }

        private async void AwaitRead(Task<ReviewManuscript> task)
        {
            try
            {
                var loaded = await task;
                AttachManuscript(loaded);
            }
            catch (Exception error)
            {
                if (disposed) return;
                if (review != null) { review.Dispose(); review = null; }
                if (manuscript != null) { manuscript.Dispose(); manuscript = null; }
                var panel = new StackPanel { Margin = new Thickness(28) };
                panel.Children.Add(MakeLabel(error.GetBaseException().Message));
                panel.Children.Add(MakeButton("重新加载", Reload));
                Children.Clear();
                Children.Add(panel);
            }
            finally
            {
                if (!disposed) context.IsBusy = false;
            }
        }

        private void ShowConversion()
        {
            targetPath = OfficeConverter.Target(path);
            var panel = new StackPanel {
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = HorizontalAlignment.Center,
                MaxWidth = 620
            };
            var name = MakeLabel(Path.GetFileName(path));
            name.FontSize = 20;
            convertButton = MakeButton("", StartConversion);
            existingButton = MakeButton("查看已有 " + Path.GetExtension(targetPath), () => OpenResult(targetPath, false));
            cancelButton = MakeButton("取消转换", () => { if (job != null) job.Cancel(); });
            statusText = MakeLabel("");
            panel.Children.Add(name);
            panel.Children.Add(convertButton);
            panel.Children.Add(existingButton);
            panel.Children.Add(cancelButton);
            panel.Children.Add(statusText);
            Children.Add(panel);
            RefreshConversion();
        }

        private void RefreshConversion()
        {
            bool exists = File.Exists(targetPath);
            existingButton.Visibility = exists ? Visibility.Visible : Visibility.Collapsed;
            convertButton.Content = exists ? "转换为新副本" : "转为 " + Path.GetExtension(targetPath);
            existingButton.IsEnabled = convertButton.IsEnabled = job == null;
            cancelButton.Visibility = job == null ? Visibility.Collapsed : Visibility.Visible;
        }

        private async void StartConversion()
        {
            if (job != null || disposed) return;
            try
            {
                job = new OfficeConverter(path);
                RefreshConversion();
                statusText.Text = "正在转换…";
                string output = await job.Start();
                if (!disposed) OpenResult(output, true);
            }
            catch (Exception ex) { if (!disposed) statusText.Text = ex.Message; }
            finally
            {
                job = null;
                if (!disposed) RefreshConversion();
            }
        }

        private void OpenResult(string output, bool created)
        {
            if (disposed || !ReferenceEquals(context.ViewerContent, this)) return;
            string prefix = (created ? "已保存：" : "文件：") + output + "\n预览失败：";
            try
            {
                var target = new QuickLookWindow(Window.GetWindow(this));
                target.Show(output, prefix, "预览", () =>
                    !disposed && IsVisible && ReferenceEquals(context.ViewerContent, this) && target.Owns(owner));
            }
            catch (Exception ex)
            {
                string message = prefix + ex.GetBaseException().Message;
                if (!disposed) statusText.Text = message;
                else MessageBox.Show(message, "预览");
            }
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            if (lifetime != null)
            {
                try { lifetime.Cancel(); }
                finally { lifetime.Dispose(); lifetime = null; }
            }
            OnUnloaded(null, null);
            Loaded -= OnLoaded;
            Unloaded -= OnUnloaded;
            if (review != null) { review.Dispose(); review = null; }
            Children.Clear();
            if (manuscript != null) { manuscript.Dispose(); manuscript = null; }
        }
    }

    internal sealed class QuickLookWindow
    {
        private const BindingFlags Members = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance;
        private static readonly DependencyProperty RefreshProperty = DependencyProperty.RegisterAttached(
            "PinnedRefresh", typeof(PinnedRefresh), typeof(QuickLookWindow));

        internal readonly Window Window;
        private readonly Func<bool> pinned;
        private readonly Func<IViewer> plugin;
        private readonly FieldInfo path;
        private readonly Action unload;
        private readonly Action<IViewer, string, Action<string, ExceptionDispatchInfo>> begin;

        internal QuickLookWindow(Window window)
        {
            if (window == null || window.GetType().FullName != "QuickLook.ViewerWindow")
                throw new InvalidOperationException("当前嵌入窗口不支持切换宿主路径。");
            Window = window;
            var type = window.GetType();
            pinned = (Func<bool>)Delegate.CreateDelegate(typeof(Func<bool>), window, "get_Pinned");
            plugin = (Func<IViewer>)Delegate.CreateDelegate(typeof(Func<IViewer>), window, "get_Plugin");
            path = Field(type, "_path");
            unload = (Action)Delegate.CreateDelegate(typeof(Action), window, "UnloadPlugin");
            begin = (Action<IViewer, string, Action<string, ExceptionDispatchInfo>>)Delegate.CreateDelegate(
                typeof(Action<IViewer, string, Action<string, ExceptionDispatchInfo>>), window, "BeginShow");
        }

        private static FieldInfo Field(Type type, string name)
        {
            var field = type.GetField(name, Members);
            if (field == null) throw new MissingFieldException(type.FullName, name);
            return field;
        }

        private object Manager(string name)
        {
            var type = Window.GetType().Assembly.GetType("QuickLook." + name, true);
            var getter = type.GetMethod("GetInstance", BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static);
            if (getter == null) throw new MissingMethodException(type.FullName, "GetInstance");
            return getter.Invoke(null, null);
        }

        internal bool Owns(IViewer owner)
        {
            return Window.IsVisible && owner != null && ReferenceEquals(plugin(), owner);
        }

        internal bool PinnedProduct(string file)
        {
            return Window.IsVisible && pinned() &&
                string.Equals((string)path.GetValue(Window), file, StringComparison.OrdinalIgnoreCase);
        }

        internal void Show(string file, string prefix, string title, Func<bool> current)
        {
            if (!current()) return;
            var original = plugin();
            if (!File.Exists(file)) throw new FileNotFoundException("找不到目标文件。", file);
            var matcher = Manager("PluginManager");
            var find = (Func<string, IViewer>)Delegate.CreateDelegate(typeof(Func<string, IViewer>), matcher, "FindMatch");
            var viewer = find(file);
            if (!current() || !Owns(original)) return;
            if (viewer == null) throw new InvalidOperationException("找不到可用的预览插件。");
            if (!pinned())
            {
                var manager = Manager("ViewWindowManager");
                var type = manager.GetType();
                if (!ReferenceEquals(Field(type, "_viewerWindow").GetValue(manager), Window)) return;
                Field(type, "_invokedPath").SetValue(manager, file);
            }
            unload();
            begin(viewer, file, (p, ex) =>
            {
                if (Window.IsVisible) MessageBox.Show(Window, prefix + ex.SourceException.Message, title);
            });
            PinnedRefresh.Attach(this, file);
        }

        private sealed class PinnedRefresh
        {
            private readonly QuickLookWindow target;
            private readonly string file;

            private PinnedRefresh(QuickLookWindow target, string file)
            {
                this.target = target;
                this.file = file;
                target.Window.PreviewKeyDown += OnKeyDown;
                target.Window.Closed += OnClosed;
            }

            internal static void Attach(QuickLookWindow target, string file)
            {
                var existing = target.Window.GetValue(RefreshProperty) as PinnedRefresh;
                if (existing != null && existing.target == target && existing.file == file) return;
                if (existing != null) existing.Detach();
                target.Window.SetValue(RefreshProperty, new PinnedRefresh(target, file));
            }

            private bool Current()
            {
                return ReferenceEquals(target.Window.GetValue(RefreshProperty), this) && target.PinnedProduct(file);
            }

            private void OnKeyDown(object sender, KeyEventArgs e)
            {
                if (e.Key != Key.F5 || Keyboard.Modifiers != ModifierKeys.None || !Current()) return;
                e.Handled = true;
                string prefix = file + "\n";
                try { target.Show(file, prefix, "刷新失败", Current); }
                catch (Exception ex)
                {
                    if (target.Window.IsVisible)
                        MessageBox.Show(target.Window, prefix + ex.GetBaseException().Message, "刷新失败");
                }
            }

            private void OnClosed(object sender, EventArgs e) { Detach(); }

            private void Detach()
            {
                target.Window.PreviewKeyDown -= OnKeyDown;
                target.Window.Closed -= OnClosed;
                target.Window.ClearValue(RefreshProperty);
            }
        }
    }
}
