using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Threading;
using QuickLook.Common.Plugin;

[assembly: AssemblyVersion("1.26.1221.1")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.6.2")]
namespace QuickLook.Plugin.PatentDocxViewer
{
    public sealed class Plugin : IViewer
    {
        private const int DwmTransitionsForcedDisabled = 3;

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr handle, int attribute, ref int value, int size);

        private enum PreviewKind { None, Docx, Conversion }

        private Host host;
        private string preloadPath;
        private CancellationTokenSource preloadCancel;
        private Task<ReviewManuscript> preloadTask;

        public int Priority { get { return 10; } }

        public void Init() { }

        private static PreviewKind Classify(string path)
        {
            if (string.IsNullOrEmpty(path)) return PreviewKind.None;
            string name = Path.GetFileName(path);
            if (string.IsNullOrEmpty(name) || name.StartsWith("~$", StringComparison.Ordinal))
                return PreviewKind.None;
            switch (Path.GetExtension(path).ToLowerInvariant())
            {
                case ".docx": return PreviewKind.Docx;
                case ".doc":
                case ".xls": return PreviewKind.Conversion;
                default: return PreviewKind.None;
            }
        }

        public bool CanHandle(string path)
        {
            try
            {
                return Classify(path) != PreviewKind.None && File.Exists(path);
            }
            catch
            {
                return false;
            }
        }

        public void Prepare(string path, ContextObject context)
        {
            if (Classify(path) == PreviewKind.Docx)
            {
                SkipOpeningTransition(context.Source as Window);
                StartPreload(Path.GetFullPath(path));
            }
            context.SetPreferredSizeFit(new Size(1180, 820), 0.92);
            context.CanResize = true;
            context.FullWindowDragging = false;
            context.TitlebarOverlap = false;
        }

        public void View(string path, ContextObject context)
        {
            if (host != null) { host.Dispose(); host = null; }
            var kind = Classify(path);
            if (kind == PreviewKind.None) throw new NotSupportedException("不支持此文件类型。");
            string fullPath = Path.GetFullPath(path);
            host = new Host(fullPath, context, this, kind == PreviewKind.Conversion);
            context.Title = Path.GetFileName(path);
            context.ViewerContent = host;
            host.Start();
        }

        public void Cleanup()
        {
            CancelPreload();
            if (host != null) { host.Dispose(); host = null; }
        }

        private void StartPreload(string fullPath)
        {
            CancelPreload();
            preloadPath = fullPath;
            preloadCancel = new CancellationTokenSource();
            var token = preloadCancel.Token;
            preloadTask = Task.Run(() => ReviewReader.Read(fullPath, token), token);
        }

        internal void TakePreload(string fullPath, out CancellationTokenSource cts, out Task<ReviewManuscript> task)
        {
            if (preloadTask != null && string.Equals(preloadPath, fullPath, StringComparison.OrdinalIgnoreCase))
            {
                cts = preloadCancel;
                task = preloadTask;
                preloadPath = null;
                preloadCancel = null;
                preloadTask = null;
                return;
            }
            CancelPreload();
            cts = new CancellationTokenSource();
            var token = cts.Token;
            task = Task.Run(() => ReviewReader.Read(fullPath, token), token);
        }

        private void CancelPreload()
        {
            var cts = preloadCancel;
            var task = preloadTask;
            preloadPath = null;
            preloadCancel = null;
            preloadTask = null;
            if (cts != null)
            {
                try { cts.Cancel(); }
                finally { cts.Dispose(); }
            }
            if (task != null)
            {
                task.ContinueWith(t =>
                {
                    if (t.IsFaulted) { var ignored = t.Exception; }
                    else if (t.Status == TaskStatus.RanToCompletion && t.Result != null) t.Result.Dispose();
                }, TaskContinuationOptions.ExecuteSynchronously);
            }
        }

        private static void SkipOpeningTransition(Window window)
        {
            if (window == null || !window.CheckAccess() || window.GetType().FullName != "QuickLook.ViewerWindow" ||
                window.IsVisible || window.IsLoaded || window.Dispatcher.HasShutdownStarted) return;
            var helper = new WindowInteropHelper(window);
            var handle = helper.Handle;
            if (handle == IntPtr.Zero) return;
            try
            {
                bool applied = false;
                window.Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
                {
                    if (!applied || helper.Handle != handle) return;
                    int reset = 0;
                    DwmSetWindowAttribute(handle, DwmTransitionsForcedDisabled, ref reset, sizeof(int));
                }));
                int disabled = 1;
                applied = DwmSetWindowAttribute(handle, DwmTransitionsForcedDisabled, ref disabled, sizeof(int)) == 0;
            }
            catch (DllNotFoundException) { }
            catch (EntryPointNotFoundException) { }
        }
    }
}
