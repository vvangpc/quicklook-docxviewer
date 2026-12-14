using System;
using System.IO;
using System.Windows;
using System.Reflection;
using System.Security;
using System.Xml;
using QuickLook.Common.Plugin;

[assembly: AssemblyVersion("1.26.1214.2")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.6.2")]
namespace QuickLook.Plugin.PatentDocxViewer
{
    public sealed class Plugin : IViewer
    {
        private Host host;
        private static readonly ReviewWarmup Warmup = new ReviewWarmup();
        public int Priority { get { return 10; } }
        public void Init()
        {
            var app = Application.Current;
            if (app != null) Warmup.Schedule(app.Dispatcher);
        }
        private enum Preview { None, Review, Conversion }

        private static Preview Classify(string path)
        {
            if (string.IsNullOrEmpty(path) || Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal))
                return Preview.None;
            switch (Path.GetExtension(path).ToLowerInvariant())
            {
                case ".docx": return Preview.Review;
                case ".doc":
                case ".xls": return Preview.Conversion;
                default: return Preview.None;
            }
        }

        public bool CanHandle(string path)
        {
            try {
                var kind = Classify(path);
                if (kind == Preview.None) return false;
                Warmup.Cancel();
                if (kind == Preview.Conversion) return !Directory.Exists(path);
                PreviewTiming.Mark("probe");
                bool matched = ReviewProbe.HasReviews(path);
                PreviewTiming.Mark("probed");
                return matched;
            } catch (IOException) { return false; }
              catch (InvalidDataException) { return false; }
              catch (UnauthorizedAccessException) { return false; }
              catch (SecurityException) { return false; }
              catch (XmlException) { return false; }
              catch (ArgumentException) { return false; }
              catch (NotSupportedException) { return false; }
        }
        public void Prepare(string path, ContextObject context)
        {
            if (Classify(path) == Preview.Review)
                ReviewTransition.SkipOpening(context.Source as Window);
            context.SetPreferredSizeFit(new Size(1180,820),0.92);
            context.CanResize = true;
            context.FullWindowDragging = false;
            context.TitlebarOverlap = false;
        }
        public void View(string path, ContextObject context)
        {
            PreviewTiming.Mark("view");
            Cleanup();
            var kind = Classify(path);
            if (kind == Preview.None) throw new NotSupportedException("不支持此文件类型。");
            host = new Host(Path.GetFullPath(path), context, this, kind == Preview.Conversion);
            context.Title = Path.GetFileName(path);
            context.ViewerContent = host;
            host.Start();
        }
        public void Cleanup() { if (host != null) host.Dispose(); host = null; }
    }
}
