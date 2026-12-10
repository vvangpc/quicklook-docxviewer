using System;
using System.IO;
using System.Windows;
using System.Reflection;
using System.Security;
using System.Xml;
using QuickLook.Common.Plugin;

[assembly: AssemblyVersion("1.26.1210.3")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.6.2")]
namespace QuickLook.Plugin.PatentDocxViewer
{
    public sealed class Plugin : IViewer
    {
        private Host host;
        public int Priority { get { return 10; } }
        public void Init() {}
        public bool CanHandle(string path)
        {
            if (string.IsNullOrEmpty(path)) return false;
            try {
                if (Path.GetFileName(path).StartsWith("~$",StringComparison.Ordinal)) return false;
                string ext=Path.GetExtension(path).ToLowerInvariant();
                if (ext==".doc" || ext==".xls") return !Directory.Exists(path);
                return ext==".docx" && Package.HasReviews(path);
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
            context.SetPreferredSizeFit(new Size(1180,820),0.92);
            context.CanResize = true;
            context.FullWindowDragging = false;
            context.TitlebarOverlap = false;
        }
        public void View(string path, ContextObject context)
        {
            Cleanup();
            host = new Host(Path.GetFullPath(path), context, this);
            context.Title = Path.GetFileName(path);
            context.ViewerContent = host;
            host.Start();
        }
        public void Cleanup() { if (host != null) host.Dispose(); host = null; }
    }
}
