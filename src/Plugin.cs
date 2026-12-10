using System;
using System.IO;
using System.Windows;
using System.Reflection;
using QuickLook.Common.Plugin;

[assembly: AssemblyVersion("1.26.1210.1")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.6.2")]
namespace QuickLook.Plugin.PatentDocxViewer
{
    public sealed class Plugin : IViewer
    {
        internal static readonly string Home = Path.GetDirectoryName(typeof(Plugin).Assembly.Location);
        private Host host;
        internal bool ForcePerspective;
        public int Priority { get { return 10; } }
        public void Init() { System.Threading.Tasks.Task.Run((Action)SessionFiles.Sweep); }
        public bool CanHandle(string path)
        {
            if (string.IsNullOrEmpty(path) || Directory.Exists(path) || Path.GetFileName(path).StartsWith("~$")) return false;
            string ext = Path.GetExtension(path).ToLowerInvariant();
            return ext == ".docx" || ext == ".doc" || ext == ".xls";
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
            host.Start(ForcePerspective);
        }
        public void Cleanup() { if (host != null) host.Dispose(); host = null; }
    }
}
