using System;
using System.IO;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Windows;
using QuickLook.Common.Plugin;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // QuickLook 4.6 keeps the preview switch and the main window's F5 path private.
    // Bind the complete switch before unloading anything in the current window.
    internal sealed class QuickLookWindow
    {
        private const BindingFlags Members = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance;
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
            // Matching calls other plugins. Recheck the originating session before switching.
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
            begin(viewer, file, (p, ex) => {
                if (Window.IsVisible) MessageBox.Show(Window, prefix + ex.SourceException.Message, title);
            });
            ProductRefresh.Attach(this, file);
        }
    }
}
