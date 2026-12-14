# Compile the actual adapter against an in-memory host double. No QuickLook process or keyboard hook.
$ErrorActionPreference = 'Stop'
$source = Join-Path $PSScriptRoot '..\src'
$adapter = Get-Content (Join-Path $source 'QuickLookWindow.cs') -Raw -Encoding UTF8
$test = @"
$adapter
namespace System.Windows
{
    internal class Window { public bool IsVisible = true; }
    internal static class MessageBox { public static void Show(Window w, string text, string title) { throw new Exception(text); } }
}
namespace QuickLook.Common.Plugin { internal class IViewer { } }
namespace QuickLook.Plugin.PatentDocxViewer
{
    internal static class ProductRefresh
    {
        public static int Attached;
        public static void Attach(QuickLookWindow target, string file) { Attached++; }
    }
}
namespace QuickLook
{
    using Plugin.PatentDocxViewer;
    internal class ViewerWindow : Window
    {
        public bool Pinned { get; set; }
        public IViewer Plugin { get; set; }
        internal string _path = "source.doc";
        public int Unloads;
        private void UnloadPlugin() { ++Unloads; Plugin = null; }
        private void BeginShow(IViewer viewer, string file, Action<string, ExceptionDispatchInfo> failed)
        { Plugin = viewer; _path = file; }
    }
    internal class PluginManager
    {
        internal static PluginManager GetInstance() { return new PluginManager(); }
        internal static Func<IViewer> Match;
        private IViewer FindMatch(string path) { return Match(); }
    }
    internal class ViewWindowManager
    {
        private static ViewWindowManager instance = new ViewWindowManager();
        internal static ViewWindowManager GetInstance() { return instance; }
        internal ViewerWindow _viewerWindow;
        internal string _invokedPath = "source.doc";
    }
    public static class HostChecks
    {
        private static void Check(bool ok, string name)
        {
            if (!ok) throw new Exception(name);
            Console.WriteLine("PASS " + name);
        }
        public static void Run(string file)
        {
            var main = ViewWindowManager.GetInstance();
            var owner = new IViewer();
            var window = new ViewerWindow { Plugin = owner };
            var adapter = new QuickLookWindow(window);
            Func<bool> current = () => adapter.Owns(owner);
            Action open = () => adapter.Show(file, "", "", current);
            main._viewerWindow = window;
            PluginManager.Match = () => null;
            bool failed = false;
            try { open(); } catch (InvalidOperationException) { failed = true; }
            Check(failed && window.Unloads == 0 && main._invokedPath == "source.doc", "no match preserves current preview");
            PluginManager.Match = () => { window.Plugin = new IViewer(); return new IViewer(); };
            open();
            Check(window.Unloads == 0, "owner changed during matching");
            window.Plugin = owner;
            main._viewerWindow = new ViewerWindow();
            PluginManager.Match = () => new IViewer();
            open();
            Check(window.Unloads == 0, "inactive main window ignored");
            main._viewerWindow = window;
            open();
            Check(window.Unloads == 1 && window.Plugin != null && main._invokedPath == file && ProductRefresh.Attached == 1,
                "main preview and refresh path switched");
            main._viewerWindow = new ViewerWindow();
            main._invokedPath = "other";
            window.Pinned = true;
            window.Plugin = owner;
            open();
            Check(window.Unloads == 2 && main._invokedPath == "other", "pinned preview independent of manager");
            Func<bool> pinned = () => adapter.PinnedProduct(file);
            adapter.Show(file, "", "", pinned);
            Check(window.Unloads == 3 && main._invokedPath == "other", "pinned F5");
            window._path = "other";
            adapter.Show(file, "", "", pinned);
            Check(window.Unloads == 3, "stale pinned F5 ignored");
        }
    }
}
"@
Add-Type -TypeDefinition $test -Language CSharp
[QuickLook.HostChecks]::Run($PSCommandPath)

# Check the local host's private signatures without invoking its singletons or constructing a window.
$quicklook = Join-Path $env:LOCALAPPDATA 'Programs\QuickLook'
$exe = [Reflection.Assembly]::LoadFrom((Join-Path $quicklook 'QuickLook.exe'))
$common = [Reflection.Assembly]::LoadFrom((Join-Path $quicklook 'QuickLook.Common.dll'))
$viewer = $common.GetType('QuickLook.Common.Plugin.IViewer', $true)
$window = $exe.GetType('QuickLook.ViewerWindow', $true)
$manager = $exe.GetType('QuickLook.ViewWindowManager', $true)
$matcher = $exe.GetType('QuickLook.PluginManager', $true)
$instance = [Reflection.BindingFlags]'Public,NonPublic,Instance'
$static = [Reflection.BindingFlags]'Public,NonPublic,Static'
$failure = [Action[string,System.Runtime.ExceptionServices.ExceptionDispatchInfo]]
function Check-Method([type]$owner, $flags, $name, [type]$result, [type[]]$parameters = @()) {
    $method = $owner.GetMethod($name, $flags, $null, $parameters, $null)
    if (!$method -or $method.ReturnType -ne $result) { throw "Incompatible QuickLook method $owner.$name" }
}
Check-Method $matcher $static GetInstance $matcher
Check-Method $manager $static GetInstance $manager
Check-Method $matcher $instance FindMatch $viewer @([string])
Check-Method $window $instance get_Pinned ([bool])
Check-Method $window $instance get_Plugin $viewer
Check-Method $window $instance UnloadPlugin ([void])
Check-Method $window $instance BeginShow ([void]) @($viewer, [string], $failure)
if ($window.GetField('_path', $instance).FieldType -ne [string] -or
    $manager.GetField('_invokedPath', $instance).FieldType -ne [string] -or
    $manager.GetField('_viewerWindow', $instance).FieldType -ne $window) {
    throw 'Incompatible QuickLook window fields'
}
Write-Output "PASS installed QuickLook $($exe.GetName().Version) host signatures"
