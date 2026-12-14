using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Threading;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal static class ReviewTransition
    {
        private const int TransitionsForcedDisabled = 3;

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr handle, int attribute, ref int value, int size);

        internal static void SkipOpening(Window window)
        {
            // QuickLook 4.6 prepares an HWND before its first Show. Do not touch
            // existing previews (including pinned windows) or create a handle.
            if (window == null || !window.CheckAccess() || window.GetType().FullName != "QuickLook.ViewerWindow" ||
                window.IsVisible || window.IsLoaded || window.Dispatcher.HasShutdownStarted) return;
            var helper = new WindowInteropHelper(window);
            var handle = helper.Handle;
            if (handle == IntPtr.Zero) return;
            try
            {
                // Match the host's ShowWithoutTransition just for the synchronous Show.
                // Schedule the reset first, even if Prepare/Show fails or a view is never attached.
                bool applied = false;
                window.Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
                {
                    if (!applied || helper.Handle != handle) return;
                    int reset = 0;
                    if (DwmSetWindowAttribute(handle, TransitionsForcedDisabled, ref reset, sizeof(int)) != 0)
                        PreviewTiming.Mark("transition-reset-failed");
                }));
                int disabled = 1;
                applied = DwmSetWindowAttribute(handle, TransitionsForcedDisabled, ref disabled, sizeof(int)) == 0;
                PreviewTiming.Mark(applied ? "skip-transition" : "transition-unchanged");
            }
            catch (DllNotFoundException) { }
            catch (EntryPointNotFoundException) { }
        }
    }
}
