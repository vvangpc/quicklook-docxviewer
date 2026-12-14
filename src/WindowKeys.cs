using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Threading;
namespace QuickLook.Plugin.PatentDocxViewer
{
    // Only commands for the foreground preview are intercepted.
    internal sealed class WindowKeys : IDisposable
    {
        private delegate IntPtr Hook(int code,IntPtr message,IntPtr data);
        [DllImport("user32.dll")] private static extern IntPtr SetWindowsHookEx(int id,Hook callback,IntPtr module,uint thread);
        [DllImport("user32.dll")] private static extern bool UnhookWindowsHookEx(IntPtr h);
        [DllImport("user32.dll")] private static extern IntPtr CallNextHookEx(IntPtr h,int code,IntPtr msg,IntPtr data);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int key);
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode)] private static extern IntPtr GetModuleHandle(string name);
        private readonly Hook callback;
        private readonly FrameworkElement surface;
        private readonly Func<int,bool,bool,bool,Action> command;
        private readonly IntPtr hwnd;
        private IntPtr handle;
        private readonly HashSet<int> pressed=new HashSet<int>();
        private readonly Dictionary<int,Action> onRelease=new Dictionary<int,Action>();
        public WindowKeys(FrameworkElement surface,Func<int,bool,bool,bool,Action> command)
        {
            this.surface=surface;this.command=command;
            var w=surface as Window??Window.GetWindow(surface); if(w==null) return;
            hwnd=new WindowInteropHelper(w).Handle;
            callback=ProcessKey;
            handle=SetWindowsHookEx(13,callback,GetModuleHandle(null),0);
        }
        private IntPtr ProcessKey(int code,IntPtr msg,IntPtr data)
        {
            try
            {
                if (code >= 0 && !Active()) Reset();
                else if (code >= 0 && Intercept(msg, data)) return new IntPtr(1);
            }
            catch (Exception error)
            {
                // Never propagate a managed command failure across the native hook.
                Reset();
                Trace.TraceWarning("QuickLook keyboard hook: {0}", error.Message);
            }
            return CallNextHookEx(handle,code,msg,data);
        }

        private bool Active()
        {
            return handle != IntPtr.Zero && GetForegroundWindow() == hwnd && surface.IsVisible;
        }

        private void Queue(Action action)
        {
            surface.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => {
                try { if (Active()) action(); }
                catch (Exception error) { Trace.TraceWarning("QuickLook command: {0}", error.Message); }
            }));
        }

        private bool Intercept(IntPtr msg, IntPtr data)
        {
            int key = Marshal.ReadInt32(data);
            if (msg.ToInt32() == 0x101 || msg.ToInt32() == 0x105)
            {
                if (!pressed.Remove(key)) return false;
                Action release;
                if (onRelease.TryGetValue(key, out release))
                {
                    onRelease.Remove(key);
                    Queue(release);
                }
                return true;
            }
            if (pressed.Contains(key)) return true;
            Action action = command(key, GetAsyncKeyState(17) < 0, GetAsyncKeyState(16) < 0, GetAsyncKeyState(18) < 0);
            if (action == null) return false;
            pressed.Add(key);
            if (key == 27 || key == 32) onRelease[key] = action;
            else Queue(action);
            return true;
        }
        private void Reset() { pressed.Clear(); onRelease.Clear(); }
        public void Dispose()
        {
            var old = handle;
            handle = IntPtr.Zero;
            Reset();
            if (old != IntPtr.Zero) UnhookWindowsHookEx(old);
        }
    }
}
