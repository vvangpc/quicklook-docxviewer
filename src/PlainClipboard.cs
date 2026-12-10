using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal static class PlainClipboard
    {
        [DllImport("user32.dll",SetLastError=true)] private static extern bool OpenClipboard(IntPtr owner);
        [DllImport("user32.dll")] private static extern bool CloseClipboard();
        [DllImport("user32.dll",SetLastError=true)] private static extern bool EmptyClipboard();
        [DllImport("user32.dll",SetLastError=true)] private static extern IntPtr SetClipboardData(uint format,IntPtr data);
        [DllImport("kernel32.dll",SetLastError=true)] private static extern IntPtr GlobalAlloc(uint flags,UIntPtr bytes);
        [DllImport("kernel32.dll",SetLastError=true)] private static extern IntPtr GlobalLock(IntPtr data);
        [DllImport("kernel32.dll")] private static extern bool GlobalUnlock(IntPtr data);
        [DllImport("kernel32.dll")] private static extern IntPtr GlobalFree(IntPtr data);

        // Publish CF_UNICODETEXT immediately. OLE's delayed rendering also involves
        // unrelated clipboard owners and can block the preview's dispatcher.
        public static bool TrySet(IntPtr owner,string value)
        {
            if(owner==IntPtr.Zero || !OpenClipboard(owner))return false;
            IntPtr memory=IntPtr.Zero;
            try{
                byte[] bytes=Encoding.Unicode.GetBytes(value.Replace("\r\n","\n").Replace("\r","\n").Replace("\n","\r\n")+"\0");
                memory=GlobalAlloc(2,(UIntPtr)bytes.Length);
                if(memory==IntPtr.Zero)throw new OutOfMemoryException();
                IntPtr address=GlobalLock(memory);
                if(address==IntPtr.Zero)throw new Win32Exception();
                try{Marshal.Copy(bytes,0,address,bytes.Length);}finally{GlobalUnlock(memory);}
                if(!EmptyClipboard() || SetClipboardData(13,memory)==IntPtr.Zero)throw new Win32Exception();
                memory=IntPtr.Zero;
                return true;
            }finally{
                if(memory!=IntPtr.Zero)GlobalFree(memory);
                CloseClipboard();
            }
        }
    }
}
