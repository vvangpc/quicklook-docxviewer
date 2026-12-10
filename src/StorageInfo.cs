using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
namespace QuickLook.Plugin.PatentDocxViewer
{
    internal static class StorageInfo
    {
        [ComImport,Guid("0000000B-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface Storage
        {
            [PreserveSig] int CreateStream([MarshalAs(UnmanagedType.LPWStr)]string name,uint mode,uint a,uint b,out IntPtr stream);
            [PreserveSig] int OpenStream([MarshalAs(UnmanagedType.LPWStr)]string name,IntPtr reserved,uint mode,uint reserved2,out IntPtr stream);
        }
        [DllImport("ole32.dll",CharSet=CharSet.Unicode)]
        private static extern int StgOpenStorage(string path,IntPtr priority,uint mode,IntPtr exclude,uint reserved,out Storage storage);
        internal static void ValidateLegacyContainer(string path,bool word)
        {
            // Office may silently import a truncated binary file as plain text.
            // Only inspect compound files here: Office also supports older non-OLE formats.
            var signature=new byte[]{0xd0,0xcf,0x11,0xe0,0xa1,0xb1,0x1a,0xe1};
            using(var input=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete)){
                var header=new byte[8];
                int count=input.Read(header,0,header.Length);
                if(count==0)throw new InvalidDataException("源文件为空。");
                if(!header.Take(count).SequenceEqual(signature.Take(count)))return;
                if(input.Length<512)throw new InvalidDataException("旧版 Office 文件头已截断。");
            }
            Storage storage;int result=StgOpenStorage(path,IntPtr.Zero,0x20,IntPtr.Zero,0,out storage);
            if(result==unchecked((int)0x80030020) || result==unchecked((int)0x80030021))return;
            if(result<0)throw new InvalidDataException("无法读取旧版 Office 文件的复合存储目录。");
            try{
                foreach(string name in word?new[]{"WordDocument"}:new[]{"Workbook","Book"}){
                    IntPtr stream;
                    if(storage.OpenStream(name,IntPtr.Zero,0x10,0,out stream)>=0){Marshal.Release(stream);return;}
                }
                throw new InvalidDataException("源文件缺少"+(word?" Word 正文流。":" Excel 工作簿流。"));
            }finally{Marshal.FinalReleaseComObject(storage);}
        }
        public static bool Encrypted(string path)
        {
            Storage s;if(StgOpenStorage(path,IntPtr.Zero,0x20,IntPtr.Zero,0,out s)<0)return false;
            try{
                foreach(string name in new[]{"EncryptionInfo","EncryptedPackage"}){
                    IntPtr stream;if(s.OpenStream(name,IntPtr.Zero,0x10,0,out stream)<0)return false;
                    Marshal.Release(stream);
                }return true;
            }finally{Marshal.FinalReleaseComObject(s);}
        }
    }
}
