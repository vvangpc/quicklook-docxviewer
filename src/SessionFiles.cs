using System;
using System.IO;
using System.Threading.Tasks;
namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class SessionFiles
    {
        private static readonly string Root = Path.Combine(Path.GetTempPath(),"QuickLook.PatentDocxViewer");
        public readonly string Folder = Path.Combine(Root,Guid.NewGuid().ToString("N"));
        private readonly FileStream lease;
        public SessionFiles()
        {
            Directory.CreateDirectory(Folder);
            lease = File.Open(Path.Combine(Folder,"lease"),FileMode.CreateNew,FileAccess.Write,FileShare.None);
        }
        public void Release() { lease.Dispose(); Remove(Folder); }
        public void ReleaseAfter(Task task)
        {
            if(task==null || task.IsCompleted)Release();
            else task.ContinueWith(t=>Release(),TaskScheduler.Default);
        }
        private static void Remove(string folder)
        {
            try { Directory.Delete(folder,true); } catch (IOException) {} catch (UnauthorizedAccessException) {}
        }
        public static void Sweep()
        {
            try {
                if (!Directory.Exists(Root)) return;
                foreach (string folder in Directory.GetDirectories(Root)) {
                    Guid guid;
                    if (!Guid.TryParseExact(Path.GetFileName(folder),"N",out guid) || Directory.GetLastWriteTimeUtc(folder)>DateTime.UtcNow.AddDays(-1)) continue;
                    if((File.GetAttributes(folder)&FileAttributes.ReparsePoint)!=0 || !File.Exists(Path.Combine(folder,"lease")))continue;
                    try { using (File.Open(Path.Combine(folder,"lease"),FileMode.Open,FileAccess.Write,FileShare.None)) {} Remove(folder); }
                    catch (IOException) {}
                }
            } catch (Exception ex) { System.Diagnostics.Trace.WriteLine(ex.Message); }
        }
    }
}
