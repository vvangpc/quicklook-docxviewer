using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // Enabled only in the benchmark's QuickLook process. No document data.
    internal static class PreviewTiming
    {
        private static readonly string Log=Environment.GetEnvironmentVariable("QL_PATENT_FRAME_TIMING")=="1"
            ?Path.Combine(Path.GetTempPath(),"QL-Patent-Frames-"+Guid.NewGuid().ToString("N")+".log"):null;
        private static readonly StringBuilder Events = Log == null ? null : new StringBuilder();

        internal static void Mark(string phase)
        {
            if (Events == null) return;
            lock (Events)
            {
                if (Events.Length < 16384)
                    Events.Append(DateTime.UtcNow.ToString("o")).Append(' ').AppendLine(phase);
            }
        }
        [DllImport("dwmapi.dll")] private static extern int DwmFlush();
        internal static void Observe(FrameworkElement page,bool interactive)
        {
            if(Log==null)return;
            int frames=0;
            EventHandler rendering=null;
            RoutedEventHandler unloaded=null;
            Action detach=()=>{CompositionTarget.Rendering-=rendering;page.Unloaded-=unloaded;};
            unloaded=(s,e)=>detach();
            rendering=(s,e)=>{
                if(!page.IsVisible || ++frames<2)return;
                detach();
                page.Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle,new Action(()=>{
                    if(page.IsVisible && DwmFlush()==0){
                        Mark(interactive ? "interactive" : "body");
                        string line;
                        lock (Events) { line = Events.ToString(); Events.Clear(); }
                        try{File.AppendAllText(Log,line);}catch(IOException){}catch(UnauthorizedAccessException){}
                    }
                }));
            };
            page.Unloaded+=unloaded;CompositionTarget.Rendering+=rendering;
        }
    }
}
