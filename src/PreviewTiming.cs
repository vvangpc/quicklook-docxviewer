using System;
using System.IO;
using System.Runtime.InteropServices;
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
                        string line=DateTime.UtcNow.ToString("o")+" "+(interactive?"interactive":"body")+Environment.NewLine;
                        try{File.AppendAllText(Log,line);}catch(IOException){}catch(UnauthorizedAccessException){}
                    }
                }));
            };
            page.Unloaded+=unloaded;CompositionTarget.Rendering+=rendering;
        }
    }
}
