using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class OfficeConversion
    {
        private readonly string source,temp,processName;
        private readonly bool word;
        private readonly bool fixedLayout;
        internal FixedSelection LayoutSelection { get; private set; }
        private readonly object gate=new object();
        private readonly TaskCompletionSource<string> result=new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource<bool> finished=new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        internal Task Finished {get{return finished.Task;}}
        private Process owned;
        private DateTime start;
        private string stopped;
        private bool published,ownsStage;
        private Timer watchdog;
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd,out int pid);
        public static string Target(string source){return Path.ChangeExtension(source,Path.GetExtension(source).Equals(".doc",StringComparison.OrdinalIgnoreCase)?".docx":".xlsx");}
        public OfficeConversion(string path){
            source=Path.GetFullPath(path);word=Path.GetExtension(Target(source))==".docx";processName=word?"WINWORD":"EXCEL";
            temp=Path.Combine(Path.GetDirectoryName(source),"~$QL-"+Guid.NewGuid().ToString("N")+Path.GetExtension(Target(source)));
        }
        internal OfficeConversion(string path,string sessionFolder){
            source=Path.GetFullPath(path);word=true;fixedLayout=true;processName="WINWORD";
            temp=Path.Combine(sessionFolder,"layout.xps");
        }
        public Task<string> Start()
        {
            watchdog=new Timer(s=>Stop("转换超过 30 秒，已取消。"),null,30000,Timeout.Infinite);
            var thread=new Thread(Run){IsBackground=true,Name="PatentDocxViewer Office conversion"};
            thread.SetApartmentState(ApartmentState.STA);thread.Start();return result.Task;
        }
        public void Cancel(){Stop("已取消转换。");}
        private void Stop(string reason)
        {
            lock(gate){
                if(published||result.Task.IsCompleted)return;
                stopped=reason;KillOwned();
                if(ownsStage)try{File.Delete(temp);}catch(IOException){}catch(UnauthorizedAccessException){}
                // Activation itself can hang before an Office HWND is available. Do not block the UI on COM.
                result.TrySetException(new OperationCanceledException(reason));
            }
        }
        private void KillOwned()
        {
            try{if(owned!=null && !owned.HasExited && owned.StartTime.ToUniversalTime()==start && owned.ProcessName.Equals(processName,StringComparison.OrdinalIgnoreCase))owned.Kill();}
            catch(Exception ex){Trace.WriteLine(ex.Message);}
        }
        private void Check(){lock(gate){if(stopped!=null)throw new OperationCanceledException(stopped);}}
        private void Identify(int hwnd,HashSet<int> existed,DateTime before)
        {
            int pid;GetWindowThreadProcessId(new IntPtr(hwnd),out pid);
            var p=Process.GetProcessById(pid);
            if(existed.Contains(pid)||p.StartTime.ToUniversalTime()<before || !p.ProcessName.Equals(processName,StringComparison.OrdinalIgnoreCase)){
                p.Dispose();throw new InvalidOperationException("无法确认 Office 实例归属。");
            }
            lock(gate){owned=p;start=p.StartTime.ToUniversalTime();if(stopped!=null){KillOwned();Check();}}
        }
        private static void Release(object o){if(o!=null && Marshal.IsComObject(o))Marshal.FinalReleaseComObject(o);}
        private void Convert()
        {
            Check();var existed=new HashSet<int>();
            foreach(var p in Process.GetProcessesByName(processName)){using(p)existed.Add(p.Id);}
            var before=DateTime.UtcNow;
            dynamic app=null,collection=null,file=null,probe=null,window=null;
            string phase="启动专用 Office 实例";
            try{
                var type=Type.GetTypeFromProgID(word?"Word.Application":"Excel.Application",true);
                app=Activator.CreateInstance(type);
                if(word){
                    collection=app.Documents;
                    if(collection.Count!=0 || (bool)app.Visible)throw new InvalidOperationException("Word 实例已有窗口或文档。");
                    // Word exposes HWND on Window, not on Application. Visible:false in
                    // Documents.Add yields *no* Window. Create a blank in the hidden app;
                    // the actual source is opened with Visible:false after verifying its PID.
                    phase="识别专用 Word 窗口";
                    probe=collection.Add();
                    dynamic windows=probe.Windows;
                    try{window=windows[1];Identify((int)window.Hwnd,existed,before);}finally{Release((object)windows);}
                    app.Visible=false;Release((object)window);window=null;
                }else{
                    Identify((int)app.Hwnd,existed,before);collection=app.Workbooks;
                }
                phase="设置只读转换环境";
                Check();app.AutomationSecurity=3;app.Visible=false;
                string noPassword=Guid.NewGuid().ToString("N").Substring(0,15);
                if(word){
                    app.DisplayAlerts=0;phase="只读打开 Word 文档";
                    file=collection.Open(FileName:source,ConfirmConversions:false,ReadOnly:true,AddToRecentFiles:false,PasswordDocument:noPassword,WritePasswordDocument:noPassword,Visible:false,OpenAndRepair:false,NoEncodingDialog:true);
                    Check();
                    if(fixedLayout){
                        phase="生成 Word 固定版式";
                        file.ExportAsFixedFormat(OutputFileName:temp,ExportFormat:18,OpenAfterExport:false,Item:0,DocStructureTags:true);
                        dynamic story=file.Content;
                        try{LayoutSelection=new FixedSelection((string)story.Text);}finally{Release((object)story);}
                    }else{phase="保存 DOCX";file.SaveAs2(FileName:temp,FileFormat:12,AddToRecentFiles:false);}
                }else{
                    app.DisplayAlerts=false;app.EnableEvents=false;app.AskToUpdateLinks=false;
                    phase="只读打开 XLS";file=collection.Open(Filename:source,UpdateLinks:0,ReadOnly:true,Password:noPassword,WriteResPassword:noPassword,IgnoreReadOnlyRecommended:true,Notify:false,AddToMru:false,CorruptLoad:0);
                    Check();phase="保存 XLSX";file.SaveAs(Filename:temp,FileFormat:51,AddToMru:false);
                }
            }catch(COMException ex){throw new InvalidOperationException(phase+"失败："+ex.Message,ex);
            }finally{
                try{if((object)file!=null){if(word)file.Close(0);else file.Close(false);}}catch(COMException){}
                try{if((object)probe!=null)probe.Close(0);}catch(COMException){}
                try{if((object)app!=null && owned!=null){if(word)app.Quit(0);else app.Quit();}}catch(COMException){}
                Release((object)window);Release((object)file);Release((object)probe);Release((object)collection);Release((object)app);
            }
        }
        internal static void Validate(string path,bool word)
        {
            using(var pkg=new Package(path)){
                var xml=pkg.Xml(word?"word/document.xml":"xl/workbook.xml",true);
                if(word ? xml.Name!=Package.W+"document" || xml.Element(Package.W+"body")==null :
                    xml.Name!="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}workbook" || !xml.Descendants().Any(x=>x.Name.LocalName=="sheet"))
                    throw new InvalidDataException("Office 输出的文档部件不完整。");
            }
        }
        internal static string Publish(string temp,string target)
        {
            string dir=Path.GetDirectoryName(target),name=Path.GetFileNameWithoutExtension(target),ext=Path.GetExtension(target);
            for(int i=0;;i++){
                string path=i==0?target:Path.Combine(dir,name+"_已转换"+(i==1?"":" ("+i+")")+ext);
                try{File.Move(temp,path);return path;}
                catch(IOException ex){int code=ex.HResult&65535;if(code!=80 && code!=183 && !File.Exists(path))throw;}
            }
        }
        private void Run()
        {
            try{
                if(!fixedLayout)StorageInfo.ValidateLegacyContainer(source,word);
                // Reserve a unique staging name and verify write access before starting Office.
                lock(gate){Check();using(File.Open(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){}ownsStage=true;}
                Convert();Check();
                if(!fixedLayout)Validate(temp,word);
                lock(gate){
                    Check();string output=fixedLayout?temp:Publish(temp,Target(source));
                    ownsStage=false;published=true;result.TrySetResult(output);
                }
            }catch(Exception ex){result.TrySetException(ex);}
            finally{
                watchdog.Dispose();
                Process p;lock(gate){p=owned;}
                try{if(p!=null && !p.WaitForExit(1500))lock(gate)KillOwned();}catch(InvalidOperationException){}
                lock(gate){if(owned!=null)owned.Dispose();owned=null;}
                if(ownsStage)for(int i=0;i<8;i++)try{if(File.Exists(temp))File.Delete(temp);break;}catch(IOException){Thread.Sleep(125);}catch(UnauthorizedAccessException){break;}
                finished.TrySetResult(true);
            }
        }
    }
}
