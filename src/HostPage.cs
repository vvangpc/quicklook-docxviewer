using System;
using System.IO;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using System.Runtime.InteropServices;
using System.Windows;
using Microsoft.Web.WebView2.Core;
using QuickLook.Common.Helpers;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed partial class Host
    {
        private const string Domain="QuickLook.Plugin.PatentDocxViewer";
        private DocumentModel model;
        private bool overlay,searchFocus;
        private static int copyRequest;
        private static int Bound(int value,int min,int max){return Math.Max(min,Math.Min(max,value));}
        private void BuildPage(string folder,CancellationToken token)
        {
            foreach(string f in Directory.GetFiles(Path.Combine(Plugin.Home,"Assets"))) File.Copy(f,Path.Combine(folder,Path.GetFileName(f)));
            var parsed=DocxReader.Read(path,folder,token);
            parsed.Analyze();
            var prefs=new {sidebarCollapsed=SettingHelper.Get("sidebarCollapsed",false,Domain),sidebarWidth=Bound(SettingHelper.Get("sidebarWidth",340,Domain),260,560),fontSize=Bound(SettingHelper.Get("fontSize",15,Domain),12,22)};
            parsed.prefs=prefs;
            var startPage=FirstPage.Read(parsed.views["markup"]);
            if(startPage.Count!=0)Dispatcher.BeginInvoke(new Action(()=>ShowFirstPage(startPage,prefs.fontSize,
                parsed.defaultTab=="none" || prefs.sidebarCollapsed?0:prefs.sidebarWidth)));
            token.ThrowIfCancellationRequested();
            model=parsed;
            File.WriteAllText(Path.Combine(folder,"data.json"),DocumentModel.Json().Serialize(parsed));
        }
        private void Post(string name,string value)
        {
            if(!disposed && web!=null && web.CoreWebView2!=null)web.CoreWebView2.PostWebMessageAsJson(DocumentModel.Json().Serialize(new{action=name,value=value}));
        }
        private async void Copy(Dictionary<string,object> payload)
        {
            int request=++copyRequest;
            try{
                string kind=(string)payload["kind"],author=null,type="all";bool hide=false;
                if(payload.ContainsKey("filter")){
                    var f=(Dictionary<string,object>)payload["filter"];
                    type=(string)f["type"];author=(string)f["author"];hide=(bool)f["hideResolved"];
                }
                string message=null;
                string value=kind=="selection"?(string)payload["text"]:model.ExtractForView(kind,type,author,hide,payload.ContainsKey("view")?(string)payload["view"]:"final",out message);
                if(value!=""){
                    for(int attempt=0;;attempt++){
                        if(disposed || request!=copyRequest)return;
                        var window=Window.GetWindow(this);if(window==null)return;
                        if(PlainClipboard.TrySet(new System.Windows.Interop.WindowInteropHelper(window).Handle,value))break;
                        if(attempt==20)throw new InvalidOperationException("剪贴板正被其他程序使用。");
                        await Task.Delay(50);
                    }
                }
                if(message!=null)Post("toast",message);
            }catch(Exception ex){Post("toast","复制失败："+ex.Message);}
        }
        private void OnMessage(object s,CoreWebView2WebMessageReceivedEventArgs e)
        {
            if(disposed || e.Source!=PageUrl)return;
            try{
                var m=DocumentModel.Json().Deserialize<Dictionary<string,object>>(e.TryGetWebMessageAsString());
                var p=(Dictionary<string,object>)m["payload"];
                switch((string)m["action"]){
                    case "rendered":pageReady=true;RevealPage();break;
                    case "switchMode": Switch((string)p["mode"]=="patent");break;
                    case "openInWord":OpenWord();break;
                    case "copyText":Copy(p);break;
                    case "closeWindow":CloseOwner();break;
                    case "savePrefs":
                        SettingHelper.Set("sidebarCollapsed",(bool)p["sidebarCollapsed"],Domain);
                        SettingHelper.Set("sidebarWidth",Bound(Convert.ToInt32(p["sidebarWidth"]),260,560),Domain);
                        SettingHelper.Set("fontSize",Bound(Convert.ToInt32(p["fontSize"]),12,22),Domain);break;
                    case "overlay":overlay=(bool)p["active"];searchFocus=(bool)p["search"];break;
                }
            }catch(Exception ex){Post("toast",ex.GetBaseException().Message);}
        }
        private void CloseOwner(){if(disposed)return;var w=Window.GetWindow(this);if(w!=null)w.Close();}
        internal Action Command(int key,bool ctrl,bool shift,bool alt)
        {
            if(disposed)return null;
            if(!path.EndsWith(".docx",StringComparison.OrdinalIgnoreCase))
                return ctrl && shift && key==68 ? (Action)StartConversion:null;
            if(alt && (key==49||key==50))return ()=>Switch(key==49);
            if(!ctrl&&!alt && (key==27||key==32)){
                if(showingPatent && (key==27 && overlay || key==32 && searchFocus))return ()=>Post("key",key==27?"Escape":"Space");
                return CloseOwner;
            }
            if(!showingPatent){
                if(ctrl && !shift && !alt && key==67 && layoutViewer!=null)
                    return ()=>{if(System.Windows.Input.ApplicationCommands.Copy.CanExecute(null,layoutViewer))
                        System.Windows.Input.ApplicationCommands.Copy.Execute(null,layoutViewer);};
                return null;
            }
            if(firstPage!=null && ctrl && !shift && !alt && key==67)
                return ()=>{if(firstPage!=null && !firstPage.Selection.IsEmpty){Copy(new Dictionary<string,object>{{"kind","selection"},{"text",firstPage.Selection.Text}});RevealPage(true);}};
            if(web==null)return null;
            if(ctrl && !shift && !alt && key==67 && (ReferenceEquals(context.ViewerContent,this) || web.IsKeyboardFocusWithin))
                return ()=>Post("key","Selection");
            if(!ctrl&&!alt && key==13 && overlay)return ()=>Post("key",shift?"Back":"Enter");
            if(!ctrl&&!alt && overlay && key>=37 && key<=40)return ()=>Post("key",(shift?"Extend":"Arrow")+key);
            if(ctrl && !alt){
                string k=key==70?"Find":key==66?"Sidebar":key==67&&shift?"Copy":key>=49&&key<=51?"Mode"+(key-48):key==187||key==107?"Larger":key==189||key==109?"Smaller":null;
                if(k!=null)return ()=>{
                    if(k=="Find" && web!=null){
                        web.Focus();
                        ((System.Windows.Interop.IKeyboardInputSink)web).TabInto(new System.Windows.Input.TraversalRequest(System.Windows.Input.FocusNavigationDirection.First));
                    }
                    Post("key",k);
                };
            }
            return null;
        }
    }
}
