using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using QuickLook.Common.Plugin;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.Wpf;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed partial class Host : Grid, IDisposable
    {
        private readonly string path;
        private readonly ContextObject context;
        private readonly Plugin owner;
        private readonly CancellationTokenSource lifetime = new CancellationTokenSource();
        private readonly DockPanel legacy = new DockPanel();
        private readonly Grid perspective = new Grid();
        private System.Windows.Xps.Packaging.XpsDocument layoutDocument;
        private DocumentViewer layoutViewer;
        private OfficeConversion layoutJob;
        private SessionFiles layoutFiles;
        private Task layoutLoading;
        private WebView2 web;
        private SessionFiles files;
        private Task loading;
        private bool disposed, showingPatent, nativeLoaded;
        private static Task<CoreWebView2Environment> environment;
        private static readonly object EnvLock = new object();
        private WindowKeys keys;
        internal Host(string path,ContextObject context,Plugin owner)
        {
            this.path=path; this.context=context; this.owner=owner;
            Background=Brushes.White;
            TextElementStyle();
            Children.Add(legacy); Children.Add(perspective);
            legacy.Visibility=perspective.Visibility=Visibility.Collapsed;
            Loaded+=OnLoaded;
            Unloaded+=OnUnloaded;
        }
        private void TextElementStyle()
        {
            System.Windows.Documents.TextElement.SetForeground(this,Brushes.Black);
            System.Windows.Documents.TextElement.SetFontFamily(this,new FontFamily("Microsoft YaHei UI"));
        }
        private void OnLoaded(object sender,RoutedEventArgs e)
        {
            if(keys==null && !disposed) keys=new WindowKeys(this,Command);
        }
        private void OnUnloaded(object sender,RoutedEventArgs e) { if(keys!=null) keys.Dispose(); keys=null; }
        private static Button Button(string label,Action action)
        {
            var b=new Button {Content=label,Margin=new Thickness(4),Padding=new Thickness(12,5,12,5),Background=Brushes.White,Foreground=Brushes.Black,BorderBrush=Brushes.LightGray};
            b.Click+=(s,e)=>action(); return b;
        }
        private static TextBlock Label(string s) { return new TextBlock{Text=s,TextWrapping=TextWrapping.Wrap,Foreground=Brushes.Black,Margin=new Thickness(8)}; }
        internal async void Start(bool force)
        {
            if(!path.EndsWith(".docx",StringComparison.OrdinalIgnoreCase)) { ShowConversion(); context.IsBusy=false; return; }
            try {
                var token=lifetime.Token;
                bool patent=force || await Task.Run(()=>Package.Perspective(path,token),token);
                if(!disposed) Switch(patent);
            } catch(Exception e) { if(!disposed) Error(e,true); }
        }
        private void Error(Exception e,bool inPatent)
        {
            context.IsBusy=false;
            var panel=new StackPanel{Margin=new Thickness(28)};
            panel.Children.Add(Label(e.Message));
            panel.Children.Add(Button("重新加载",()=>{if(inPatent){ ResetWeb(); loading=null; } else nativeLoaded=false; Switch(inPatent);}));
            panel.Children.Add(Button(inPatent?"查看原版排版":"专利透视",()=>Switch(!inPatent)));
            panel.Children.Add(Button("用 Word 打开",OpenWord));
            if(inPatent) { perspective.Children.Clear(); perspective.Children.Add(panel); if(!nativeLoaded || showingPatent)perspective.Visibility=Visibility.Visible; }
            else { legacy.Children.Clear(); legacy.Children.Add(panel); }
        }
        private void OpenWord()
        {
            try { Process.Start(new ProcessStartInfo("winword.exe","\""+path+"\""){UseShellExecute=true}); }
            catch(Exception e) { MessageBox.Show(e.Message,"用 Word 打开"); }
        }
        private async void Switch(bool patent)
        {
            if(disposed) return;
            showingPatent=patent;
            legacy.Visibility=patent?Visibility.Collapsed:Visibility.Visible;
            perspective.Visibility=patent?Visibility.Visible:Visibility.Collapsed;
            try {
                if(patent) {
                    if(loading==null) loading=LoadWeb();
                    await loading;
                    if(!disposed && showingPatent && web!=null && web.IsVisible) web.Focus();
                } else if(!nativeLoaded) {
                    if(layoutLoading==null)layoutLoading=LoadNative();
                    try{await layoutLoading;nativeLoaded=true;}finally{layoutLoading=null;}
                }
            } catch(Exception e) { if(!disposed) Error(e,patent); }
            if(!disposed) context.IsBusy=false;
        }
        private async Task LoadNative()
        {
            legacy.Children.Clear();
            if(ZoneBlocked(path)) throw new InvalidOperationException("该文件带有受保护视图标记，请在 Word 中查看原版。");
            var bar=new StackPanel{Orientation=Orientation.Horizontal,Background=Brushes.White};
            bar.Children.Add(Button("专利透视",()=>Switch(true))); bar.Children.Add(Button("用 Word 打开",OpenWord));
            DockPanel.SetDock(bar,Dock.Top); legacy.Children.Add(bar);
            var waiting=Label("正在生成 Word 原版排版…");legacy.Children.Add(waiting);context.IsBusy=false;
            var session=new SessionFiles();
            try{
                layoutJob=new OfficeConversion(path,session.Folder);
                string output=await layoutJob.Start();
                if(disposed)return;
                layoutDocument=new System.Windows.Xps.Packaging.XpsDocument(output,FileAccess.Read);
                var scroll=new FrameworkElementFactory(typeof(ScrollViewer),"PART_ContentHost");
                scroll.SetValue(ScrollViewer.HorizontalScrollBarVisibilityProperty,ScrollBarVisibility.Auto);
                scroll.SetValue(ScrollViewer.VerticalScrollBarVisibilityProperty,ScrollBarVisibility.Auto);
                layoutViewer=new DocumentViewer{Document=layoutDocument.GetFixedDocumentSequence(),Background=Brushes.WhiteSmoke,Foreground=Brushes.Black,MaxPagesAcross=1,Template=new ControlTemplate(typeof(DocumentViewer)){VisualTree=scroll}};
                var selection=layoutJob.LayoutSelection;
                DataObject.AddCopyingHandler(layoutViewer,(sender,args)=>{
                    string raw=args.DataObject.GetData(DataFormats.UnicodeText) as string;
                    if(raw==null || selection==null)return;
                    string corrected=selection.Correct(raw);
                    if(corrected!=raw){
                        args.CancelCommand();
                        Copy(new System.Collections.Generic.Dictionary<string,object>{{"kind","selection"},{"text",corrected}});
                    }
                });
                legacy.Children.Remove(waiting);legacy.Children.Add(layoutViewer);
                layoutFiles=session;session=null;
            }finally{
                var task=layoutJob;layoutJob=null;
                if(session!=null){
                    if(layoutDocument!=null){layoutDocument.Close();layoutDocument=null;}
                    session.ReleaseAfter(task==null?null:task.Finished);
                }
            }
        }
        private static bool ZoneBlocked(string path)
        {
            // Use the exact check shipped alongside OfficeViewer (the Zone.Identifier ADS is NTFS-specific).
            var lib=Assembly.LoadFrom(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,@"QuickLook.Plugin\QuickLook.Plugin.OfficeViewer\UnblockZoneIdentifier.dll"));
            var t=lib.GetExportedTypes().Single(x=>x.Name=="ZoneIdentifierManager");
            return (bool)t.GetMethod("IsZoneBlocked",new[]{typeof(string)}).Invoke(null,new object[]{path});
        }
        private static Task<CoreWebView2Environment> EnvironmentTask()
        {
            lock(EnvLock) {
                if(environment==null || environment.IsFaulted) {
                    try{CoreWebView2Environment.SetLoaderDllFolderPath(Path.Combine(Plugin.Home,"runtimes",Environment.Is64BitProcess?"win-x64":"win-x86","native"));}
                    catch(InvalidOperationException){ /* Another viewer already initialized the shared SDK loader. */ }
                    environment=CoreWebView2Environment.CreateAsync(null,Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"QuickLook.Plugin.PatentDocxViewer","WebView2"));
                }
                return environment;
            }
        }
        private async Task InitializeBrowser(CancellationToken token)
        {
            var ready=await EnvironmentTask();
            token.ThrowIfCancellationRequested();
            await web.EnsureCoreWebView2Async(ready);
            Trace.WriteLine("PatentDocxViewer WebView2 "+ready.BrowserVersionString);
        }
        private async Task LoadWeb()
        {
            var token=lifetime.Token;
            files=new SessionFiles();
            var folder=files.Folder;
            perspective.Children.Clear();
            web=new WebView2{Visibility=Visibility.Hidden}; perspective.Children.Add(web);
            await Task.WhenAll(Task.Run(()=>BuildPage(folder,token),token),InitializeBrowser(token));
            token.ThrowIfCancellationRequested();
            var core=web.CoreWebView2;
            core.Profile.PreferredColorScheme=CoreWebView2PreferredColorScheme.Light;
            core.Settings.AreDevToolsEnabled=false; core.Settings.AreHostObjectsAllowed=false;
            core.Settings.AreDefaultContextMenusEnabled=false;
            core.Settings.IsZoomControlEnabled=false;
            core.SetVirtualHostNameToFolderMapping("patentdocx.local",folder,CoreWebView2HostResourceAccessKind.DenyCors);
            core.NewWindowRequested+=(s,e)=>e.Handled=true;
            core.NavigationStarting+=(s,e)=>e.Cancel=e.Uri!=PageUrl;
            core.WebMessageReceived+=OnMessage;
            core.Navigate(PageUrl);
        }
        private readonly string PageUrl="https://patentdocx.local/index.html?session="+Guid.NewGuid().ToString("N");
        private void ResetWeb()
        {
            firstPage=null;pageReady=false;
            if(web!=null) { if(web.CoreWebView2!=null) web.CoreWebView2.WebMessageReceived-=OnMessage; perspective.Children.Remove(web); web.Dispose(); web=null; }
            if(files!=null) { files.Release(); files=null; }
        }
        public void Dispose()
        {
            if(disposed) return;
            disposed=true; lifetime.Cancel();
            if(layoutJob!=null)layoutJob.Cancel();
            if(layoutViewer!=null)layoutViewer.Document=null;
            if(layoutDocument!=null){layoutDocument.Close();layoutDocument=null;}
            if(layoutFiles!=null){layoutFiles.Release();layoutFiles=null;}
            OnUnloaded(null,null); Loaded-=OnLoaded; Unloaded-=OnUnloaded;
            // The background parser may still have an image or ZIP stream open.
            var pending=files; files=null; ResetWeb();
            if(pending!=null)pending.ReleaseAfter(loading);
            Children.Clear();
        }
    }
}
