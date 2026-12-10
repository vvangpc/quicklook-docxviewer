using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Windows;
using System.Windows.Controls;
using QuickLook.Common.Plugin;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed partial class Host
    {
        private OfficeConversion job;
        private Button convert,existing,cancel;
        private TextBlock status;
        private void ShowConversion()
        {
            var panel=new StackPanel{VerticalAlignment=VerticalAlignment.Center,HorizontalAlignment=HorizontalAlignment.Center,MaxWidth=620};
            var name=Label(Path.GetFileName(path));name.FontSize=20;panel.Children.Add(name);
            string ext=Path.GetExtension(OfficeConversion.Target(path));
            convert=Button("",StartConversion);panel.Children.Add(convert);
            existing=Button("查看已有 "+ext,()=>OpenResult(OfficeConversion.Target(path),false));panel.Children.Add(existing);
            cancel=Button("取消转换",()=>{if(job!=null)job.Cancel();});cancel.Visibility=Visibility.Collapsed;panel.Children.Add(cancel);
            status=Label("");panel.Children.Add(status);Children.Add(panel);RefreshConversion();
        }
        private void RefreshConversion(){
            bool exists=File.Exists(OfficeConversion.Target(path));
            existing.Visibility=exists?Visibility.Visible:Visibility.Collapsed;existing.IsEnabled=job==null;
            convert.Content=exists?"转换为新副本":"转为 "+Path.GetExtension(OfficeConversion.Target(path));
            convert.IsEnabled=job==null;cancel.Visibility=job==null?Visibility.Collapsed:Visibility.Visible;
        }
        private async void StartConversion()
        {
            if(job!=null||disposed)return;
            job=new OfficeConversion(path);RefreshConversion();status.Text="正在转换…";
            try{
                string output=await job.Start();
                if(!disposed)OpenResult(output,true);
            }catch(Exception ex){if(!disposed)status.Text=ex.Message;}
            finally{job=null;if(!disposed)RefreshConversion();}
        }
        private const BindingFlags Members=BindingFlags.Instance|BindingFlags.Static|BindingFlags.NonPublic|BindingFlags.Public;
        private void OpenResult(string output,bool created)
        {
            if(disposed)return;
            try {
                if(!File.Exists(output))throw new FileNotFoundException("找不到目标文件。",output);
                var window=Window.GetWindow(this);
                if(window==null||!IsVisible||window.GetType().FullName!="QuickLook.ViewerWindow")throw new InvalidOperationException("当前嵌入窗口不支持切换宿主路径。");
                var type=window.GetType();
                if(!ReferenceEquals(type.GetProperty("Plugin",Members).GetValue(window,null),owner) ||
                   !ReferenceEquals(context.ViewerContent,this))return;
                var managerType=type.Assembly.GetType("QuickLook.ViewWindowManager",true);
                object manager=managerType.GetMethod("GetInstance",Members).Invoke(null,null);
                bool pinned=(bool)type.GetProperty("Pinned",Members).GetValue(window,null);
                if(!pinned && !ReferenceEquals(managerType.GetField("_viewerWindow",Members).GetValue(manager),window))return;
                var pm=type.Assembly.GetType("QuickLook.PluginManager",true);
                var matcher=pm.GetMethod("GetInstance",Members).Invoke(null,null);
                var viewer=(IViewer)pm.GetMethod("FindMatch",Members).Invoke(matcher,new object[]{output});
                var patent=viewer as Plugin;if(patent!=null && created)patent.ForcePerspective=true;
                var begin=type.GetMethod("BeginShow",Members);var unload=type.GetMethod("UnloadPlugin",Members);
                Action<string,ExceptionDispatchInfo> failed=(f,ex)=>MessageBox.Show(window,(created?"已保存：":"文件：")+output+"\n预览失败："+ex.SourceException.Message,"预览");
                if(!pinned)managerType.GetField("_invokedPath",Members).SetValue(manager,output);
                unload.Invoke(window,null);begin.Invoke(window,new object[]{viewer,output,failed});
                ProductRefresh.Attach(window,output);
            } catch(Exception ex) {
                string message=(created?"已保存：":"文件：")+output+"\n预览失败："+ex.GetBaseException().Message;
                if(!disposed)status.Text=message;else MessageBox.Show(message,"预览");
            }
        }
    }
}
