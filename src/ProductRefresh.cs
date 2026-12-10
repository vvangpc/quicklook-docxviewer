using System;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Windows;
using QuickLook.Common.Plugin;
namespace QuickLook.Plugin.PatentDocxViewer
{
    // After pinning, QuickLook's manager owns a different window. F5 must reload
    // the pinned product locally even when that product uses the built-in XLSX viewer.
    internal sealed class ProductRefresh
    {
        private static readonly DependencyProperty State=DependencyProperty.RegisterAttached("ProductRefresh",typeof(ProductRefresh),typeof(ProductRefresh));
        private const BindingFlags Flags=BindingFlags.Public|BindingFlags.NonPublic|BindingFlags.Static|BindingFlags.Instance;
        private Window window;
        private string path;
        private WindowKeys keys;
        public static void Attach(Window window,string path)
        {
            var old=window.GetValue(State) as ProductRefresh;if(old!=null)old.Detach();
            var state=new ProductRefresh{window=window,path=path};
            window.SetValue(State,state);state.keys=new WindowKeys(window,state.Command);window.Closed+=state.Closed;
        }
        private Action Command(int key,bool ctrl,bool shift,bool alt)
        {
            if(key!=116 || ctrl || shift || alt)return null;
            var type=window.GetType();
            if(!(bool)type.GetProperty("Pinned",Flags).GetValue(window,null) || !string.Equals((string)type.GetField("_path",Flags).GetValue(window),path,StringComparison.OrdinalIgnoreCase))return null;
            return Refresh;
        }
        private void Refresh()
        {
            if(window==null||!window.IsVisible||Command(116,false,false,false)==null)return;
            var type=window.GetType();
            try{
                var pm=type.Assembly.GetType("QuickLook.PluginManager",true);
                var instance=pm.GetMethod("GetInstance",Flags).Invoke(null,null);
                var viewer=(IViewer)pm.GetMethod("FindMatch",Flags).Invoke(instance,new object[]{path});
                type.GetMethod("UnloadPlugin",Flags).Invoke(window,null);
                Action<string,ExceptionDispatchInfo> failure=(p,ex)=>MessageBox.Show(window,p+"\n"+ex.SourceException.Message,"刷新失败");
                type.GetMethod("BeginShow",Flags).Invoke(window,new object[]{viewer,path,failure});
            }catch(Exception ex){MessageBox.Show(window,path+"\n"+ex.GetBaseException().Message,"刷新失败");}
        }
        private void Closed(object s,EventArgs e){Detach();}
        private void Detach(){window.Closed-=Closed;keys.Dispose();window.ClearValue(State);window=null;}
    }
}
