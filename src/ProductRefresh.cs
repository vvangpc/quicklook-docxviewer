using System;
using System.Windows;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // After pinning, the manager owns a different window. Reload this product locally.
    internal sealed class ProductRefresh
    {
        private static readonly DependencyProperty State = DependencyProperty.RegisterAttached(
            "ProductRefresh", typeof(ProductRefresh), typeof(ProductRefresh));
        private readonly QuickLookWindow target;
        private readonly string path;
        private readonly WindowKeys keys;

        private ProductRefresh(QuickLookWindow target, string path)
        {
            this.target = target;
            this.path = path;
            keys = new WindowKeys(target.Window, Command);
            target.Window.Closed += Closed;
        }

        internal static void Attach(QuickLookWindow target, string path)
        {
            var old = target.Window.GetValue(State) as ProductRefresh;
            if (old != null && old.target == target && old.path == path) return;
            if (old != null) old.Detach();
            target.Window.SetValue(State, new ProductRefresh(target, path));
        }

        private bool Current()
        {
            return ReferenceEquals(target.Window.GetValue(State), this) && target.PinnedProduct(path);
        }

        private Action Command(int key, bool ctrl, bool shift, bool alt)
        {
            if (key != 116 || ctrl || shift || alt || !Current()) return null;
            return Refresh;
        }

        private void Refresh()
        {
            string prefix = path + "\n";
            try { target.Show(path, prefix, "刷新失败", Current); }
            catch (Exception ex)
            {
                if (target.Window.IsVisible)
                    MessageBox.Show(target.Window, prefix + ex.GetBaseException().Message, "刷新失败");
            }
        }

        private void Closed(object sender, EventArgs e) { Detach(); }

        private void Detach()
        {
            target.Window.Closed -= Closed;
            keys.Dispose();
            target.Window.ClearValue(State);
        }
    }
}
