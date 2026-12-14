using System;
using System.IO;
using System.Windows;
using System.Windows.Controls;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed partial class Host
    {
        private OfficeConversion job;
        private string targetPath;
        private Button convert, existing, cancel;
        private TextBlock status;

        private void ShowConversion()
        {
            targetPath = OfficeConversion.Target(path);
            var panel = new StackPanel { VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = HorizontalAlignment.Center, MaxWidth = 620 };
            var name = Label(Path.GetFileName(path));
            name.FontSize = 20;
            convert = Button("", StartConversion);
            existing = Button("查看已有 " + Path.GetExtension(targetPath), () => OpenResult(targetPath, false));
            cancel = Button("取消转换", () => { if (job != null) job.Cancel(); });
            status = Label("");
            panel.Children.Add(name);
            panel.Children.Add(convert);
            panel.Children.Add(existing);
            panel.Children.Add(cancel);
            panel.Children.Add(status);
            Children.Add(panel);
            RefreshConversion();
        }

        private void RefreshConversion()
        {
            bool exists = File.Exists(targetPath);
            existing.Visibility = exists ? Visibility.Visible : Visibility.Collapsed;
            convert.Content = exists ? "转换为新副本" : "转为 " + Path.GetExtension(targetPath);
            existing.IsEnabled = convert.IsEnabled = job == null;
            cancel.Visibility = job == null ? Visibility.Collapsed : Visibility.Visible;
        }

        private async void StartConversion()
        {
            if (job != null || disposed) return;
            try
            {
                job = new OfficeConversion(path);
                RefreshConversion();
                status.Text = "正在转换…";
                // A user-requested conversion outlives this preview. Only navigation
                // belongs to the original window and document session.
                string output = await job.Start();
                if (!disposed) OpenResult(output, true);
            }
            catch (Exception ex) { if (!disposed) status.Text = ex.Message; }
            finally
            {
                job = null;
                if (!disposed) RefreshConversion();
            }
        }

        private void OpenResult(string output, bool created)
        {
            if (disposed || !ReferenceEquals(context.ViewerContent, this)) return;
            string prefix = (created ? "已保存：" : "文件：") + output + "\n预览失败：";
            try
            {
                var target = new QuickLookWindow(Window.GetWindow(this));
                target.Show(output, prefix, "预览", () =>
                    !disposed && IsVisible && ReferenceEquals(context.ViewerContent, this) && target.Owns(owner));
            }
            catch (Exception ex)
            {
                string message = prefix + ex.GetBaseException().Message;
                if (!disposed) status.Text = message;
                else MessageBox.Show(message, "预览");
            }
        }
    }
}
