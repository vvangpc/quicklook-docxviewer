using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed partial class ReviewPane : DockPanel
    {
        private readonly ReviewManuscript source;
        private readonly ReviewFilter filter = new ReviewFilter();
        private ReviewManuscript manuscript;
        private readonly DockPanel body;
        private ReviewPageList list;
        private readonly Grid layout;
        private ListBox sidebar;
        private readonly Button previous, next;
        private readonly TextBlock position, description;
        private readonly List<ReviewEntry> related = new List<ReviewEntry>();
        private int current, feedback, clipboardRequest;
        private bool synchronizing, copying;

        public ReviewPane(ReviewManuscript source)
        {
            this.source = source;
            Background = Brushes.White;
            TextElement.SetFontFamily(this, new FontFamily("Microsoft YaHei UI"));
            TextElement.SetForeground(this, ReviewPalette.Ink);
            var toolbar = new DockPanel { Margin = new Thickness(20, 8, 20, 8) };
            var navigation = new StackPanel { Orientation = Orientation.Horizontal };
            previous = NavButton("上一处", Previous);
            next = NavButton("下一处", Next);
            position = new TextBlock { VerticalAlignment = VerticalAlignment.Center, Foreground = ReviewPalette.Muted,
                Margin = new Thickness(10, 0, 10, 0) };
            navigation.Children.Add(previous);
            navigation.Children.Add(position);
            navigation.Children.Add(next);
            DockPanel.SetDock(navigation, Dock.Right);
            toolbar.Children.Add(navigation);
            description = new TextBlock { FontSize = 15, FontWeight = FontWeights.SemiBold,
                VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis };
            toolbar.Children.Add(description);
            var bar = new Border { Child = toolbar, BorderBrush = ReviewPalette.Line, BorderThickness = new Thickness(0, 0, 0, 1) };
            SetDock(bar, Dock.Top);
            body = new DockPanel();
            body.Children.Add(bar);
            layout = new Grid();
            layout.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(7, GridUnitType.Star) });
            layout.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(3, GridUnitType.Star), MaxWidth = 320 });
            layout.Children.Add(body);
            Children.Add(layout);
            ApplyFilter();
            Loaded += FirstLoaded;
            Unloaded += (s, e) => CloseFilter();
        }

        private static Button NavButton(string label, Action action)
        {
            var button = new Button { Content = label, Background = Brushes.White, Foreground = ReviewPalette.Ink,
                BorderBrush = ReviewPalette.Line, BorderThickness = new Thickness(1), Padding = new Thickness(10, 4, 10, 4),
                MinHeight = 29, VerticalContentAlignment = VerticalAlignment.Center };
            button.Click += (s, e) => action();
            return button;
        }

        private void FirstLoaded(object sender, RoutedEventArgs e)
        {
            PreviewTiming.Mark("body-loaded");
            // The grid reserves the final column from the first measure, so populating
            // the rail after the body renders does not reflow the text or move a selection.
            Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() =>
            {
                if (IsLoaded) EnsureSidebar();
            }));
        }

        private void EnsureSidebar()
        {
            if (sidebar != null) return;
            Loaded -= FirstLoaded;
            sidebar = CreateSidebar();
            var rail = SidebarPanel(sidebar);
            Grid.SetColumn(rail, 1);
            layout.Children.Add(rail);
            BindSidebar();
            PreviewTiming.Mark("sidebar-bound");
            PreviewTiming.Observe(this, true);
        }

        private void ApplyFilter()
        {
            manuscript = filter.Apply(source);
            if (list != null)
            {
                list.PointsClicked -= BodyClicked;
                body.Children.Remove(list);
            }
            list = new ReviewPageList(manuscript);
            list.PointsClicked += BodyClicked;
            AutomationProperties.SetAutomationId(list, "ReviewBody");
            body.Children.Add(list);
            related.Clear();
            current = manuscript.Points.Count == 0 ? -1 : 0;
            if (sidebar != null) BindSidebar();
            RefreshNavigation();
        }

        private void BindSidebar()
        {
            synchronizing = true;
            try
            {
                var entries = new ReviewEntries(manuscript);
                // Selector otherwise scans the new list looking for the old selected object.
                sidebar.SelectedIndex = -1;
                sidebar.ItemsSource = entries;
                sidebar.SelectedIndex = current;
                if (current >= 0 && (current > 0 || sidebar.IsLoaded)) sidebar.ScrollIntoView(entries[current]);
            }
            finally { synchronizing = false; }
            copyButton.IsEnabled = current >= 0 && !copying;
            filterButton.Background = filter.IsDefault ? Brushes.Transparent : ReviewPalette.Edit;
        }

        private void RefreshNavigation()
        {
            feedback++;
            int count = manuscript.Points.Count;
            previous.IsEnabled = current > 0;
            next.IsEnabled = current + 1 < count;
            position.Text = count == 0 ? "" : (current + 1) + " / " + count;
            if (count == 0)
            {
                description.Text = source.Points.Count == 0 ? "没有修订或批注"
                    : filter.IsDefault && source.Points.TrueForAll(p => p.Kind == "format")
                    ? "仅有格式修改" : "当前筛选下没有意见";
                return;
            }
            description.Text = ReviewEntry.Describe(manuscript.Points[current]);
        }

        internal void Previous() { GoTo(current - 1); }
        internal void Next() { GoTo(current + 1); }

        private void SelectEntry(int target)
        {
            EnsureSidebar();
            foreach (var entry in related) entry.Related = false;
            related.Clear();
            current = target;
            synchronizing = true;
            try { sidebar.SelectedIndex = target; }
            finally { synchronizing = false; }
            sidebar.ScrollIntoView(sidebar.Items[target]);
            RefreshNavigation();
        }

        private void GoTo(int target)
        {
            if (synchronizing || target < 0 || target >= manuscript.Points.Count) return;
            SelectEntry(target);
            Reveal();
        }

        // A body click must not move the text under the pointer. Keep one current
        // navigation point while lighting up every other overlapping sidebar row.
        private void BodyClicked(List<ReviewPoint> points)
        {
            if (points.Count == 0) return;
            int index = manuscript.Points.IndexOf(points[0]);
            if (index < 0) return;
            SelectEntry(index);
            list.Highlight(points[0]);
            for (int i = 1; i < points.Count && index + 1 < manuscript.Points.Count; i++)
            {
                index = manuscript.Points.IndexOf(points[i], index + 1);
                if (index < 0) break;
                var item = (ReviewEntry)sidebar.Items[index];
                item.Related = true;
                related.Add(item);
            }
        }

        private void Reveal()
        {
            if (current >= 0) list.Reveal(manuscript.Points[current]);
        }

        internal void CopySelection()
        {
            clipboardRequest++;
            var owner = Window.GetWindow(this);
            if (owner == null) return;
            string selected = list.SelectedText();
            if (!string.IsNullOrEmpty(selected)) PlainClipboard.TrySet(new WindowInteropHelper(owner).Handle, selected);
        }

        private async void CopySummary()
        {
            var owner = Window.GetWindow(this);
            if (owner == null || copying || current < 0) return;
            var snapshot = manuscript;
            int request = ++clipboardRequest;
            copying = true;
            copyButton.IsEnabled = false;
            bool copied = false;
            try
            {
                string text = await Task.Run(() => ReviewText.Summary(snapshot));
                for (int i = 0; i < 3; i++)
                {
                    if (request != clipboardRequest || !IsVisible || snapshot != manuscript ||
                        Window.GetWindow(this) != owner) return;
                    if (PlainClipboard.TrySet(new WindowInteropHelper(owner).Handle, text)) { copied = true; break; }
                    await Task.Delay(40);
                }
            }
            catch (Exception) { copied = false; }
            finally
            {
                copying = false;
                copyButton.IsEnabled = current >= 0;
            }
            if (request != clipboardRequest || !IsVisible || snapshot != manuscript) return;
            description.Text = copied ? "已复制 " + snapshot.Points.Count + " 处" : "复制失败，请重试";
            int version = ++feedback;
            await Task.Delay(1600);
            if (IsLoaded && feedback == version) RefreshNavigation();
        }
    }
}
