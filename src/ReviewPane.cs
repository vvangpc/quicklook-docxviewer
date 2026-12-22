using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Shapes;
using System.Windows.Threading;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal static class ReviewPalette
    {
        internal static readonly Brush Ink = ColorBrush(36, 43, 49);
        internal static readonly Brush Muted = ColorBrush(80, 93, 106);
        internal static readonly Brush Blue = ColorBrush(20, 77, 132);
        internal static readonly Brush Edit = ColorBrush(219, 237, 253);
        internal static readonly Brush Comment = ColorBrush(255, 240, 193);
        internal static readonly Brush Gold = ColorBrush(113, 78, 16);
        internal static readonly Brush Active = ColorBrush(29, 88, 146);
        internal static readonly Brush Line = ColorBrush(218, 223, 229);
        internal static readonly Brush Sidebar = ColorBrush(248, 249, 251);
        internal static readonly Brush Hover = ColorBrush(237, 240, 244);

        private static Brush ColorBrush(byte r, byte g, byte b)
        {
            var brush = new SolidColorBrush(Color.FromRgb(r, g, b));
            brush.Freeze();
            return brush;
        }
    }

    internal static class ReviewText
    {
        private static string Clip(string text, int limit)
        {
            if (text == null || text.Length <= limit) return text;
            int cut = limit;
            if (cut > 0 && char.IsHighSurrogate(text[cut - 1])) cut--;
            return text.Substring(0, cut) + "…";
        }

        internal static string Range(ReviewManuscript book, ReviewPoint point, int limit = int.MaxValue)
        {
            if (point.AfterOverride != null) return Clip(point.AfterOverride, limit);
            if (point.EndParagraph < point.Paragraph) return "";
            var result = new StringBuilder();
            for (int p = point.Paragraph; p <= point.EndParagraph; p++)
            {
                if (p != point.Paragraph) result.AppendLine();
                var runs = book.Paragraphs[p].Runs;
                int stop = p == point.EndParagraph ? point.EndRun : runs.Count;
                for (int r = p == point.Paragraph ? point.Run : 0; r < stop; r++)
                {
                    string text = runs[r].Text;
                    if (string.IsNullOrEmpty(text)) continue;
                    if (text.Length > limit - result.Length)
                    {
                        int take = Math.Max(0, limit - result.Length);
                        if (take > 0 && char.IsHighSurrogate(text[take - 1])) take--;
                        return result.Append(text, 0, take).Append('…').ToString();
                    }
                    result.Append(text);
                }
                if (result.Length >= limit && p < point.EndParagraph) return result.Append('…').ToString();
            }
            return result.ToString();
        }

        internal static string Hover(ReviewManuscript book, ReviewPoint point)
        {
            if (point.Kind == "comment") return Clip(point.Text, 600);
            return Change(book, point, 450);
        }

        private static string Change(ReviewManuscript book, ReviewPoint point, int limit = int.MaxValue)
        {
            string before = string.IsNullOrEmpty(point.Before) ? "〔无可提取文字〕" : Clip(point.Before, limit);
            if (point.Kind == "delete") return "删除前　" + before;
            string after = Range(book, point, limit);
            if (point.Kind == "format") return after.Length == 0 ? "格式修改" : "格式修改　" + after;
            if (after.Length == 0) after = "〔无可提取文字〕";
            if (point.Kind == "replace") return "修改前　" + before + Environment.NewLine + "修改后　" + after;
            return (point.Kind == "move" ? "移入　" : "新增　") + after;
        }

        internal static string Summary(ReviewManuscript book)
        {
            var output = new StringBuilder();
            for (int i = 0; i < book.Points.Count; i++)
            {
                var point = book.Points[i];
                if (i > 0) output.AppendLine().AppendLine();
                output.Append(i + 1).Append(". 第 ").Append(point.Paragraph + 1).Append(" 段 · ")
                    .Append(ReviewEntry.KindName(point.Kind));
                if (point.Resolved) output.Append("（已解决）");
                if (point.Kind != "comment")
                {
                    if (!string.IsNullOrWhiteSpace(point.Author)) output.Append(" · ").Append(point.Author);
                    output.AppendLine().Append(Change(book, point));
                    continue;
                }
                string quote = Range(book, point);
                if (quote.Length > 0) output.AppendLine().Append("对应正文　").Append(quote);
                if (point.CommentText != null)
                    output.AppendLine().Append(string.IsNullOrWhiteSpace(point.Author) ? "批注" : point.Author)
                        .Append("　").Append(point.CommentText);
                if (point.Replies != null)
                    foreach (var reply in point.Replies)
                        output.AppendLine().Append("回复　").Append(reply.Author).Append("　").Append(reply.Text);
            }
            return output.ToString();
        }
    }

    internal sealed class ReviewEntry : INotifyPropertyChanged
    {
        private const int PreviewLength = 72;
        private readonly ReviewManuscript manuscript;
        private string preview;
        private bool related;

        public event PropertyChangedEventHandler PropertyChanged;

        public bool Related
        {
            get { return related; }
            internal set
            {
                if (related == value) return;
                related = value;
                var changed = PropertyChanged;
                if (changed != null) changed(this, new PropertyChangedEventArgs("Related"));
            }
        }

        internal ReviewEntry(ReviewManuscript manuscript, int index)
        {
            this.manuscript = manuscript;
            Index = index;
        }

        public int Index { get; private set; }
        private ReviewPoint Point { get { return manuscript.Points[Index]; } }
        public string Label { get { return Describe(Point); } }
        public string Preview { get { return preview ?? (preview = BuildPreview()); } }
        internal string Hover() { return ReviewText.Hover(manuscript, Point); }

        internal static string Describe(ReviewPoint point)
        {
            string label = KindName(point.Kind);
            if (point.Resolved) label += "（已解决）";
            return string.IsNullOrWhiteSpace(point.Author) ? label : label + " · " + point.Author;
        }

        internal static string KindName(string kind)
        {
            switch (kind)
            {
                case "insert": return "新增";
                case "replace": return "替换";
                case "delete": return "删除";
                case "comment": return "批注";
                case "move": return "移动";
                default: return "格式修改";
            }
        }

        private string BuildPreview()
        {
            var point = Point;
            var runs = manuscript.Paragraphs[point.Paragraph].Runs;
            var text = new StringBuilder();
            if (point.Kind == "comment")
            {
                Append(text, point.Text);
                if (text.Length > 0) return Finish(text);
            }
            string location = "第 " + (point.Paragraph + 1) + " 段";
            if (point.Kind == "delete")
            {
                string before = Neighbour(runs, point.Run - 1, -1);
                string after = Neighbour(runs, point.Run + 1, 1);
                return before.Length + after.Length > 0
                    ? before + "〔此处有删除〕" + after : location + " · 此处有删除";
            }
            if (point.EndParagraph >= point.Paragraph)
                Append(text, ReviewText.Range(manuscript, point, PreviewLength + 1));
            else if (point.Kind == "format" && point.Run < runs.Count)
                Append(text, runs[point.Run].Text);
            return text.Length > 0 ? Finish(text) : location;
        }

        private static string Neighbour(List<ReviewRun> runs, int index, int direction)
        {
            const int length = 18;
            for (int seen = 0; seen < 24 && index >= 0 && index < runs.Count; seen++, index += direction)
            {
                string text = runs[index].Text;
                if (string.IsNullOrWhiteSpace(text)) continue;
                if (text.Length > length)
                {
                    int cut = direction > 0 ? length : text.Length - length;
                    if (char.IsLowSurrogate(text[cut])) cut += direction > 0 ? -1 : 1;
                    text = direction > 0 ? text.Substring(0, cut) + "…" : "…" + text.Substring(cut);
                }
                var excerpt = new StringBuilder();
                Append(excerpt, text);
                return Finish(excerpt);
            }
            return "";
        }

        private static void Append(StringBuilder result, string value)
        {
            if (value == null) return;
            foreach (char c in value)
            {
                if (result.Length > PreviewLength) break;
                if (!char.IsWhiteSpace(c)) result.Append(c);
                else if (result.Length > 0 && result[result.Length - 1] != ' ') result.Append(' ');
            }
        }

        private static string Finish(StringBuilder text)
        {
            if (text.Length <= PreviewLength) return text.ToString().TrimEnd();
            int length = char.IsHighSurrogate(text[PreviewLength - 1]) ? PreviewLength - 1 : PreviewLength;
            return text.ToString(0, length).TrimEnd() + "…";
        }
    }

    internal sealed class ReviewEntries : IList
    {
        private readonly ReviewManuscript book;
        private readonly Dictionary<int, ReviewEntry> cache = new Dictionary<int, ReviewEntry>();

        internal ReviewEntries(ReviewManuscript book) { this.book = book; }
        public int Count { get { return book.Points.Count; } }
        internal int CachedCount { get { return cache.Count; } }

        internal ReviewEntry this[int index]
        {
            get
            {
                if (index < 0 || index >= Count) throw new ArgumentOutOfRangeException("index");
                ReviewEntry entry;
                if (!cache.TryGetValue(index, out entry))
                {
                    entry = new ReviewEntry(book, index);
                    cache.Add(index, entry);
                }
                return entry;
            }
        }

        public int IndexOf(object value)
        {
            var entry = value as ReviewEntry;
            ReviewEntry existing;
            return entry != null && cache.TryGetValue(entry.Index, out existing) && existing == entry ? entry.Index : -1;
        }

        public bool Contains(object value) { return IndexOf(value) >= 0; }
        public IEnumerator GetEnumerator() { for (int i = 0; i < Count; i++) yield return this[i]; }

        public void CopyTo(Array array, int index)
        {
            if (array == null) throw new ArgumentNullException("array");
            if (index < 0) throw new ArgumentOutOfRangeException("index");
            if (array.Rank != 1 || array.Length - index < Count) throw new ArgumentException("array");
            for (int i = 0; i < Count; i++) array.SetValue(this[i], index + i);
        }

        object IList.this[int index] { get { return this[index]; } set { throw new NotSupportedException(); } }
        bool IList.IsReadOnly { get { return true; } }
        bool IList.IsFixedSize { get { return true; } }
        bool ICollection.IsSynchronized { get { return false; } }
        object ICollection.SyncRoot { get { return this; } }
        int IList.Add(object value) { throw new NotSupportedException(); }
        void IList.Insert(int index, object value) { throw new NotSupportedException(); }
        void IList.Remove(object value) { throw new NotSupportedException(); }
        void IList.RemoveAt(int index) { throw new NotSupportedException(); }
        void IList.Clear() { throw new NotSupportedException(); }
    }

    internal sealed class ReviewPane : DockPanel, IDisposable
    {
        private sealed class SidebarList : ListBox
        {
            protected override AutomationPeer OnCreateAutomationPeer() { return null; }
        }

        [DllImport("user32.dll", SetLastError = true)] private static extern bool OpenClipboard(IntPtr owner);
        [DllImport("user32.dll")] private static extern bool CloseClipboard();
        [DllImport("user32.dll", SetLastError = true)] private static extern bool EmptyClipboard();
        [DllImport("user32.dll", SetLastError = true)] private static extern IntPtr SetClipboardData(uint format, IntPtr data);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern IntPtr GlobalAlloc(uint flags, UIntPtr bytes);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern IntPtr GlobalLock(IntPtr data);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern bool GlobalUnlock(IntPtr data);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern IntPtr GlobalFree(IntPtr data);

        [ThreadStatic] private static DataTemplate rowTemplate;
        [ThreadStatic] private static Style rowStyle;

        private readonly ReviewManuscript source;
        private readonly ReviewFilter filter = new ReviewFilter();
        private readonly ReviewImageLoader images = new ReviewImageLoader();
        private ReviewManuscript manuscript;
        private readonly DockPanel body;
        private ReviewPageList list;
        private readonly Grid layout;
        private ListBox sidebar;
        private readonly Button previous, next;
        private readonly TextBlock position, description;
        private Button filterButton, copyButton;
        private ContextMenu filterMenu;
        private readonly List<ReviewEntry> related = new List<ReviewEntry>();
        private DispatcherOperation revealOperation;
        private int current, feedback;
        private bool synchronizing, copying, disposed;

        public ReviewPane(ReviewManuscript source)
        {
            this.source = source;
            Background = Brushes.White;
            TextElement.SetFontFamily(this, new FontFamily("Microsoft YaHei UI"));
            TextElement.SetForeground(this, ReviewPalette.Ink);

            // Clean DOCX without any revisions or comments opens in full-width pure reading mode.
            if (source.Points.Count == 0)
            {
                manuscript = source;
                list = new ReviewPageList(manuscript, images);
                AutomationProperties.SetAutomationId(list, "ReviewBody");
                Children.Add(list);
                return;
            }

            var toolbar = new DockPanel { Margin = new Thickness(20, 8, 20, 8) };
            var navigation = new StackPanel { Orientation = Orientation.Horizontal };
            previous = NavButton("上一处", Previous);
            next = NavButton("下一处", Next);
            position = new TextBlock {
                VerticalAlignment = VerticalAlignment.Center, Foreground = ReviewPalette.Muted,
                Margin = new Thickness(10, 0, 10, 0)
            };
            navigation.Children.Add(previous);
            navigation.Children.Add(position);
            navigation.Children.Add(next);
            DockPanel.SetDock(navigation, Dock.Right);
            toolbar.Children.Add(navigation);
            description = new TextBlock {
                FontSize = 15, FontWeight = FontWeights.SemiBold,
                VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis
            };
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
            var button = new Button {
                Content = label, Background = Brushes.White, Foreground = ReviewPalette.Ink,
                BorderBrush = ReviewPalette.Line, BorderThickness = new Thickness(1), Padding = new Thickness(10, 4, 10, 4),
                MinHeight = 29, VerticalContentAlignment = VerticalAlignment.Center
            };
            button.Click += (s, e) => action();
            return button;
        }

        private void FirstLoaded(object sender, RoutedEventArgs e)
        {
            Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() =>
            {
                if (IsLoaded) EnsureSidebar();
            }));
        }

        private void EnsureSidebar()
        {
            if (sidebar != null || layout == null) return;
            Loaded -= FirstLoaded;
            sidebar = CreateSidebar();
            var rail = SidebarPanel(sidebar);
            Grid.SetColumn(rail, 1);
            layout.Children.Add(rail);
            BindSidebar();
        }

        private void ApplyFilter()
        {
            CancelReveal();
            manuscript = filter.Apply(source);
            if (list != null)
            {
                list.PointsClicked -= BodyClicked;
                body.Children.Remove(list);
                list.Release();
            }
            list = new ReviewPageList(manuscript, images);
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
                description.Text = filter.IsDefault && source.Points.TrueForAll(p => p.Kind == "format")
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

        private void CancelReveal()
        {
            if (revealOperation != null)
            {
                revealOperation.Abort();
                revealOperation = null;
            }
        }

        private void FlushReveal()
        {
            revealOperation = null;
            if (disposed || list == null || current < 0 || current >= manuscript.Points.Count) return;
            list.Reveal(manuscript.Points[current]);
        }

        private void GoTo(int target)
        {
            if (synchronizing || disposed || target < 0 || target >= manuscript.Points.Count) return;
            SelectEntry(target);
            if (current < 0 || list == null) return;
            var point = manuscript.Points[current];
            if (list.TryRevealLoaded(point))
            {
                CancelReveal();
                return;
            }
            list.Highlight(point);
            if (revealOperation == null)
                revealOperation = Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(FlushReveal));
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            CancelReveal();
            CloseFilter();
            if (list != null)
            {
                list.PointsClicked -= BodyClicked;
                list.Release();
                list = null;
            }
            images.Clear();
        }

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

        internal void CopySelection()
        {
            var owner = Window.GetWindow(this);
            if (owner == null || list == null) return;
            string selected = list.SelectedText();
            if (!string.IsNullOrEmpty(selected)) TrySetClipboardText(owner, selected);
        }

        private async void CopySummary()
        {
            var owner = Window.GetWindow(this);
            if (owner == null || copying || current < 0) return;
            var snapshot = manuscript;
            copying = true;
            copyButton.IsEnabled = false;
            bool copied = false;
            try
            {
                string text = await Task.Run(() => ReviewText.Summary(snapshot));
                if (IsVisible && snapshot == manuscript) copied = TrySetClipboardText(owner, text);
            }
            catch { copied = false; }
            finally
            {
                copying = false;
                copyButton.IsEnabled = current >= 0;
            }
            if (!IsVisible || snapshot != manuscript) return;
            description.Text = copied ? "已复制 " + snapshot.Points.Count + " 处" : "复制失败，请重试";
            int version = ++feedback;
            await Task.Delay(1600);
            if (IsLoaded && feedback == version) RefreshNavigation();
        }

        private static bool TrySetClipboardText(Window owner, string value)
        {
            var handle = new WindowInteropHelper(owner).Handle;
            if (handle == IntPtr.Zero || !OpenClipboard(handle)) return false;
            IntPtr memory = IntPtr.Zero;
            try
            {
                byte[] bytes = Encoding.Unicode.GetBytes(value.Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", "\r\n") + "\0");
                memory = GlobalAlloc(2, (UIntPtr)bytes.Length);
                if (memory == IntPtr.Zero) return false;
                IntPtr address = GlobalLock(memory);
                if (address == IntPtr.Zero) return false;
                try { Marshal.Copy(bytes, 0, address, bytes.Length); }
                finally { GlobalUnlock(memory); }
                if (!EmptyClipboard() || SetClipboardData(13, memory) == IntPtr.Zero) return false;
                memory = IntPtr.Zero;
                return true;
            }
            catch { return false; }
            finally
            {
                if (memory != IntPtr.Zero) GlobalFree(memory);
                CloseClipboard();
            }
        }

        private Border SidebarPanel(ListBox entries)
        {
            var title = new TextBlock {
                Text = "修订和批注", TextTrimming = TextTrimming.CharacterEllipsis,
                FontSize = 15, FontWeight = FontWeights.SemiBold,
                Foreground = ReviewPalette.Ink, VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(14, 0, 2, 0)
            };
            var heading = new DockPanel { Margin = new Thickness(0, 0, 7, 0) };
            filterButton = IconButton("ReviewFilter", "筛选", "M2,3 H18 L12,10 V16 L8,18 V10 Z", OpenFilter);
            copyButton = IconButton("ReviewCopy", "复制当前筛选的意见", "M7,7 H17 V18 H7 Z M4,14 H2 V2 H13 V4", CopySummary);
            heading.Children.Add(copyButton);
            heading.Children.Add(filterButton);
            heading.Children.Add(title);
            var header = new Border {
                Height = 46, Child = heading, BorderThickness = new Thickness(0, 0, 0, 1), BorderBrush = ReviewPalette.Line
            };
            var panel = new DockPanel();
            SetDock(header, Dock.Top);
            panel.Children.Add(header);
            panel.Children.Add(entries);
            return new Border {
                Background = ReviewPalette.Sidebar, BorderBrush = ReviewPalette.Line,
                BorderThickness = new Thickness(1, 0, 0, 0), Child = panel
            };
        }

        private ListBox CreateSidebar()
        {
            var entries = new SidebarList {
                Background = Brushes.Transparent, BorderThickness = new Thickness(0),
                ItemTemplate = rowTemplate ?? (rowTemplate = SidebarTemplate()),
                ItemContainerStyle = rowStyle ?? (rowStyle = SidebarRowStyle())
            };
            AutomationProperties.SetAutomationId(entries, "ReviewSidebar");
            AutomationProperties.SetName(entries, "修订和批注");
            ScrollViewer.SetCanContentScroll(entries, true);
            ScrollViewer.SetHorizontalScrollBarVisibility(entries, ScrollBarVisibility.Disabled);
            ScrollViewer.SetVerticalScrollBarVisibility(entries, ScrollBarVisibility.Auto);
            VirtualizingPanel.SetIsVirtualizing(entries, true);
            VirtualizingPanel.SetVirtualizationMode(entries, VirtualizationMode.Recycling);
            entries.SelectionChanged += (s, e) => { if (entries.SelectedIndex != current) GoTo(entries.SelectedIndex); };
            entries.PreviewMouseLeftButtonDown += (s, e) =>
            {
                var origin = e.OriginalSource as DependencyObject;
                var row = origin == null ? null : ItemsControl.ContainerFromElement(entries, origin) as ListBoxItem;
                if (row != null && row.IsSelected) GoTo(entries.SelectedIndex);
            };
            entries.PreviewKeyDown += (s, e) =>
            {
                if (e.Key != Key.Enter || entries.SelectedIndex < 0) return;
                GoTo(entries.SelectedIndex);
                e.Handled = true;
            };
            return entries;
        }

        private static void ShowRowTip(object sender, ToolTipEventArgs args)
        {
            var row = (ListBoxItem)sender;
            var entry = row.Content as ReviewEntry;
            string text = entry == null ? null : entry.Hover();
            if (string.IsNullOrEmpty(text)) { args.Handled = true; return; }
            row.ToolTip = new TextBlock {
                Text = text, TextWrapping = TextWrapping.Wrap, MaxWidth = 460,
                MaxHeight = 330, TextTrimming = TextTrimming.CharacterEllipsis
            };
        }

        private static Button IconButton(string id, string name, string path, Action action)
        {
            var icon = new Path {
                Width = 20, Height = 20, Data = Geometry.Parse(path), Stroke = ReviewPalette.Ink,
                StrokeLineJoin = PenLineJoin.Round, StrokeThickness = 1.6
            };
            var button = new Button {
                Content = icon, Width = 31, Height = 31, ToolTip = name, BorderThickness = new Thickness(0),
                Background = Brushes.Transparent, Cursor = Cursors.Hand
            };
            AutomationProperties.SetAutomationId(button, id);
            AutomationProperties.SetName(button, name);
            DockPanel.SetDock(button, Dock.Right);
            button.Click += (s, e) => action();
            return button;
        }

        internal bool FilterOpen { get { return filterMenu != null && filterMenu.IsOpen; } }

        internal void CloseFilter()
        {
            if (filterMenu != null) filterMenu.IsOpen = false;
        }

        private MenuItem Option(string label, bool selected, Action apply)
        {
            var item = new MenuItem { Header = label, IsCheckable = true, IsChecked = selected, Padding = new Thickness(6, 5, 12, 5) };
            item.Click += (s, e) =>
            {
                CloseFilter();
                apply();
                ApplyFilter();
            };
            return item;
        }

        private void OpenFilter()
        {
            if (FilterOpen) { CloseFilter(); return; }
            filterMenu = BuildFilterMenu();
            filterMenu.IsOpen = true;
        }

        internal ContextMenu BuildFilterMenu()
        {
            var menu = new ContextMenu {
                PlacementTarget = filterButton, MinWidth = 185,
                Placement = PlacementMode.Bottom,
                Background = Brushes.White, Foreground = ReviewPalette.Ink, FontSize = 14,
                FontFamily = new FontFamily("Microsoft YaHei UI")
            };
            menu.Closed += (s, e) => { if (filterMenu == menu) filterMenu = null; };
            menu.Items.Add(Option("全部  " + (filter.Comments + filter.Changes),
                filter.Kind == ReviewKind.All, () => filter.Kind = ReviewKind.All));
            menu.Items.Add(Option("仅批注  " + filter.Comments,
                filter.Kind == ReviewKind.Comments, () => filter.Kind = ReviewKind.Comments));
            menu.Items.Add(Option("仅修订  " + filter.Changes,
                filter.Kind == ReviewKind.Changes, () => filter.Kind = ReviewKind.Changes));
            menu.Items.Add(new Separator());
            var authors = new MenuItem { Header = "作者", Padding = new Thickness(6, 5, 12, 5) };
            authors.Items.Add(Option("全部作者", filter.Author == null, () => filter.Author = null));
            foreach (var author in ReviewFilter.Authors(source))
            {
                var name = author.Length == 0 ? "未署名" : author.Replace("_", "__");
                authors.Items.Add(Option(name, filter.Author == author, () => filter.Author = author));
            }
            if (filter.Author != null) authors.Header = "作者 · " + (filter.Author.Length == 0 ? "未署名" : filter.Author.Replace("_", "__"));
            menu.Items.Add(authors);
            menu.Items.Add(new Separator());
            menu.Items.Add(Option("隐藏已解决批注", filter.HideResolved, () => filter.HideResolved = !filter.HideResolved));
            menu.Items.Add(Option("隐藏格式修改", filter.HideFormat, () => filter.HideFormat = !filter.HideFormat));
            return menu;
        }

        private static DataTemplate SidebarTemplate()
        {
            var stack = new FrameworkElementFactory(typeof(StackPanel));
            stack.SetValue(FrameworkElement.MarginProperty, new Thickness(13, 9, 12, 10));

            var label = new FrameworkElementFactory(typeof(TextBlock));
            label.SetBinding(TextBlock.TextProperty, new Binding("Label"));
            label.SetValue(TextBlock.FontSizeProperty, 12.0);
            label.SetValue(TextBlock.FontWeightProperty, FontWeights.SemiBold);
            label.SetValue(TextBlock.ForegroundProperty, ReviewPalette.Muted);
            label.SetValue(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis);
            stack.AppendChild(label);

            var preview = new FrameworkElementFactory(typeof(TextBlock));
            preview.SetBinding(TextBlock.TextProperty, new Binding("Preview"));
            preview.SetValue(FrameworkElement.MarginProperty, new Thickness(0, 3, 0, 0));
            preview.SetValue(TextBlock.FontSizeProperty, 14.0);
            preview.SetValue(TextBlock.ForegroundProperty, ReviewPalette.Ink);
            preview.SetValue(TextBlock.TextWrappingProperty, TextWrapping.Wrap);
            preview.SetValue(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis);
            preview.SetValue(TextBlock.LineStackingStrategyProperty, LineStackingStrategy.BlockLineHeight);
            preview.SetValue(TextBlock.LineHeightProperty, 21.0);
            preview.SetValue(FrameworkElement.MaxHeightProperty, 42.0);
            stack.AppendChild(preview);
            return new DataTemplate { VisualTree = stack };
        }

        private static Style SidebarRowStyle()
        {
            var border = new FrameworkElementFactory(typeof(Border));
            border.SetValue(Border.BorderThicknessProperty, new Thickness(3, 0, 0, 0));
            border.SetValue(Border.BorderBrushProperty, new TemplateBindingExtension(Control.BorderBrushProperty));
            border.SetValue(Border.BackgroundProperty, new TemplateBindingExtension(Control.BackgroundProperty));
            border.AppendChild(new FrameworkElementFactory(typeof(ContentPresenter)));

            var style = new Style(typeof(ListBoxItem));
            style.Setters.Add(new Setter(Control.TemplateProperty, new ControlTemplate(typeof(ListBoxItem)) { VisualTree = border }));
            style.Setters.Add(new Setter(Control.BackgroundProperty, Brushes.Transparent));
            style.Setters.Add(new Setter(Control.BorderBrushProperty, Brushes.Transparent));
            style.Setters.Add(new Setter(FrameworkElement.CursorProperty, Cursors.Hand));
            style.Setters.Add(new Setter(ToolTipService.ToolTipProperty, ""));
            style.Setters.Add(new Setter(ToolTipService.InitialShowDelayProperty, 400));
            style.Setters.Add(new EventSetter(ToolTipService.ToolTipOpeningEvent, new ToolTipEventHandler(ShowRowTip)));
            var hover = new Trigger { Property = UIElement.IsMouseOverProperty, Value = true };
            hover.Setters.Add(new Setter(Control.BackgroundProperty, ReviewPalette.Hover));
            style.Triggers.Add(hover);
            var relatedRow = new DataTrigger { Binding = new Binding("Related"), Value = true };
            relatedRow.Setters.Add(new Setter(Control.BackgroundProperty, ReviewPalette.Edit));
            relatedRow.Setters.Add(new Setter(Control.BorderBrushProperty, ReviewPalette.Active));
            style.Triggers.Add(relatedRow);
            var selected = new Trigger { Property = ListBoxItem.IsSelectedProperty, Value = true };
            selected.Setters.Add(new Setter(Control.BackgroundProperty, ReviewPalette.Edit));
            selected.Setters.Add(new Setter(Control.BorderBrushProperty, ReviewPalette.Active));
            style.Triggers.Add(selected);
            return style;
        }
    }
}
