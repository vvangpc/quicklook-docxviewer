using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Paragraph = System.Windows.Documents.Paragraph;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed partial class ReviewPane : DockPanel
    {
        private const int PageSize = 12;
        private static readonly Brush Ink = ColorBrush(36, 43, 49);
        private static readonly Brush Muted = ColorBrush(80, 93, 106);
        private static readonly Brush Blue = ColorBrush(20, 77, 132);
        private static readonly Brush Edit = ColorBrush(219, 237, 253);
        private static readonly Brush Comment = ColorBrush(255, 240, 193);
        private static readonly Brush Gold = ColorBrush(113, 78, 16);
        private static readonly Brush Active = ColorBrush(29, 88, 146);
        private static readonly Brush Line = ColorBrush(218, 223, 229);
        private readonly ReviewManuscript manuscript;
        private readonly ILookup<int, ReviewPoint> byParagraph;
        private readonly PageList list;
        private readonly ListBox sidebar;
        private readonly Button previous, next;
        private readonly TextBlock position, description;
        private readonly List<Page> pages = new List<Page>();
        private readonly Dictionary<ReviewImage, WeakReference> decodedImages = new Dictionary<ReviewImage, WeakReference>();
        private readonly Dictionary<ReviewImage, Task<BitmapSource>> loadingImages = new Dictionary<ReviewImage, Task<BitmapSource>>();
        private int current;

        private static Brush ColorBrush(byte r, byte g, byte b)
        {
            var brush = new SolidColorBrush(Color.FromRgb(r, g, b));
            brush.Freeze();
            return brush;
        }

        public ReviewPane(ReviewManuscript manuscript)
        {
            this.manuscript = manuscript;
            byParagraph = manuscript.Points.ToLookup(point => point.Paragraph);
            Background = Brushes.White;
            TextElement.SetFontFamily(this, new FontFamily("Microsoft YaHei UI"));
            TextElement.SetForeground(this, Ink);
            var toolbar = new DockPanel { Margin = new Thickness(20, 8, 20, 8) };
            var navigation = new StackPanel { Orientation = Orientation.Horizontal };
            previous = NavButton("上一处", Previous);
            next = NavButton("下一处", Next);
            position = new TextBlock { VerticalAlignment = VerticalAlignment.Center, Foreground = Muted,
                Margin = new Thickness(10, 0, 10, 0) };
            navigation.Children.Add(previous);
            navigation.Children.Add(position);
            navigation.Children.Add(next);
            DockPanel.SetDock(navigation, Dock.Right);
            toolbar.Children.Add(navigation);
            description = new TextBlock { FontSize = 15, FontWeight = FontWeights.SemiBold,
                VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis };
            toolbar.Children.Add(description);
            var bar = new Border { Child = toolbar, BorderBrush = Line, BorderThickness = new Thickness(0, 0, 0, 1) };
            SetDock(bar, Dock.Top);
            for (int i = 0; i < manuscript.Paragraphs.Count; i += PageSize)
                pages.Add(new Page(this, i, Math.Min(i + PageSize, manuscript.Paragraphs.Count)));
            list = new PageList(pages);
            AutomationProperties.SetAutomationId(list, "ReviewBody");
            var body = new DockPanel();
            body.Children.Add(bar);
            body.Children.Add(list);
            var layout = new Grid();
            layout.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(7, GridUnitType.Star) });
            layout.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(3, GridUnitType.Star), MaxWidth = 320 });
            layout.Children.Add(body);
            sidebar = CreateSidebar();
            var rail = SidebarPanel(sidebar);
            Grid.SetColumn(rail, 1);
            layout.Children.Add(rail);
            Children.Add(layout);
            if (manuscript.Points.Count > 0) sidebar.SelectedIndex = current;
            Loaded += FirstLoaded;
            RefreshNavigation();
        }

        private static Button NavButton(string label, Action action)
        {
            var button = new Button { Content = label, Background = Brushes.White, Foreground = Ink,
                BorderBrush = Line, BorderThickness = new Thickness(1), Padding = new Thickness(10, 4, 10, 4),
                MinHeight = 29, VerticalContentAlignment = VerticalAlignment.Center };
            button.Click += (s, e) => action();
            return button;
        }

        private void FirstLoaded(object sender, RoutedEventArgs e)
        {
            Loaded -= FirstLoaded;
            Reveal();
            PreviewTiming.Observe(this, true);
        }

        private void RefreshNavigation()
        {
            int count = manuscript.Points.Count;
            previous.IsEnabled = current > 0;
            next.IsEnabled = current + 1 < count;
            position.Text = count == 0 ? "0 / 0" : (current + 1) + " / " + count;
            if (count == 0) { description.Text = "没有修订或批注"; return; }
            description.Text = ((ReviewEntry)sidebar.Items[current]).Label;
        }

        internal void Previous() { GoTo(current - 1); }
        internal void Next() { GoTo(current + 1); }

        private void GoTo(int target)
        {
            if (target < 0 || target >= manuscript.Points.Count) return;
            if (current != target)
            {
                var old = manuscript.Points[current];
                var view = pages[old.Paragraph / PageSize].View;
                if (view != null) view.Highlight(null);
                current = target;
                sidebar.SelectedIndex = target;
                RefreshNavigation();
            }
            sidebar.ScrollIntoView(sidebar.Items[target]);
            Reveal();
        }

        private void Reveal()
        {
            if (manuscript.Points.Count == 0) return;
            var point = manuscript.Points[current];
            var page = pages[point.Paragraph / PageSize];
            if (page.View == null) list.ScrollIntoView(page);
            list.UpdateLayout();
            // ScrollIntoView may not generate the destination until the next layout pass.
            if (page.View != null) page.View.Reveal(point);
            else Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
            {
                if (IsLoaded && manuscript.Points[current] == point && page.View != null) page.View.Reveal(point);
            }));
        }

        internal void CopySelection()
        {
            var owner = Window.GetWindow(this);
            if (owner == null) return;
            string selected = list.SelectedText();
            if (!string.IsNullOrEmpty(selected)) PlainClipboard.TrySet(new WindowInteropHelper(owner).Handle, selected);
        }

        private async Task<BitmapSource> LoadImage(ReviewImage source)
        {
            WeakReference reference;
            if (decodedImages.TryGetValue(source, out reference))
            {
                var cached = reference.Target as BitmapSource;
                if (cached != null) return cached;
            }
            Task<BitmapSource> task;
            if (loadingImages.TryGetValue(source, out task)) return await task;
            task = Task.Run(() => ReviewBitmap.Decode(source.Read()));
            loadingImages.Add(source, task);
            try
            {
                var image = await task;
                if (image != null) decodedImages[source] = new WeakReference(image);
                return image;
            }
            finally { loadingImages.Remove(source); }
        }

        // Only the pages around the viewport own WPF documents. Word paragraphs stay together
        // so that ordinary sentence and multi-paragraph selections use native text positions.
        private sealed class Page
        {
            internal readonly ReviewPane Owner;
            internal readonly int Start, End;
            internal PageView View;
            internal Page(ReviewPane owner, int start, int end) { Owner = owner; Start = start; End = end; }
        }

        private sealed class PageList : ListBox
        {
            private readonly HashSet<PageView> visible = new HashSet<PageView>();
            private readonly DispatcherTimer dragScroll;
            private ScrollViewer scroll;
            private SelectionEnd anchor, focus;
            private bool dragging, across, selecting;

            private sealed class SelectionEnd
            {
                internal Page Page;
                internal int Offset;
            }

            internal PageList(List<Page> pages)
            {
                BorderThickness = new Thickness(0);
                Background = Brushes.White;
                HorizontalContentAlignment = HorizontalAlignment.Stretch;
                Focusable = false;
                ScrollViewer.SetCanContentScroll(this, true);
                ScrollViewer.SetHorizontalScrollBarVisibility(this, ScrollBarVisibility.Disabled);
                ScrollViewer.SetVerticalScrollBarVisibility(this, ScrollBarVisibility.Auto);
                VirtualizingPanel.SetIsVirtualizing(this, true);
                VirtualizingPanel.SetVirtualizationMode(this, VirtualizationMode.Recycling);
                VirtualizingPanel.SetScrollUnit(this, ScrollUnit.Pixel);
                VirtualizingPanel.SetCacheLength(this, new VirtualizationCacheLength(0.25));
                ItemsSource = pages;
                dragScroll = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(55) };
                dragScroll.Tick += DragScroll;
                PreviewMouseLeftButtonDown += BeginSelection;
                PreviewMouseMove += ExtendSelection;
                PreviewMouseLeftButtonUp += EndSelection;
                Unloaded += (s, e) => { dragScroll.Stop(); dragging = false; };
                AddHandler(RequestBringIntoViewEvent, new RequestBringIntoViewEventHandler((s, e) =>
                {
                    if (selecting) e.Handled = true;
                }));
                PreviewMouseWheel += (s, e) =>
                {
                    if (ScrollHost == null) return;
                    var step = SystemParameters.WheelScrollLines < 0 ? ScrollHost.ViewportHeight : SystemParameters.WheelScrollLines * 25;
                    ScrollHost.ScrollToVerticalOffset(ScrollHost.VerticalOffset - e.Delta / 120.0 * step);
                    e.Handled = true;
                };
            }

            private ScrollViewer ScrollHost
            {
                get
                {
                    if (scroll == null) scroll = Template.FindName("PART_ScrollViewer", this) as ScrollViewer;
                    if (scroll == null) scroll = DescendantScrollHost(this);
                    return scroll;
                }
            }

            private static ScrollViewer DescendantScrollHost(DependencyObject parent)
            {
                for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
                {
                    var child = VisualTreeHelper.GetChild(parent, i);
                    var found = child as ScrollViewer ?? DescendantScrollHost(child);
                    if (found != null) return found;
                }
                return null;
            }

            protected override DependencyObject GetContainerForItemOverride()
            {
                var presenter = new FrameworkElementFactory(typeof(ContentPresenter));
                presenter.SetBinding(ContentPresenter.ContentProperty, new Binding("Content") {
                    RelativeSource = new RelativeSource(RelativeSourceMode.TemplatedParent) });
                return new ListBoxItem { Focusable = false, HorizontalContentAlignment = HorizontalAlignment.Stretch,
                    Template = new ControlTemplate(typeof(ListBoxItem)) { VisualTree = presenter } };
            }

            protected override void PrepareContainerForItemOverride(DependencyObject element, object item)
            {
                base.PrepareContainerForItemOverride(element, item);
                var page = (Page)item;
                page.View = new PageView(page);
                ((ListBoxItem)element).Content = page.View;
                visible.Add(page.View);
                if (across) SelectIn(page.View);
            }

            protected override void ClearContainerForItemOverride(DependencyObject element, object item)
            {
                var page = (Page)item;
                visible.Remove(page.View);
                page.View = null;
                base.ClearContainerForItemOverride(element, item);
            }

            private SelectionEnd Hit(Point cursor)
            {
                cursor.Y = Math.Max(1, Math.Min(ActualHeight - 1, cursor.Y));
                foreach (var view in visible)
                {
                    if (!IsAncestorOf(view)) continue;
                    Point inside = TranslatePoint(cursor, view);
                    if (inside.Y < 0 || inside.Y >= view.ActualHeight) continue;
                    var caret = view.GetPositionFromPoint(inside, true);
                    if (caret != null) return new SelectionEnd { Page = view.Page, Offset = view.Document.ContentStart.GetOffsetToPosition(caret) };
                }
                return null;
            }

            private void BeginSelection(object sender, MouseButtonEventArgs e)
            {
                // Leave the scroll bar and double-click word selection to WPF.
                var cursor = e.GetPosition(this);
                if (ScrollHost != null && cursor.X > ActualWidth - SystemParameters.VerticalScrollBarWidth
                    && ScrollHost.ComputedVerticalScrollBarVisibility == Visibility.Visible) return;
                foreach (var view in visible)
                    if (!view.Selection.IsEmpty) view.Selection.Select(view.Selection.Start, view.Selection.Start);
                across = false;
                anchor = Hit(cursor);
                focus = anchor;
                dragging = anchor != null && e.ClickCount == 1;
                if (dragging) dragScroll.Start();
            }

            private void ExtendSelection(object sender, MouseEventArgs e)
            {
                if (!dragging || e.LeftButton != MouseButtonState.Pressed) return;
                Extend(e.GetPosition(this));
                if (across) e.Handled = true;
            }

            private void Extend(Point cursor)
            {
                var hit = Hit(cursor);
                if (hit == null || (!across && hit.Page == anchor.Page)) return;
                if (!across) { across = true; Mouse.Capture(this); }
                focus = hit;
                selecting = true;
                try { foreach (var view in visible) SelectIn(view); }
                finally { selecting = false; }
            }

            private void DragScroll(object sender, EventArgs args)
            {
                if (Mouse.LeftButton != MouseButtonState.Pressed) { dragging = false; dragScroll.Stop(); return; }
                var cursor = Mouse.GetPosition(this);
                var amount = cursor.Y < 2 ? -25 : cursor.Y > ActualHeight - 2 ? 25 : 0;
                if (amount == 0 || ScrollHost == null) return;
                ScrollHost.ScrollToVerticalOffset(ScrollHost.VerticalOffset + amount);
                UpdateLayout();
                Extend(cursor);
            }

            private void EndSelection(object sender, MouseButtonEventArgs e)
            {
                if (!dragging) return;
                dragging = false;
                dragScroll.Stop();
                if (across)
                {
                    Extend(e.GetPosition(this));
                    if (IsMouseCaptured) ReleaseMouseCapture();
                    e.Handled = true;
                }
            }

            private bool Forwards { get { return anchor.Page.Start < focus.Page.Start
                || (anchor.Page == focus.Page && anchor.Offset <= focus.Offset); } }

            private void SelectIn(PageView view)
            {
                var start = Forwards ? anchor : focus;
                var end = Forwards ? focus : anchor;
                var doc = view.Document;
                if (view.Page.Start < start.Page.Start || view.Page.Start > end.Page.Start)
                {
                    if (!view.Selection.IsEmpty) view.Selection.Select(doc.ContentStart, doc.ContentStart);
                    return;
                }
                var from = view.Page == start.Page ? doc.ContentStart.GetPositionAtOffset(start.Offset) : doc.ContentStart;
                var to = view.Page == end.Page ? doc.ContentStart.GetPositionAtOffset(end.Offset) : doc.ContentEnd;
                view.Selection.Select(from ?? doc.ContentStart, to ?? doc.ContentEnd);
            }

            internal string SelectedText()
            {
                if (across && focus != null)
                {
                    var start = Forwards ? anchor : focus;
                    var end = Forwards ? focus : anchor;
                    var output = new StringBuilder();
                    var pages = (List<Page>)ItemsSource;
                    for (int i = start.Page.Start / PageSize; i <= end.Page.Start / PageSize; i++)
                    {
                        var page = pages[i];
                        if (page == start.Page || page == end.Page)
                        {
                            var doc = (page.View ?? new PageView(page)).Document;
                            var from = page == start.Page ? doc.ContentStart.GetPositionAtOffset(start.Offset) : doc.ContentStart;
                            var to = page == end.Page ? doc.ContentStart.GetPositionAtOffset(end.Offset) : doc.ContentEnd;
                            output.Append(new TextRange(from ?? doc.ContentStart, to ?? doc.ContentEnd).Text);
                        }
                        else PageView.AppendText(page, output);
                    }
                    return output.ToString();
                }
                var focused = Keyboard.FocusedElement as PageView;
                if (focused != null && IsAncestorOf(focused)) return focused.Selection.Text;
                foreach (var page in (List<Page>)ItemsSource)
                    if (page.View != null && !page.View.Selection.IsEmpty) return page.View.Selection.Text;
                return "";
            }
        }

        private sealed class PageView : RichTextBox
        {
            internal readonly Page Page;
            private readonly Dictionary<ReviewPoint, Inline> anchors = new Dictionary<ReviewPoint, Inline>();
            private readonly Dictionary<ReviewPoint, Run> notes = new Dictionary<ReviewPoint, Run>();
            private Inline marked;
            private Brush backgroundBefore, foregroundBefore;
            private Run markedNote;

            internal PageView(Page page)
            {
                Page = page;
                IsReadOnly = true;
                IsInactiveSelectionHighlightEnabled = true;
                IsUndoEnabled = false;
                IsReadOnlyCaretVisible = false;
                BorderThickness = new Thickness(0);
                Background = Brushes.White;
                Foreground = Ink;
                Cursor = Cursors.IBeam;
                MaxWidth = 890;
                HorizontalAlignment = HorizontalAlignment.Stretch;
                Padding = new Thickness(22, page.Start == 0 ? 18 : 0, 22,
                    page.End == page.Owner.manuscript.Paragraphs.Count ? Math.Min(180, Math.Max(52, page.Owner.ActualHeight / 4)) : 0);
                VerticalScrollBarVisibility = HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled;
                var flow = new FlowDocument { FontFamily = new FontFamily("Microsoft YaHei UI"), Foreground = Ink,
                    FontSize = 16 };
                for (int p = page.Start; p < page.End; p++)
                    AppendParagraph(flow, page.Owner.manuscript.Paragraphs[p], page.Owner.byParagraph[p]);
                Document = flow;
                AutomationProperties.SetName(this, "改后正文");
                if (page.Owner.manuscript.Points.Count > 0) Highlight(page.Owner.manuscript.Points[page.Owner.current]);
            }

            private static string Marker(ReviewPoint point, ReviewRun run)
            {
                if (point.Kind == "delete") return "〔此处有删除〕";
                return run == null || (run.Source == null && string.IsNullOrEmpty(run.Text)) ? "〔" + ReviewEntry.KindName(point.Kind) + "〕" : null;
            }

            // Build the clipboard text for non-realized middle pages without constructing any WPF objects.
            internal static void AppendText(Page page, StringBuilder output)
            {
                for (int p = page.Start; p < page.End; p++)
                {
                    var data = page.Owner.manuscript.Paragraphs[p];
                    var points = page.Owner.byParagraph[p];
                    var byRun = points.ToLookup(point => Math.Min(point.Run, data.Runs.Count));
                    for (int r = 0; r <= data.Runs.Count; r++)
                    {
                        var run = r < data.Runs.Count ? data.Runs[r] : null;
                        foreach (var point in byRun[r]) output.Append(Marker(point, run));
                        if (run != null) output.Append(run.Text);
                    }
                    output.AppendLine();
                    foreach (var note in points.Where(point => point.Kind == "comment"))
                        output.Append(string.IsNullOrWhiteSpace(note.Author) ? "批注" : note.Author).Append("  ").AppendLine(note.Text);
                }
            }

            private void AppendParagraph(FlowDocument flow, ReviewParagraph data, IEnumerable<ReviewPoint> points)
            {
                var paragraph = new Paragraph { Margin = new Thickness(0, 0, 0, 7), LineHeight = 27 };
                if (data.HeadingLevel > 0)
                {
                    paragraph.FontSize = data.HeadingLevel == 1 ? 21 : 18;
                    paragraph.FontWeight = FontWeights.SemiBold;
                    paragraph.Margin = new Thickness(0, 7, 0, 8);
                }
                if (data.InTable)
                {
                    paragraph.BorderBrush = Line;
                    paragraph.BorderThickness = new Thickness(0, 0, 0, 1);
                    paragraph.Padding = new Thickness(4);
                }
                flow.Blocks.Add(paragraph);
                var byRun = points.ToLookup(point => Math.Min(point.Run, data.Runs.Count));
                for (int index = 0; index <= data.Runs.Count; index++)
                {
                    ReviewRun run = index < data.Runs.Count ? data.Runs[index] : null;
                    Inline body = run == null ? null : TextInline(run);
                    foreach (var point in byRun[index])
                    {
                        string marker = Marker(point, run);
                        if (marker != null)
                        {
                            var sign = new Run(marker) { Foreground = point.Kind == "comment" ? Gold : Blue,
                                FontSize = 13, Background = point.Kind == "comment" ? Comment : Edit };
                            paragraph.Inlines.Add(sign);
                            anchors.Add(point, sign);
                        }
                        else anchors.Add(point, body);
                    }
                    if (body != null) paragraph.Inlines.Add(body);
                }
                foreach (var note in points.Where(point => point.Kind == "comment"))
                {
                    var annotation = new Paragraph { Margin = new Thickness(10, 1, 0, 10), Padding = new Thickness(10, 2, 0, 2),
                        FontSize = 14, LineHeight = 23, BorderThickness = new Thickness(2, 0, 0, 0), BorderBrush = Gold };
                    var label = new Run(string.IsNullOrWhiteSpace(note.Author) ? "批注" : note.Author) {
                        Foreground = Gold, FontWeight = FontWeights.SemiBold };
                    annotation.Inlines.Add(label);
                    annotation.Inlines.Add(new Run("  " + note.Text));
                    notes[note] = label;
                    flow.Blocks.Add(annotation);
                }
            }

            private Inline TextInline(ReviewRun source)
            {
                Inline body = source.Source == null ? (Inline)new Run(source.Text ?? "") : ImageInline(source);
                if (source.Bold) body.FontWeight = FontWeights.Bold;
                if (source.Italic) body.FontStyle = FontStyles.Italic;
                if (source.Subscript || source.Superscript)
                {
                    body.BaselineAlignment = source.Subscript ? BaselineAlignment.Subscript : BaselineAlignment.Superscript;
                    body.FontSize = 12;
                }
                if (source.Commented) body.Background = Comment;
                if (source.Changed)
                {
                    if (!source.Commented) body.Background = Edit;
                    body.Foreground = Blue;
                    body.TextDecorations = TextDecorations.Underline;
                }
                return body;
            }

            private Inline ImageInline(ReviewRun run)
            {
                double width = run.ImageWidth > 0 && run.ImageHeight > 0 ? run.ImageWidth : 260;
                double height = run.ImageWidth > 0 && run.ImageHeight > 0 ? run.ImageHeight : 145;
                double scale = Math.Min(1, Math.Min(440 / width, 280 / height));
                var frame = new Grid { Width = width * scale, Height = height * scale };
                var fallback = new TextBlock { Text = run.Text, Foreground = Muted, VerticalAlignment = VerticalAlignment.Center,
                    HorizontalAlignment = HorizontalAlignment.Center };
                frame.Children.Add(fallback);
                SizeChanged += (s, e) =>
                {
                    if (!e.WidthChanged) return;
                    var actual = Math.Min(width * scale, Math.Max(1, ActualWidth - 55));
                    frame.Width = actual;
                    frame.Height = actual / width * height;
                };
                frame.Loaded += async (s, e) =>
                {
                    if (frame.Children.Count > 1) return;
                    BitmapSource image;
                    try { image = await Page.Owner.LoadImage(run.Source); }
                    catch (Exception) { return; } // Keep the inline text fallback for this image.
                    if (image == null || !frame.IsLoaded || frame.Children.Count > 1) return;
                    fallback.Visibility = Visibility.Hidden;
                    frame.Children.Add(new Image { Source = image, Stretch = Stretch.Uniform });
                };
                return new InlineUIContainer(frame);
            }

            internal void Highlight(ReviewPoint point)
            {
                if (marked != null)
                {
                    marked.Background = backgroundBefore;
                    marked.Foreground = foregroundBefore;
                    marked = null;
                }
                if (markedNote != null) { markedNote.Background = null; markedNote = null; }
                Inline target;
                if (point == null || !anchors.TryGetValue(point, out target)) return;
                marked = target;
                backgroundBefore = target.Background;
                foregroundBefore = target.Foreground;
                target.Background = Active;
                target.Foreground = Brushes.White;
                if (notes.TryGetValue(point, out markedNote)) markedNote.Background = Comment;
            }

            internal void Reveal(ReviewPoint point)
            {
                Highlight(point);
                if (marked == null) return;
                var rect = marked.ContentStart.GetCharacterRect(LogicalDirection.Forward);
                if (!rect.IsEmpty) BringIntoView(new Rect(0, Math.Max(0, rect.Y - 55), 1, Math.Max(95, rect.Height + 65)));
            }
        }
    }
}
