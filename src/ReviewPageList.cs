using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class ReviewPage
    {
        internal const int Size = 24;
        internal readonly ReviewManuscript Book;
        internal readonly int Start, End, FirstPoint;
        internal readonly ReviewRanges Incoming;
        internal ReviewPageView View;

        internal ReviewPage(ReviewManuscript book, int start, int firstPoint, ReviewRanges incoming)
        {
            Book = book;
            Start = start;
            End = Math.Min(start + Size, book.Paragraphs.Count);
            FirstPoint = firstPoint;
            Incoming = incoming;
        }
    }

    internal sealed class ReviewPageList : ListBox
    {
        private const int PageCacheLimit = 8;
        [ThreadStatic] private static ControlTemplate pageTemplate;

        private readonly HashSet<ReviewPageView> visible = new HashSet<ReviewPageView>();
        private readonly Dictionary<ReviewPage, ReviewPageView> pageCache = new Dictionary<ReviewPage, ReviewPageView>();
        private readonly LinkedList<ReviewPage> pageCacheOrder = new LinkedList<ReviewPage>();
        private readonly List<ReviewPage> pages = new List<ReviewPage>();
        private readonly List<ReviewPage> deferred = new List<ReviewPage>();
        private readonly ReviewImageLoader images;
        private readonly DispatcherTimer dragScroll;
        private ScrollViewer scroll;
        private SelectionEnd anchor, focus;
        private bool dragging, across, selecting, moved;
        private Point pressed;
        private ReviewPoint current;
        private ReviewPage firstTarget;

        internal event Action<List<ReviewPoint>> PointsClicked;

        private sealed class SelectionEnd
        {
            internal ReviewPage Page;
            internal int Offset;
        }

        internal ReviewPageList(ReviewManuscript book) : this(book, new ReviewImageLoader()) { }

        internal ReviewPageList(ReviewManuscript book, ReviewImageLoader images)
        {
            this.images = images ?? new ReviewImageLoader();
            current = book.Points.Count == 0 ? null : book.Points[0];
            int first = 0;
            var ranges = new ReviewRanges();
            for (int start = 0; start < book.Paragraphs.Count; start += ReviewPage.Size)
            {
                while (first < book.Points.Count && book.Points[first].Paragraph < start)
                    ranges.Include(book.Points[first++]);
                pages.Add(new ReviewPage(book, start, first, ranges));
            }
            if (current != null)
            {
                if (current.Paragraph >= 2 * ReviewPage.Size)
                    firstTarget = pages[current.Paragraph / ReviewPage.Size];
                Loaded += OpenAtFirstPoint;
            }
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
            LostMouseCapture += (s, e) => StopDrag();
            Unloaded += (s, e) => StopDrag();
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

        protected override AutomationPeer OnCreateAutomationPeer() { return null; }

        private void OpenAtFirstPoint(object sender, RoutedEventArgs e)
        {
            Loaded -= OpenAtFirstPoint;
            if (current != null) Reveal(current);
        }

        internal void Highlight(ReviewPoint point)
        {
            if (current == point) return;
            current = point;
            foreach (var view in visible) view.Highlight(point);
        }

        internal bool TryRevealLoaded(ReviewPoint point)
        {
            if (!IsLoaded || point == null || firstTarget != null) return false;
            var page = pages[point.Paragraph / ReviewPage.Size];
            if (page.View == null || !page.View.IsArrangeValid) return false;
            page.View.Reveal(point);
            Highlight(point);
            return true;
        }

        internal void Reveal(ReviewPoint point)
        {
            if (point == null)
            {
                Highlight(null);
                return;
            }
            if (TryRevealLoaded(point)) return;
            Highlight(point);
            var page = pages[point.Paragraph / ReviewPage.Size];
            if (!IsLoaded) return;
            firstTarget = null;
            if (page.View == null)
            {
                ScrollIntoView(page);
                UpdateLayout();
            }
            else if (!page.View.IsArrangeValid) UpdateLayout();
            foreach (var pending in deferred)
            {
                var item = ItemContainerGenerator.ContainerFromItem(pending) as ListBoxItem;
                if (item != null && pending.View == null) Realize(item, pending);
            }
            deferred.Clear();
            if (page.View != null) page.View.Reveal(point);
            else Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
            {
                if (IsLoaded && current == point && page.View != null) page.View.Reveal(point);
            }));
        }

        internal void Release()
        {
            StopDrag();
            pageCache.Clear();
            pageCacheOrder.Clear();
            foreach (var view in visible) view.Page.View = null;
            visible.Clear();
            deferred.Clear();
            ItemsSource = null;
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
            if (pageTemplate == null)
            {
                var presenter = new FrameworkElementFactory(typeof(ContentPresenter));
                presenter.SetBinding(ContentPresenter.ContentProperty, new Binding("Content") {
                    RelativeSource = new RelativeSource(RelativeSourceMode.TemplatedParent)
                });
                pageTemplate = new ControlTemplate(typeof(ListBoxItem)) { VisualTree = presenter };
            }
            return new ListBoxItem { Focusable = false, HorizontalContentAlignment = HorizontalAlignment.Stretch, Template = pageTemplate };
        }

        protected override void PrepareContainerForItemOverride(DependencyObject element, object item)
        {
            base.PrepareContainerForItemOverride(element, item);
            var page = (ReviewPage)item;
            if (firstTarget != null && page.End < firstTarget.Start)
            {
                ((ListBoxItem)element).Content = new Border { Height = ReviewPage.Size * 34 };
                deferred.Add(page);
                return;
            }
            Realize((ListBoxItem)element, page);
        }

        private void StoreCachedView(ReviewPage page, ReviewPageView view)
        {
            if (pageCache.ContainsKey(page))
            {
                pageCacheOrder.Remove(page);
                pageCache[page] = view;
            }
            else
            {
                pageCache.Add(page, view);
            }
            pageCacheOrder.AddLast(page);
            while (pageCacheOrder.Count > PageCacheLimit)
            {
                var oldest = pageCacheOrder.First.Value;
                pageCacheOrder.RemoveFirst();
                pageCache.Remove(oldest);
            }
        }

        private ReviewPageView TakeCachedView(ReviewPage page)
        {
            ReviewPageView cached;
            if (!pageCache.TryGetValue(page, out cached)) return null;
            pageCache.Remove(page);
            pageCacheOrder.Remove(page);
            if (cached.Parent == null && VisualTreeHelper.GetParent(cached) == null) return cached;
            return null;
        }

        private void Realize(ListBoxItem item, ReviewPage page)
        {
            var view = TakeCachedView(page) ?? new ReviewPageView(page, images, ActualHeight);
            page.View = view;
            item.Content = view;
            view.Highlight(current);
            visible.Add(view);
            if (across) SelectIn(view);
        }

        protected override void ClearContainerForItemOverride(DependencyObject element, object item)
        {
            var page = (ReviewPage)item;
            var view = page.View;
            var container = element as ListBoxItem;
            if (container != null) container.Content = null;
            if (view != null)
            {
                if (!view.Selection.IsEmpty) view.Selection.Select(view.Document.ContentStart, view.Document.ContentStart);
                visible.Remove(view);
                page.View = null;
                StoreCachedView(page, view);
            }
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
            var cursor = e.GetPosition(this);
            if (ScrollHost != null && cursor.X > ActualWidth - SystemParameters.VerticalScrollBarWidth
                && ScrollHost.ComputedVerticalScrollBarVisibility == Visibility.Visible) return;
            foreach (var view in visible)
                if (!view.Selection.IsEmpty) view.Selection.Select(view.Selection.Start, view.Selection.Start);
            across = false;
            pressed = cursor;
            moved = false;
            anchor = null;
            focus = null;
            dragging = e.ClickCount == 1;
        }

        private void ExtendSelection(object sender, MouseEventArgs e)
        {
            if (!dragging || e.LeftButton != MouseButtonState.Pressed) return;
            var cursor = e.GetPosition(this);
            if (!moved)
            {
                if (!OutsideClick(cursor)) return;
                moved = true;
                anchor = Hit(pressed);
                focus = anchor;
                if (anchor == null) { StopDrag(); return; }
                dragScroll.Start();
            }
            Extend(cursor);
            if (across) e.Handled = true;
        }

        private void Extend(Point cursor)
        {
            if (anchor == null) return;
            var hit = Hit(cursor);
            if (hit == null || (!across && hit.Page == anchor.Page)) return;
            if (!across) { across = true; Mouse.Capture(this); }
            focus = hit;
            selecting = true;
            try { foreach (var view in visible) SelectIn(view); }
            finally { selecting = false; }
        }

        private void StopDrag()
        {
            dragging = false;
            dragScroll.Stop();
            if (across && IsMouseCaptured) ReleaseMouseCapture();
        }

        private void DragScroll(object sender, EventArgs args)
        {
            if (Mouse.LeftButton != MouseButtonState.Pressed) { StopDrag(); return; }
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
            var cursor = e.GetPosition(this);
            if (across)
            {
                Extend(cursor);
                e.Handled = true;
            }
            StopDrag();
            if (across || moved || OutsideClick(cursor)) return;
            foreach (var view in visible)
            {
                if (!IsAncestorOf(view)) continue;
                Point inside = TranslatePoint(pressed, view);
                if (inside.Y < 0 || inside.Y >= view.ActualHeight) continue;
                if (view.Selection.IsEmpty) ActivateAt(view, inside);
                return;
            }
        }

        internal void ActivateAt(ReviewPageView view, Point position)
        {
            var handler = PointsClicked;
            if (handler == null || !visible.Contains(view)) return;
            var hits = view.PointsAt(position);
            if (hits != null && hits.Count != 0) handler(hits);
        }

        private bool OutsideClick(Point cursor)
        {
            return Math.Abs(cursor.X - pressed.X) >= SystemParameters.MinimumHorizontalDragDistance
                || Math.Abs(cursor.Y - pressed.Y) >= SystemParameters.MinimumVerticalDragDistance;
        }

        private bool Forwards
        {
            get { return anchor.Page.Start < focus.Page.Start || (anchor.Page == focus.Page && anchor.Offset <= focus.Offset); }
        }

        private void SelectIn(ReviewPageView view)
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
                for (int i = start.Page.Start / ReviewPage.Size; i <= end.Page.Start / ReviewPage.Size; i++)
                {
                    var page = pages[i];
                    if (page == start.Page || page == end.Page)
                    {
                        var doc = (page.View ?? new ReviewPageView(page, images, ActualHeight)).Document;
                        var from = page == start.Page ? doc.ContentStart.GetPositionAtOffset(start.Offset) : doc.ContentStart;
                        var to = page == end.Page ? doc.ContentStart.GetPositionAtOffset(end.Offset) : doc.ContentEnd;
                        output.Append(new TextRange(from ?? doc.ContentStart, to ?? doc.ContentEnd).Text);
                    }
                    else ReviewPageView.AppendText(page, output);
                }
                return output.ToString();
            }
            var focused = Keyboard.FocusedElement as ReviewPageView;
            if (focused != null && IsAncestorOf(focused)) return focused.Selection.Text;
            foreach (var view in visible)
                if (!view.Selection.IsEmpty) return view.Selection.Text;
            return "";
        }
    }

    internal sealed class ReviewPageView : RichTextBox
    {
        [ThreadStatic] private static ControlTemplate viewTemplate;

        internal readonly ReviewPage Page;
        private readonly ReviewImageLoader images;
        private readonly Dictionary<ReviewPoint, Inline> anchors = new Dictionary<ReviewPoint, Inline>();
        private readonly Dictionary<ReviewPoint, Run> notes = new Dictionary<ReviewPoint, Run>();
        private readonly List<Spot> spots = new List<Spot>();
        private readonly List<Spot> activeSpots = new List<Spot>();
        private ReviewPoint highlighted;
        private bool highlightInitialized;
        private Run markedNote;

        private sealed class Spot
        {
            internal Inline Body;
            internal long Position;
            internal ReviewPoint Marker;
            internal Brush Background, Foreground;
            internal bool Selected;
        }

        private static ControlTemplate MinimalTemplate()
        {
            if (viewTemplate == null)
            {
                viewTemplate = (ControlTemplate)XamlReader.Parse(
                    "<ControlTemplate xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation' " +
                    "xmlns:x='http://schemas.microsoft.com/winfx/2006/xaml' TargetType='{x:Type RichTextBox}'>" +
                    "<Border x:Name='PART_ContentHost' Background='{TemplateBinding Background}' Padding='{TemplateBinding Padding}'/>" +
                    "</ControlTemplate>");
            }
            return viewTemplate;
        }

        internal ReviewPageView(ReviewPage page, ReviewImageLoader images, double viewportHeight)
        {
            Page = page;
            this.images = images;
            Template = MinimalTemplate();
            IsReadOnly = true;
            IsDocumentEnabled = true;
            IsInactiveSelectionHighlightEnabled = true;
            IsUndoEnabled = false;
            IsReadOnlyCaretVisible = false;
            InputMethod.SetIsInputMethodEnabled(this, false);
            InputMethod.SetIsInputMethodSuspended(this, true);
            BorderThickness = new Thickness(0);
            Background = Brushes.White;
            Foreground = ReviewPalette.Ink;
            Cursor = Cursors.IBeam;
            MaxWidth = 890;
            HorizontalAlignment = HorizontalAlignment.Stretch;
            Padding = new Thickness(22, page.Start == 0 ? 18 : 0, 22,
                page.End == page.Book.Paragraphs.Count ? Math.Min(180, Math.Max(52, viewportHeight / 4)) : 0);
            VerticalScrollBarVisibility = HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled;
            var flow = new FlowDocument {
                FontFamily = new FontFamily("Microsoft YaHei UI"),
                Foreground = ReviewPalette.Ink,
                FontSize = 16
            };
            int cursor = page.FirstPoint;
            var ranges = page.Incoming;
            for (int p = page.Start; p < page.End; p++)
                AppendParagraph(flow, p, ref cursor, ref ranges);
            Document = flow;
            AutomationProperties.SetName(this, "正文");
        }

        protected override AutomationPeer OnCreateAutomationPeer() { return null; }

        private static string Marker(ReviewPoint point, ReviewRun run)
        {
            if (point.Kind == "delete") return "〔此处有删除〕";
            return run == null || (run.Source == null && string.IsNullOrEmpty(run.Text)) ? "〔" + ReviewEntry.KindName(point.Kind) + "〕" : null;
        }

        internal static void AppendText(ReviewPage page, StringBuilder output)
        {
            var points = page.Book.Points;
            int cursor = page.FirstPoint;
            for (int p = page.Start; p < page.End; p++)
            {
                var data = page.Book.Paragraphs[p];
                int first = cursor;
                for (int r = 0; r <= data.Runs.Count; r++)
                {
                    var run = r < data.Runs.Count ? data.Runs[r] : null;
                    while (cursor < points.Count && points[cursor].Paragraph == p && points[cursor].Run == r)
                        output.Append(Marker(points[cursor++], run));
                    if (run != null) output.Append(run.Text);
                }
                output.AppendLine();
                for (int i = first; i < cursor; i++)
                {
                    var note = points[i];
                    if (note.Kind != "comment") continue;
                    output.Append(string.IsNullOrWhiteSpace(note.Author) ? "批注" : note.Author).Append("  ").AppendLine(note.Text);
                }
            }
        }

        private static Paragraph CreateVisualParagraph(ReviewParagraph data, bool isFirst)
        {
            var paragraph = new Paragraph { Margin = new Thickness(0, 0, 0, 7), LineHeight = 27 };
            if (data.HeadingLevel > 0)
            {
                paragraph.FontSize = data.HeadingLevel == 1 ? 21 : 18;
                paragraph.FontWeight = FontWeights.SemiBold;
                paragraph.Margin = new Thickness(0, isFirst ? 7 : 0, 0, 8);
            }
            if (data.InTable)
            {
                paragraph.BorderBrush = ReviewPalette.Line;
                paragraph.BorderThickness = new Thickness(0, 0, 0, 1);
                paragraph.Padding = new Thickness(4, isFirst ? 4 : 0, 4, 4);
            }
            return paragraph;
        }

        private void AppendParagraph(FlowDocument flow, int p, ref int cursor, ref ReviewRanges ranges)
        {
            var data = Page.Book.Paragraphs[p];
            var points = Page.Book.Points;
            int first = cursor;
            bool allowSplit = data.Runs.Count > 64;
            var paragraph = CreateVisualParagraph(data, true);
            flow.Blocks.Add(paragraph);
            for (int index = 0; index <= data.Runs.Count; index++)
            {
                ReviewRun run = index < data.Runs.Count ? data.Runs[index] : null;
                Inline body = run == null ? null : TextInline(run);
                long position = ReviewRanges.Position(p, index);
                bool anchoredToBody = false;
                while (cursor < points.Count && points[cursor].Paragraph == p && points[cursor].Run == index)
                {
                    var point = points[cursor++];
                    ranges.Include(point);
                    string marker = Marker(point, run);
                    if (marker != null)
                    {
                        var sign = new Run(marker) {
                            Foreground = point.Kind == "comment" ? ReviewPalette.Gold : ReviewPalette.Blue,
                            FontSize = 13,
                            Background = point.Kind == "comment" ? ReviewPalette.Comment : ReviewPalette.Edit
                        };
                        anchors.Add(point, sign);
                        Track(sign, position, point, point.Kind != "comment");
                        paragraph.Inlines.Add(sign);
                    }
                    else
                    {
                        anchors.Add(point, body);
                        anchoredToBody = true;
                    }
                }
                if (body == null) continue;
                if (allowSplit && !anchoredToBody && run.Text == "\n" && paragraph.Inlines.Count >= 48)
                {
                    var margin = paragraph.Margin;
                    paragraph.Margin = new Thickness(margin.Left, margin.Top, margin.Right, 0);
                    if (data.InTable)
                    {
                        paragraph.BorderThickness = new Thickness(0);
                        var pad = paragraph.Padding;
                        paragraph.Padding = new Thickness(pad.Left, pad.Top, pad.Right, 0);
                    }
                    paragraph = CreateVisualParagraph(data, false);
                    flow.Blocks.Add(paragraph);
                    continue;
                }
                bool edited = ranges.Edited(position), commented = ranges.Commented(position);
                if (edited || commented)
                {
                    body.Background = commented ? ReviewPalette.Comment : ReviewPalette.Edit;
                    body.Foreground = edited ? ReviewPalette.Blue : ReviewPalette.Ink;
                    if (edited) body.TextDecorations = TextDecorations.Underline;
                    Track(body, position, null, edited);
                }
                paragraph.Inlines.Add(body);
            }
            for (int i = first; i < cursor; i++)
            {
                var note = points[i];
                if (note.Kind != "comment") continue;
                var annotation = new Paragraph {
                    Margin = new Thickness(10, 1, 0, 10), Padding = new Thickness(10, 2, 0, 2),
                    FontSize = 14, LineHeight = 23, BorderThickness = new Thickness(2, 0, 0, 0), BorderBrush = ReviewPalette.Gold
                };
                var label = new Run(string.IsNullOrWhiteSpace(note.Author) ? "批注" : note.Author) {
                    Foreground = ReviewPalette.Gold, FontWeight = FontWeights.SemiBold, Tag = note
                };
                annotation.Inlines.Add(label);
                annotation.Inlines.Add(new Run("  " + note.Text) { Tag = note });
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
            return body;
        }

        private Inline ImageInline(ReviewRun run)
        {
            double width = run.ImageWidth > 0 && run.ImageHeight > 0 ? run.ImageWidth : 260;
            double height = run.ImageWidth > 0 && run.ImageHeight > 0 ? run.ImageHeight : 145;
            double scale = Math.Min(1, Math.Min(440 / width, 280 / height));
            var frame = new Grid { Width = width * scale, Height = height * scale };
            var fallback = new TextBlock {
                Text = run.Text, Foreground = ReviewPalette.Muted,
                VerticalAlignment = VerticalAlignment.Center, HorizontalAlignment = HorizontalAlignment.Center
            };
            frame.Children.Add(fallback);
            SizeChanged += (s, e) =>
            {
                if (!e.WidthChanged) return;
                var actual = Math.Min(width * scale, Math.Max(1, ActualWidth - 55));
                frame.Width = actual;
                frame.Height = actual / width * height;
            };
            Action cancel = null;
            frame.Loaded += (s, e) =>
            {
                if (cancel != null || frame.Children.Count > 1) return;
                cancel = images.Subscribe(run.Source, image =>
                {
                    if (!frame.IsLoaded || frame.Children.Count > 1) return;
                    fallback.Visibility = Visibility.Hidden;
                    frame.Children.Add(new Image { Source = image, Stretch = Stretch.Uniform });
                });
            };
            frame.Unloaded += (s, e) => { if (cancel != null) cancel(); cancel = null; };
            return new InlineUIContainer(frame);
        }

        private void Track(Inline body, long position, ReviewPoint marker, bool showHover)
        {
            var spot = new Spot {
                Body = body, Position = position, Marker = marker,
                Background = body.Background, Foreground = body.Foreground
            };
            body.Tag = spot;
            spots.Add(spot);
            if (!showHover) return;
            body.ToolTip = "";
            body.ToolTipOpening += ShowHover;
        }

        private void ShowHover(object sender, ToolTipEventArgs e)
        {
            var text = new StringBuilder();
            foreach (var point in PointsFor((Inline)sender))
            {
                if (point.Kind == "comment") continue;
                string value = ReviewText.Hover(Page.Book, point);
                if (string.IsNullOrWhiteSpace(value)) continue;
                if (text.Length > 0) text.AppendLine().AppendLine();
                text.Append(value);
            }
            if (text.Length == 0) e.Handled = true;
            else ((Inline)sender).ToolTip = new TextBlock {
                Text = text.ToString(), MaxWidth = 470, MaxHeight = 330,
                TextWrapping = TextWrapping.Wrap, TextTrimming = TextTrimming.CharacterEllipsis
            };
        }

        internal List<ReviewPoint> PointsAt(Point position)
        {
            var caret = GetPositionFromPoint(position, false);
            if (caret == null) return null;
            var body = caret.Parent as Inline ?? caret.GetAdjacentElement(caret.LogicalDirection) as Inline;
            return body == null ? null : PointsFor(body);
        }

        private List<ReviewPoint> PointsFor(Inline body)
        {
            var note = body.Tag as ReviewPoint;
            if (note != null) return new List<ReviewPoint> { note };
            var spot = body.Tag as Spot;
            return spot == null ? null : ReviewRanges.Hits(Page, spot.Position, spot.Marker != null);
        }

        internal void Highlight(ReviewPoint point)
        {
            if (highlightInitialized && ReferenceEquals(highlighted, point)) return;
            highlightInitialized = true;
            highlighted = point;
            for (int i = 0; i < activeSpots.Count; i++)
            {
                var prev = activeSpots[i];
                prev.Selected = false;
                prev.Body.Background = prev.Background;
                prev.Body.Foreground = prev.Foreground;
            }
            activeSpots.Clear();
            if (markedNote != null) { markedNote.Background = null; markedNote = null; }
            if (point == null) return;
            if (notes.TryGetValue(point, out markedNote)) markedNote.Background = ReviewPalette.Comment;
            int endParagraph = point.EndParagraph >= point.Paragraph ? point.EndParagraph : point.Paragraph;
            if (point.Paragraph >= Page.End || endParagraph < Page.Start) return;
            for (int i = 0; i < spots.Count; i++)
            {
                var spot = spots[i];
                bool selected = spot.Marker != null ? spot.Marker == point
                    : ReviewRanges.Contains(point, spot.Position);
                if (!selected) continue;
                spot.Selected = true;
                spot.Body.Background = ReviewPalette.Active;
                spot.Body.Foreground = Brushes.White;
                activeSpots.Add(spot);
            }
        }

        internal void Reveal(ReviewPoint point)
        {
            Inline marked;
            if (!anchors.TryGetValue(point, out marked)) return;
            var rect = marked.ContentStart.GetCharacterRect(LogicalDirection.Forward);
            if (!rect.IsEmpty) BringIntoView(new Rect(0, Math.Max(0, rect.Y - 55), 1, Math.Max(95, rect.Height + 65)));
        }
    }

    internal sealed class ReviewImageLoader
    {
        private const int WorkerLimit = 2;
        private const int MaxStrongCount = 96;
        private const long MaxStrongBytes = 48L * 1024 * 1024;
        private readonly Dictionary<ReviewImage, LinkedListNode<StrongEntry>> strongCache =
            new Dictionary<ReviewImage, LinkedListNode<StrongEntry>>();
        private readonly LinkedList<StrongEntry> strongOrder = new LinkedList<StrongEntry>();
        private readonly Dictionary<ReviewImage, WeakReference> weakCache = new Dictionary<ReviewImage, WeakReference>();
        private readonly Dictionary<ReviewImage, Request> requests = new Dictionary<ReviewImage, Request>();
        private readonly LinkedList<Request> queue = new LinkedList<Request>();
        private long strongBytes;
        private int workers;

        private sealed class StrongEntry
        {
            internal ReviewImage Source;
            internal BitmapSource Image;
            internal long Bytes;
        }

        private sealed class Request
        {
            internal ReviewImage Source;
            internal LinkedListNode<Request> Node;
            internal Action<BitmapSource> Ready;
        }

        private void PromoteStrong(ReviewImage source, BitmapSource image)
        {
            LinkedListNode<StrongEntry> existing;
            if (strongCache.TryGetValue(source, out existing))
            {
                strongOrder.Remove(existing);
                strongOrder.AddLast(existing);
                return;
            }
            long bytes = (long)Math.Max(1, image.PixelWidth) * Math.Max(1, image.PixelHeight) * 4L;
            var entry = new StrongEntry { Source = source, Image = image, Bytes = bytes };
            var node = strongOrder.AddLast(entry);
            strongCache.Add(source, node);
            strongBytes += bytes;
            while ((strongOrder.Count > MaxStrongCount || strongBytes > MaxStrongBytes) && strongOrder.Count > 1)
            {
                var oldest = strongOrder.First;
                strongOrder.RemoveFirst();
                strongCache.Remove(oldest.Value.Source);
                strongBytes -= oldest.Value.Bytes;
                weakCache[oldest.Value.Source] = new WeakReference(oldest.Value.Image);
            }
        }

        internal void Clear()
        {
            foreach (var request in requests.Values)
            {
                request.Ready = null;
                request.Node = null;
            }
            requests.Clear();
            queue.Clear();
            strongCache.Clear();
            strongOrder.Clear();
            weakCache.Clear();
            strongBytes = 0;
        }

        internal Action Subscribe(ReviewImage source, Action<BitmapSource> ready)
        {
            LinkedListNode<StrongEntry> strongNode;
            if (strongCache.TryGetValue(source, out strongNode))
            {
                strongOrder.Remove(strongNode);
                strongOrder.AddLast(strongNode);
                ready(strongNode.Value.Image);
                return null;
            }
            WeakReference reference;
            if (weakCache.TryGetValue(source, out reference))
            {
                var image = reference.Target as BitmapSource;
                if (image != null)
                {
                    weakCache.Remove(source);
                    PromoteStrong(source, image);
                    ready(image);
                    return null;
                }
                weakCache.Remove(source);
            }
            Request request;
            if (!requests.TryGetValue(source, out request))
            {
                request = new Request { Source = source };
                requests.Add(source, request);
                request.Node = queue.AddLast(request);
            }
            request.Ready += ready;
            if (workers < WorkerLimit && queue.Count > 0) ProcessQueue();
            return () =>
            {
                request.Ready -= ready;
                if (request.Ready != null || request.Node == null) return;
                queue.Remove(request.Node);
                request.Node = null;
                requests.Remove(source);
            };
        }

        private async void ProcessQueue()
        {
            workers++;
            try
            {
                while (queue.Count > 0)
                {
                    var request = queue.First.Value;
                    queue.RemoveFirst();
                    request.Node = null;
                    var source = request.Source;
                    BitmapSource image = null;
                    try { image = await Task.Run(() => ReviewBitmap.Decode(source.Read())); }
                    catch { }
                    requests.Remove(source);
                    var ready = request.Ready;
                    request.Ready = null;
                    if (image == null || ready == null) continue;
                    weakCache.Remove(source);
                    PromoteStrong(source, image);
                    ready(image);
                }
            }
            finally { workers--; }
        }
    }

    internal static class ReviewBitmap
    {
        private static bool IsMetafile(byte[] data)
        {
            if (data.Length < 18) return false;
            if (BitConverter.ToUInt32(data, 0) == 0x9ac6cdd7) return true; // Placeable WMF
            if ((data[0] == 1 || data[0] == 2) && data[1] == 0 && BitConverter.ToUInt16(data, 2) == 9) return true; // Standard WMF
            return data.Length >= 44 && BitConverter.ToUInt32(data, 0) == 1 && BitConverter.ToUInt32(data, 40) == 0x464d4520; // EMF
        }

        internal static BitmapSource Decode(byte[] bytes)
        {
            if (bytes == null || bytes.Length == 0) return null;
            using (var stream = new MemoryStream(bytes, false))
            {
                if (IsMetafile(bytes)) return DecodeMetafile(stream);
                return DecodeRaster(stream);
            }
        }

        // Render EMF/WMF directly to a 32-bit PArgb bitmap and copy pixels into a frozen WPF BitmapSource.
        private static BitmapSource DecodeMetafile(Stream stream)
        {
            using (var source = new System.Drawing.Imaging.Metafile(stream))
            {
                double scale = Math.Min(2.0, Math.Min(1000.0 / Math.Max(1, source.Width), 1000.0 / Math.Max(1, source.Height)));
                int width = Math.Max(1, (int)(source.Width * scale));
                int height = Math.Max(1, (int)(source.Height * scale));
                using (var bitmap = new System.Drawing.Bitmap(width, height, System.Drawing.Imaging.PixelFormat.Format32bppPArgb))
                {
                    using (var graphics = System.Drawing.Graphics.FromImage(bitmap))
                    {
                        graphics.Clear(System.Drawing.Color.White);
                        graphics.DrawImage(source, 0, 0, width, height);
                    }
                    var rect = new System.Drawing.Rectangle(0, 0, width, height);
                    var bits = bitmap.LockBits(rect, System.Drawing.Imaging.ImageLockMode.ReadOnly,
                        System.Drawing.Imaging.PixelFormat.Format32bppPArgb);
                    try
                    {
                        var image = BitmapSource.Create(width, height, 96, 96, PixelFormats.Pbgra32, null,
                            bits.Scan0, bits.Stride * height, bits.Stride);
                        image.Freeze();
                        return image;
                    }
                    finally { bitmap.UnlockBits(bits); }
                }
            }
        }

        private static BitmapSource DecodeRaster(Stream stream)
        {
            var header = BitmapDecoder.Create(stream, BitmapCreateOptions.DelayCreation, BitmapCacheOption.None);
            var frame = header.Frames[0];
            int width = frame.PixelWidth;
            int height = frame.PixelHeight;
            stream.Position = 0;
            var bitmap = new BitmapImage();
            bitmap.BeginInit();
            bitmap.CacheOption = BitmapCacheOption.OnLoad;
            if (width >= height && width > 1000) bitmap.DecodePixelWidth = 1000;
            else if (height > 1000) bitmap.DecodePixelHeight = 1000;
            bitmap.StreamSource = stream;
            bitmap.EndInit();
            bitmap.Freeze();
            return bitmap;
        }
    }
}
