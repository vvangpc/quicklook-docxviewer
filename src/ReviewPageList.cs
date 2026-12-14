using System;
using System.Collections.Generic;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // Each page keeps the first index into the sorted review points, even when its view is recycled.
    internal sealed class ReviewPage
    {
        internal const int Size = 12;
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
        private readonly HashSet<ReviewPageView> visible = new HashSet<ReviewPageView>();
        private readonly DispatcherTimer dragScroll;
        private ScrollViewer scroll;
        private SelectionEnd anchor, focus;
        private bool dragging, across, selecting;
        private Point pressed;
        private bool moved;
        internal event Action<List<ReviewPoint>> PointsClicked;

        private sealed class SelectionEnd
        {
            internal ReviewPage Page;
            internal int Offset;
        }

        private readonly List<ReviewPage> pages = new List<ReviewPage>();
        private readonly ReviewImageLoader images = new ReviewImageLoader();
        private ReviewPoint current;
        private ReviewPage firstTarget;
        private readonly List<ReviewPage> deferred = new List<ReviewPage>();

        internal ReviewPageList(ReviewManuscript book)
        {
            // ReviewReader delivers points in paragraph and run order.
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

        internal void Reveal(ReviewPoint point)
        {
            Highlight(point);
            var page = pages[point.Paragraph / ReviewPage.Size];
            // Until the list has a viewport its Loaded handler owns the initial jump.
            if (!IsLoaded) return;
            firstTarget = null;
            if (page.View == null)
            {
                ScrollIntoView(page);
                // Commit the scroll before deciding which provisional pages survived.
                UpdateLayout();
            }
            else if (!page.View.IsArrangeValid) UpdateLayout();
            // A very tall viewport can keep an initial placeholder in the cache.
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

        [ThreadStatic] private static ControlTemplate pageTemplate;

        protected override DependencyObject GetContainerForItemOverride()
        {
            if (pageTemplate == null)
            {
                var presenter = new FrameworkElementFactory(typeof(ContentPresenter));
                presenter.SetBinding(ContentPresenter.ContentProperty, new Binding("Content") {
                    RelativeSource = new RelativeSource(RelativeSourceMode.TemplatedParent) });
                pageTemplate = new ControlTemplate(typeof(ListBoxItem)) { VisualTree = presenter };
            }
            return new ListBoxItem { Focusable = false, HorizontalContentAlignment = HorizontalAlignment.Stretch,
                Template = pageTemplate };
        }

        protected override void PrepareContainerForItemOverride(DependencyObject element, object item)
        {
            base.PrepareContainerForItemOverride(element, item);
            var page = (ReviewPage)item;
            // WPF measures from zero before it accepts ScrollIntoView. Estimate the
            // discarded leading pages without building text or asking for images.
            if (firstTarget != null && page.End < firstTarget.Start)
            {
                ((ListBoxItem)element).Content = new Border { Height = ReviewPage.Size * 34 };
                deferred.Add(page);
                return;
            }
            Realize((ListBoxItem)element, page);
        }

        private void Realize(ListBoxItem item, ReviewPage page)
        {
            page.View = new ReviewPageView(page, images, ActualHeight);
            item.Content = page.View;
            if (current != null) page.View.Highlight(current);
            visible.Add(page.View);
            if (across) SelectIn(page.View);
        }

        protected override void ClearContainerForItemOverride(DependencyObject element, object item)
        {
            var page = (ReviewPage)item;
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
            pressed = cursor;
            moved = false;
            anchor = Hit(cursor);
            focus = anchor;
            dragging = anchor != null && e.ClickCount == 1;
            if (dragging) dragScroll.Start();
        }

        private void ExtendSelection(object sender, MouseEventArgs e)
        {
            if (!dragging || e.LeftButton != MouseButtonState.Pressed) return;
            var cursor = e.GetPosition(this);
            if (OutsideClick(cursor)) moved = true;
            Extend(cursor);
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
            var view = anchor.Page.View;
            if (across || moved || OutsideClick(cursor) || view == null || !view.Selection.IsEmpty) return;
            ActivateAt(view, TranslatePoint(pressed, view));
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

        private bool Forwards { get { return anchor.Page.Start < focus.Page.Start
            || (anchor.Page == focus.Page && anchor.Offset <= focus.Offset); } }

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
}
