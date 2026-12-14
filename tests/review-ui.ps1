# Compile the internal WPF types into an isolated STA test process, without installing the plugin.
$ErrorActionPreference = 'Stop'
$tmp = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('review-ui-'+[guid]::NewGuid().ToString('N')))).FullName
try {
    $source = Join-Path $tmp 'Check.cs'
    $exe = Join-Path $tmp 'Check.exe'
    @'
using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Threading;
using QuickLook.Plugin.PatentDocxViewer;

class Check
{
    static void Assert(bool ok, string name)
    {
        if (!ok) throw new Exception(name);
        Console.WriteLine("PASS " + name);
    }

    static void Layout(FrameworkElement list)
    {
        var size = new Size(700, 520);
        list.Measure(size);
        list.Arrange(new Rect(size));
        list.UpdateLayout();
        Dispatcher.CurrentDispatcher.Invoke(DispatcherPriority.ApplicationIdle, new Action(() => {}));
    }

    static ListBox FindList(DependencyObject parent, string id)
    {
        var list = parent as ListBox;
        if (list != null && System.Windows.Automation.AutomationProperties.GetAutomationId(list) == id)
            return list;
        foreach (var child in LogicalTreeHelper.GetChildren(parent).OfType<DependencyObject>())
        {
            var found = FindList(child, id);
            if (found != null) return found;
        }
        return null;
    }

    static void Startup()
    {
        using (var sample = ReviewWarmup.ReadSample(CancellationToken.None))
        {
            Assert(sample.Media == null && sample.Paragraphs.Count == 1 &&
                sample.Points.Count == 2 && sample.Points[0].CommentText == "D" &&
                sample.Points[1].Kind == "replace" && sample.Points[1].Before == "B",
                "in-memory warmup exercises matching, comments and replacements");
        }
        bool cancelled = false;
        try { using (ReviewWarmup.ReadSample(new CancellationToken(true))) { } }
        catch (OperationCanceledException) { cancelled = true; }
        Assert(cancelled, "cancel warmup before allocating a sample");

        var dispatcher = Dispatcher.CurrentDispatcher;
        int idle = 0;
        DispatcherHookEventHandler posted = (s,e) => {
            if (e.Operation.Priority == DispatcherPriority.ApplicationIdle) idle++;
        };
        dispatcher.Hooks.OperationPosted += posted;
        try
        {
            var preempted = new ReviewWarmup();
            preempted.Cancel();
            preempted.Schedule(dispatcher);
            Assert(idle == 0, "a prior real preview suppresses startup work");
            var pending = new ReviewWarmup();
            pending.Schedule(dispatcher);
            pending.Schedule(dispatcher);
            Assert(idle == 1, "multiple plugin instances request a single idle operation");
            pending.Cancel();
        }
        finally { dispatcher.Hooks.OperationPosted -= posted; }
        dispatcher.Invoke(DispatcherPriority.SystemIdle, new Action(() => {}));
        ReviewTransition.SkipOpening(null);
        var unrelated = new Window();
        ReviewTransition.SkipOpening(unrelated);
        Assert(new WindowInteropHelper(unrelated).Handle == IntPtr.Zero, "never create handles for other windows");
        unrelated.Close();
    }

    static void Pages(HwndSource host)
    {
        var book = new ReviewManuscript();
        for (int i = 0; i < 3304; i++)
        {
            var paragraph = new ReviewParagraph();
            paragraph.Runs.Add(new ReviewRun { Text = "line " + i });
            book.Paragraphs.Add(paragraph);
        }
        book.Points.Add(new ReviewPoint { Paragraph = 12, Run = 0, Kind = "delete" });
        book.Points.Add(new ReviewPoint { Paragraph = 12, Run = 0, Kind = "comment", Author = "A", Text = "first" });
        book.Points.Add(new ReviewPoint { Paragraph = 12, Run = 0, Kind = "comment", Author = "B", Text = "second" });
        book.Points.Add(new ReviewPoint { Paragraph = 3303, Run = 0, Kind = "insert" });
        var list = new ReviewPageList(book);
        host.RootVisual = list;
        Layout(list);
        var pages = list.Items.Cast<ReviewPage>().ToArray();
        Assert(pages.Length == 276 && pages[0].View != null && pages.Count(p => p.View != null) < 10, "virtualized 3304 paragraphs");
        var output = new StringBuilder();
        ReviewPageView.AppendText(pages[1], output);
        Assert(output.ToString().StartsWith("〔此处有删除〕line 12\r\nA  first\r\nB  second\r\nline 13"), "clipboard order with shared anchor");
        list.Reveal(book.Points.Last());
        Layout(list);
        Assert(pages.Last().View != null && pages[0].View == null, "navigate to last page and recycle first");
        list.Reveal(book.Points[1]);
        Layout(list);
        var view = pages[1].View;
        var paragraph12 = (Paragraph)view.Document.Blocks.FirstBlock;
        Assert(paragraph12.Inlines.LastInline.Background == ReviewPalette.Active, "restore active anchor");
        view.Selection.Select(view.Document.ContentStart, view.Document.ContentEnd);
        Assert(list.SelectedText() == output.ToString(), "rendered text matches offscreen copy");
        list.Reveal(book.Points[0]);
        Assert(paragraph12.Inlines.FirstInline.Background == ReviewPalette.Active &&
            paragraph12.Inlines.LastInline.Background != ReviewPalette.Active, "same-page highlight switch");

        var pane = new ReviewPane(book);
        host.RootVisual = pane;
        Layout(pane);
        var body = FindList(pane, "ReviewBody");
        var sidebar = FindList(pane, "ReviewSidebar");
        sidebar.SelectedIndex = book.Points.Count - 1;
        Layout(pane);
        Assert(((ReviewPage)body.Items[pages.Length - 1]).View != null, "sidebar jumps to last page");
        pane.Previous();
        Layout(pane);
        Assert(sidebar.SelectedIndex == 2 && ((ReviewPage)body.Items[1]).View != null, "previous synchronizes sidebar");
        pane.Next();
        Layout(pane);
        Assert(sidebar.SelectedIndex == 3, "next synchronizes sidebar");
    }

    static Point Inside(Inline run, int offset)
    {
        var start = run.ContentStart.GetPositionAtOffset(offset);
        var a = start.GetCharacterRect(LogicalDirection.Forward);
        var b = start.GetPositionAtOffset(1).GetCharacterRect(LogicalDirection.Backward);
        return new Point(a.Left * 0.75 + b.Left * 0.25, a.Top + a.Height / 2);
    }

    static string OpenTip(ReviewPageView view, Inline inline)
    {
        var target = (Inline)view.InputHitTest(Inside(inline, 1));
        var opening = (ToolTipEventArgs)Activator.CreateInstance(typeof(ToolTipEventArgs),
            BindingFlags.NonPublic | BindingFlags.Instance, null, new object[] { true }, null);
        target.RaiseEvent(opening);
        return ((TextBlock)target.ToolTip).Text;
    }

    static void Ranges(HwndSource host)
    {
        var book = new ReviewManuscript();
        for (int i = 0; i < 3304; i++)
        {
            var paragraph = new ReviewParagraph();
            paragraph.Runs.Add(new ReviewRun { Text = "ABC", Changed = true, Commented = true });
            paragraph.Runs.Add(new ReviewRun { Text = "def" });
            paragraph.Runs.Add(new ReviewRun { Text = "xyz" });
            book.Paragraphs.Add(paragraph);
        }
        var comment = new ReviewPoint { Kind = "comment", Paragraph = 0, Run = 1,
            EndParagraph = 3303, EndRun = 2, Text = "comment" };
        var edit = new ReviewPoint { Kind = "replace", Paragraph = 3303, Run = 0,
            EndParagraph = 3303, EndRun = 2, Before = "old" };
        var deletion = new ReviewPoint { Kind = "delete", Paragraph = 3303, Run = 0, Before = "removed" };
        var note = new ReviewPoint { Kind = "comment", Paragraph = 3303, Run = 0, Text = "note" };
        book.Points.AddRange(new[] { comment, edit, deletion, note });
        var list = new ReviewPageList(book);
        host.RootVisual = list;
        Layout(list);
        var first = ((ReviewPage)list.Items[0]).View;
        var clean = ((Paragraph)first.Document.Blocks.FirstBlock).Inlines.FirstInline;
        Assert(clean.Background == null && clean.TextDecorations.Count == 0 && clean.ToolTip == null,
            "filtered run flags cannot leak highlights");
        list.Reveal(edit);
        Layout(list);
        var view = ((ReviewPage)list.Items[list.Items.Count - 1]).View;
        var paragraphEnd = (Paragraph)view.Document.Blocks.LastBlock.PreviousBlock;
        var runs = paragraphEnd.Inlines.Cast<Inline>().ToArray();
        Assert(runs[1].Background == ReviewPalette.Active && runs[2].Background == ReviewPalette.Active
            && runs[3].Background == null, "exclusive multi-run active range");
        list.Highlight(null);
        Assert(runs[2].Background == ReviewPalette.Comment && runs[2].TextDecorations.Count > 0
            && runs[2].ToolTip != null, "overlap keeps comment fill and revision underline");
        Assert(view.PointsAt(Inside(runs[1], 1)).SequenceEqual(new[] { comment, edit, note }),
            "click shared text returns ordered hits without nearby deletion");
        Assert(view.PointsAt(Inside(runs[0], 1)).SequenceEqual(book.Points), "click deletion includes same-position points");
        string tip = OpenTip(view, runs[0]);
        Assert(tip.Contains("removed") && tip.Contains("old") && tip.Contains("ABCdef"), "hover overlapping revisions");
        Assert(!OpenTip(view, runs[2]).Contains("removed"), "hover excludes adjacent deletion");
        Assert(view.PointsAt(Inside(runs[2], 1)).SequenceEqual(new[] { comment, edit }),
            "standalone comment covers only anchor");
        Assert(view.PointsAt(Inside(((Paragraph)view.Document.Blocks.LastBlock).Inlines.LastInline, 3)).Single() == note,
            "click note targets only the note");
        list.Highlight(comment);
        Assert(runs[2].Background == ReviewPalette.Active && runs[3].Background == null,
            "highlight spanning 276 pages without scrolling away");

        var pane = new ReviewPane(book);
        host.RootVisual = pane;
        Layout(pane);
        var body = (ReviewPageList)FindList(pane, "ReviewBody");
        var sidebar = FindList(pane, "ReviewSidebar");
        sidebar.SelectedIndex = 1;
        Layout(pane);
        var last = (ReviewPage)body.Items[body.Items.Count - 1];
        var target = ((Paragraph)last.View.Document.Blocks.LastBlock.PreviousBlock).Inlines.FirstInline;
        var position = Inside(target, 1);
        var before = last.View.TranslatePoint(position, body);
        body.ActivateAt(last.View, position);
        Layout(pane);
        Assert(sidebar.SelectedIndex == 0 && sidebar.Items.Cast<ReviewEntry>().Skip(1).All(r => r.Related),
            "body activation selects first match and lights all overlapping rows");
        Assert(last.View != null && Math.Abs(last.View.TranslatePoint(position, body).Y - before.Y) < 1,
            "body activation does not scroll to start of long comment");
        var selected = (ListBoxItem)sidebar.ItemContainerGenerator.ContainerFromIndex(0);
        sidebar.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) {
            RoutedEvent = UIElement.PreviewMouseLeftButtonDownEvent, Source = selected });
        Layout(pane);
        Assert(sidebar.SelectedIndex == 0 && sidebar.Items.Cast<ReviewEntry>().All(r => !r.Related)
            && ((ReviewPage)body.Items[0]).View != null, "click selected row again clears related rows and returns to anchor");

        book.Points.Remove(comment);
        var late = new ReviewPageList(book);
        late.Reveal(edit);
        bool sawLeadingText = false;
        late.ItemContainerGenerator.StatusChanged += (s, e) => { if (((ReviewPage)late.Items[0]).View != null) sawLeadingText = true; };
        host.RootVisual = late;
        Layout(late);
        Assert(!sawLeadingText && ((ReviewPage)late.Items[late.Items.Count - 1]).View != null,
            "first remote edit skips leading text layout");
        late.ScrollIntoView(late.Items[0]);
        Layout(late);
        Assert(((ReviewPage)late.Items[0]).View != null, "scroll back realizes deferred text");
    }

    static void Choose(ReviewPane pane, params int[] path)
    {
        ItemsControl menu = pane.BuildFilterMenu();
        foreach (int index in path) menu = (MenuItem)menu.Items[index];
        menu.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent, menu));
        Layout(pane);
    }

    static void CheckAnchor(ReviewPane pane, int paragraph, string label)
    {
        var body = FindList(pane, "ReviewBody");
        var sidebar = FindList(pane, "ReviewSidebar");
        var page = (ReviewPage)body.Items[paragraph / ReviewPage.Size];
        var view = page.View;
        if (view == null) throw new Exception(label + " target page not realized");
        var block = (Paragraph)view.Document.Blocks.ElementAt(paragraph - page.Start);
        var run = (Run)block.Inlines.FirstInline;
        // A virtualized list may keep a page in its cache beyond the clipping edge.
        // Compare both ends of the rendered text to the actual scrolling viewport.
        DependencyObject parent = view;
        while (parent != null && !(parent is ScrollContentPresenter))
            parent = System.Windows.Media.VisualTreeHelper.GetParent(parent);
        var viewport = (ScrollContentPresenter)parent;
        var rect = run.ContentStart.GetCharacterRect(LogicalDirection.Forward);
        rect.Union(run.ContentEnd.GetCharacterRect(LogicalDirection.Backward));
        rect = view.TransformToAncestor(viewport).TransformBounds(rect);
        var bounds = new Rect(viewport.RenderSize);
        Assert(sidebar.SelectedIndex == 0 && page.Book.Points[0].Paragraph == paragraph
            && run.Text == "anchor " + paragraph && run.Background == ReviewPalette.Active
            && rect.Width > 0 && rect.Height > 0 && bounds.Contains(rect),
            label + " text " + rect + " in viewport " + bounds);
    }

    static void FilterNavigation(HwndSource host)
    {
        const int last = 3303;
        var book = new ReviewManuscript();
        for (int i = 0; i <= last; i++)
        {
            var paragraph = new ReviewParagraph();
            paragraph.Runs.Add(new ReviewRun { Text = "anchor " + i });
            book.Paragraphs.Add(paragraph);
        }
        book.Points.Add(new ReviewPoint { Kind = "format", Paragraph = 0, EndParagraph = 0, EndRun = 1 });
        book.Points.Add(new ReviewPoint { Kind = "insert", Paragraph = last, EndParagraph = last, EndRun = 1 });
        var pane = new ReviewPane(book);
        host.RootVisual = pane;
        Layout(pane);
        CheckAnchor(pane, last, "initial hidden format jumps to final edit");
        foreach (int target in new[] { 2 * ReviewPage.Size - 1, 3 * ReviewPage.Size - 1 })
        {
            var sample = new ReviewManuscript(book.Paragraphs);
            sample.Points.Add(new ReviewPoint { Kind = "comment", Paragraph = target, Text = "comment",
                CommentText = "comment", EndParagraph = target, EndRun = 1 });
            sample.Points.Add(book.Points[1]);
            pane = new ReviewPane(sample);
            host.RootVisual = pane;
            Layout(pane);
            Choose(pane, 2);
            CheckAnchor(pane, last, "changes filter jumps to final edit");
            Choose(pane, 1);
            CheckAnchor(pane, target, "comments filter jumps to page " + (target / ReviewPage.Size + 1));
        }
    }

    static void Filters(HwndSource host)
    {
        var book = new ReviewManuscript();
        var paragraph = new ReviewParagraph();
        string longWord = new string('A', 800) + "完整结尾";
        foreach (string word in new[] { "相邻文字", "改后", "正文", "", longWord })
            paragraph.Runs.Add(new ReviewRun { Text = word, Changed = true });
        book.Paragraphs.Add(paragraph);
        book.Points.Add(new ReviewPoint { Kind = "format", Author = "甲", Run = 0, EndParagraph = 0, EndRun = 1 });
        book.Points.Add(new ReviewPoint { Kind = "comment", Author = "甲", Text = "已解决", CommentText = "已解决",
            Resolved = true, Run = 0, EndParagraph = 0, EndRun = 1 });
        book.Points.Add(new ReviewPoint { Kind = "comment", Author = "甲", Text = "批注原文\n乙：回复内容", CommentText = "批注原文",
            Replies = new System.Collections.Generic.List<ReviewReply> { new ReviewReply { Author = "乙", Text = "回复内容" } },
            Run = 1, EndParagraph = 0, EndRun = 3 });
        book.Points.Add(new ReviewPoint { Kind = "replace", Author = "甲", Before = "旧词", Run = 1, EndParagraph = 0, EndRun = 2 });
        book.Points.Add(new ReviewPoint { Kind = "delete", Author = "乙", Before = "删去的文字", Run = 3 });
        book.Points.Add(new ReviewPoint { Kind = "insert", Author = "乙", Run = 4, EndParagraph = 0, EndRun = 5 });
        var filter = new ReviewFilter();
        var visible = filter.Apply(book);
        Assert(visible.Paragraphs == book.Paragraphs && visible.Points.Count == 4 && filter.Comments == 1 &&
            filter.Changes == 3 && visible.Points[0] == book.Points[2], "default filters retain full text and select first visible point");
        Assert(ReviewText.Hover(visible, visible.Points[1]) == "修改前　旧词\r\n修改后　改后", "hover contains only the two changed words");
        Assert(ReviewText.Hover(visible, visible.Points[2]).Contains("删去的文字") &&
            !new ReviewEntry(visible, 2).Preview.Contains("删去的文字"), "old text on hover only");
        string full = ReviewText.Summary(visible);
        Assert(full.Contains("改后正文") && full.Contains("回复内容") && full.Contains("旧词") && full.Contains("删去的文字") &&
            !full.Contains("已解决") && !full.Contains("格式修改"), "complete filtered summary with quotes, replies and prior wording");
        Assert(full.Contains(longWord) && !ReviewText.Hover(visible, visible.Points[3]).Contains("完整结尾"),
            "large change clipped only for hover");
        filter.Author = "乙";
        filter.Kind = ReviewKind.Comments;
        visible = filter.Apply(book);
        string reply = ReviewText.Summary(visible);
        Assert(visible.Points.Count == 1 && visible.Points[0].Author == "乙" && reply.Contains("回复内容") &&
            reply.Contains("改后正文") && !reply.Contains("批注原文") && !reply.Contains("旧词"), "reply-only author selection excludes parent text");
        filter.Author = "甲";
        Assert(!ReviewText.Summary(filter.Apply(book)).Contains("回复内容"), "parent selection excludes other authors' replies");
        filter.Author = "无结果";
        Assert(ReviewText.Summary(filter.Apply(book)) == "", "empty filter has no clipboard payload");

        var pane = new ReviewPane(book);
        host.RootVisual = pane;
        Layout(pane);
        var sidebar = FindList(pane, "ReviewSidebar");
        var menu = pane.BuildFilterMenu();
        Assert(((MenuItem)menu.Items[0]).Header.ToString().EndsWith("4") &&
            ((MenuItem)menu.Items[1]).Header.ToString().EndsWith("1") &&
            ((MenuItem)menu.Items[2]).Header.ToString().EndsWith("3"), "menu counts match visible navigation");
        Choose(pane, 1);
        Assert(sidebar.Items.Count == 1 && sidebar.SelectedIndex == 0, "comments only resets navigation");
        Choose(pane, 4, 2);
        Assert(((ReviewEntry)sidebar.Items[0]).Preview.Contains("回复内容") &&
            !((ReviewEntry)sidebar.Items[0]).Preview.Contains("批注原文"), "reply filter updates sidebar");
        var body = FindList(pane, "ReviewBody");
        var view = ((ReviewPage)body.Items[0]).View;
        var content = new TextRange(view.Document.ContentStart, view.Document.ContentEnd).Text;
        Assert(content.Contains("回复内容") && !content.Contains("批注原文") && !content.Contains("删去的文字") &&
            !content.Contains("此处有删除") && content.Contains("相邻文字改后正文"), "filtered body preserves accepted text");
        Choose(pane, 2);
        Assert(sidebar.Items.Count == 2 && ((ReviewEntry)sidebar.Items[0]).Label == "删除 · 乙", "combined revision and author filter");
        Choose(pane, 4, 0);
        Choose(pane, 0);
        Choose(pane, 6);
        Choose(pane, 7);
        Assert(sidebar.Items.Count == 6 && ((ReviewEntry)sidebar.Items[1]).Label.Contains("已解决"), "show formats and resolved threads");
        var fresh = new ReviewPane(book);
        host.RootVisual = fresh;
        Layout(fresh);
        Assert(FindList(fresh, "ReviewSidebar").Items.Count == 4, "new window resets all filters");
        var formats = new ReviewManuscript(book.Paragraphs);
        formats.Points.Add(book.Points[0]);
        var onlyFormat = new ReviewPane(formats);
        host.RootVisual = onlyFormat;
        Layout(onlyFormat);
        Assert(FindList(onlyFormat, "ReviewSidebar").Items.Count == 0 && FindList(onlyFormat, "ReviewBody").Items.Count == 1,
            "format-only document stays readable");
        Choose(onlyFormat, 7);
        Assert(FindList(onlyFormat, "ReviewSidebar").Items.Count == 1, "reveal format-only edits on demand");
    }

    static void LargeSidebar(HwndSource host)
    {
        const int paragraphs = 5000, last = 2 * paragraphs - 1;
        var book = new ReviewManuscript();
        for (int p = 0; p < paragraphs; p++)
        {
            var paragraph = new ReviewParagraph();
            paragraph.Runs.Add(new ReviewRun { Text = "text " + p });
            book.Paragraphs.Add(paragraph);
            book.Points.Add(new ReviewPoint { Kind = "comment", Paragraph = p, EndParagraph = p,
                EndRun = 1, Text = "note " + p, CommentText = "note " + p });
            book.Points.Add(new ReviewPoint { Kind = "insert", Paragraph = p, EndParagraph = p, EndRun = 1 });
        }
        var pane = new ReviewPane(book);
        host.RootVisual = pane;
        Layout(pane);
        var sidebar = FindList(pane, "ReviewSidebar");
        var entries = (ReviewEntries)sidebar.ItemsSource;
        Assert(sidebar.Items.Count == last + 1 && entries.CachedCount < 100 &&
            sidebar.ItemContainerGenerator.ContainerFromIndex(last) == null,
            "10000-row sidebar initially creates " + entries.CachedCount + " entries");
        var first = (ReviewEntry)sidebar.Items[0];
        int cached = entries.CachedCount;
        var far = (ReviewEntry)sidebar.Items[last];
        Assert(entries.CachedCount == cached + 1 && far == sidebar.Items[last] &&
            sidebar.Items.IndexOf(far) == last && entries.CachedCount == cached + 1,
            "random access caches only the requested row and preserves its identity");
        sidebar.SelectedIndex = last;
        Layout(pane);
        var body = (ReviewPageList)FindList(pane, "ReviewBody");
        var page = (ReviewPage)body.Items[body.Items.Count - 1];
        Assert(sidebar.SelectedItem == far && page.View != null &&
            sidebar.ItemContainerGenerator.ContainerFromIndex(last) != null && entries.CachedCount < 200,
            "jump to final revision without creating intermediate rows");
        var target = ((Paragraph)page.View.Document.Blocks.LastBlock.PreviousBlock).Inlines.FirstInline;
        body.ActivateAt(page.View, Inside(target, 1));
        Layout(pane);
        var paired = (ReviewEntry)sidebar.Items[last - 1];
        Assert(sidebar.SelectedItem == paired && far.Related && far == sidebar.Items[last],
            "overlapping hit selects the comment and highlights the cached revision");
        var row = (ListBoxItem)sidebar.ItemContainerGenerator.ContainerFromIndex(last - 1);
        sidebar.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) {
            RoutedEvent = UIElement.PreviewMouseLeftButtonDownEvent, Source = row });
        Layout(pane);
        Assert(sidebar.SelectedItem == paired && !far.Related, "re-click clears related row on large list");
        sidebar.SelectedIndex = 0;
        Layout(pane);
        Assert(sidebar.SelectedItem == first && sidebar.Items[last] == far && entries.CachedCount < 300,
            "recycling containers keeps row identity at both ends");
        Choose(pane, 2);
        var filtered = (ReviewEntries)sidebar.ItemsSource;
        Assert(filtered.Count == paragraphs && filtered.CachedCount < 100 && filtered.IndexOf(first) == -1 &&
            filtered[0] != first && filtered[0].Label == "新增" && sidebar.SelectedItem == filtered[0],
            "filter changes start an independent lazy cache with " + filtered.CachedCount + " entries");
        sidebar.SelectedIndex = paragraphs - 1;
        Layout(pane);
        Choose(pane, 0);
        var restored = (ReviewEntries)sidebar.ItemsSource;
        Assert(restored.Count == last + 1 && restored.CachedCount < 100 && sidebar.SelectedItem == restored[0] &&
            sidebar.ItemContainerGenerator.ContainerFromIndex(0) != null && restored.IndexOf(paired) == -1,
            "reset filters from the final row without enumerating the expanded list");
    }

    static void Images(string path)
    {
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            using (var rels = new StreamWriter(zip.CreateEntry("word/_rels/document.xml.rels").Open()))
                rels.Write("<Relationships><Relationship Id='good' Target='ok.png'/><Relationship Id='bad' Target='broken.png'/></Relationships>");
            using (var output = zip.CreateEntry("word/ok.png").Open())
            using (var image = new System.Drawing.Bitmap(10, 10))
                image.Save(output, System.Drawing.Imaging.ImageFormat.Png);
            using (var output = zip.CreateEntry("word/broken.png").Open()) output.WriteByte(1);
        }
        var package = new Package(path);
        var file = new FileInfo(path);
        using (var media = new ReviewMediaStore(path, file.Length, file.LastWriteTimeUtc, package))
        {
            var ok = package.RelatedEntry(Package.MainPart, "good");
            var first = new ReviewImage(media, ok);
            var broken = new ReviewImage(media, package.RelatedEntry(Package.MainPart, "bad"));
            var loader = new ReviewImageLoader();
            int stale = 0, received = 0;
            // Block the readers while subscriptions are added and withdrawn, independent of CPU speed.
            var gate = typeof(ReviewMediaStore).GetField("gate", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(media);
            lock (gate)
            {
                var cancel = loader.Subscribe(first, image => stale++);
                cancel();
                loader.Subscribe(first, image => { if (image.IsFrozen) received++; });
                loader.Subscribe(broken, image => stale++);
                var queued = new ReviewImage(media, ok);
                var drop = loader.Subscribe(queued, image => stale++);
                var requests = (System.Collections.IDictionary)typeof(ReviewImageLoader)
                    .GetField("requests", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(loader);
                Assert(requests.Count == 3, "coalesce requests for the same image");
                drop();
                Assert(requests.Count == 2, "remove queued work on unload");
                loader.Subscribe(queued, image => received++);
            }
            var timer = System.Diagnostics.Stopwatch.StartNew();
            while (received < 2 && timer.ElapsedMilliseconds < 5000)
            {
                Dispatcher.CurrentDispatcher.Invoke(DispatcherPriority.ApplicationIdle, new Action(() => {}));
                Thread.Sleep(2);
            }
            Assert(received == 2 && stale == 0, "detach, resubscribe, skip corrupt image and drain queue");
            File.Move(path, path + ".old");
            File.WriteAllText(path, "replacement");
            Assert(first.Read() == null, "do not reopen a replaced document");
            media.Dispose();
            Assert(first.Read() == null, "ignore reads after dispose");
        }
    }

    [STAThread] static int Main(string[] args)
    {
        try
        {
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            Startup();
            // A hidden presentation source lets WPF realize and recycle the viewport.
            using (var host = new HwndSource(new HwndSourceParameters("review-test", 700, 520) { WindowStyle = 0 }))
            {
                Pages(host);
                Ranges(host);
                Filters(host);
                FilterNavigation(host);
                LargeSidebar(host);
            }
            Images(args[0]);
            return 0;
        }
        catch (Exception e) { Console.Error.WriteLine(e); return 1; }
    }
}
'@ | Set-Content -LiteralPath $source -Encoding UTF8
    $fw = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319"
    $refs = @("$env:LOCALAPPDATA\Programs\QuickLook\QuickLook.Common.dll")
    $refs += 'PresentationFramework','PresentationCore','WindowsBase' | ForEach-Object { "$fw\WPF\$_.dll" }
    $refs += 'System.Xaml','System.IO.Compression','System.IO.Compression.FileSystem','System.Xml','System.Xml.Linq','System.Drawing','Microsoft.CSharp' | ForEach-Object { "$fw\$_.dll" }
    $options = @('/nologo','/target:exe','/langversion:5','/codepage:65001',"/out:$exe")
    $options += $refs | ForEach-Object { "/reference:$_" }
    $options += (Get-ChildItem "$PSScriptRoot\..\src" -Filter *.cs).FullName
    & "$fw\csc.exe" @options $source
    if ($LASTEXITCODE) { throw 'UI tests failed to compile' }
    & $exe (Join-Path $tmp 'test.zip')
    if ($LASTEXITCODE) { throw 'UI tests failed' }
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force
}
