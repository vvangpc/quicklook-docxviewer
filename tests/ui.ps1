# Compile internal WPF controls into an isolated STA process to verify clean mode, review mode, virtualization and image decoding.
$ErrorActionPreference = 'Stop'
$tmp = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('review-ui-' + [guid]::NewGuid().ToString('N')))).FullName
try {
    $source = Join-Path $tmp 'Check.cs'
    $exe = Join-Path $tmp 'Check.exe'
    @'
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using QuickLook.Plugin.PatentDocxViewer;

class Check
{
    static void Assert(bool ok, string name)
    {
        if (!ok) throw new Exception(name);
        Console.WriteLine("PASS " + name);
    }

    static void Layout(FrameworkElement root)
    {
        var size = new System.Windows.Size(900, 600);
        root.Measure(size);
        root.Arrange(new Rect(size));
        root.UpdateLayout();
        Dispatcher.CurrentDispatcher.Invoke(DispatcherPriority.ApplicationIdle, new Action(() => { }));
    }

    static ListBox FindList(DependencyObject parent, string id)
    {
        var list = parent as ListBox;
        if (list != null && AutomationProperties.GetAutomationId(list) == id) return list;
        foreach (var child in LogicalTreeHelper.GetChildren(parent).OfType<DependencyObject>())
        {
            var found = FindList(child, id);
            if (found != null) return found;
        }
        return null;
    }

    static void CleanMode(HwndSource host)
    {
        var book = new ReviewManuscript();
        for (int i = 0; i < 40; i++)
        {
            var p = new ReviewParagraph();
            p.Runs.Add(new ReviewRun { Text = "普通正文第 " + i + " 段" });
            book.Paragraphs.Add(p);
        }
        var pane = new ReviewPane(book);
        host.RootVisual = pane;
        Layout(pane);
        var body = (ReviewPageList)FindList(pane, "ReviewBody");
        var sidebar = FindList(pane, "ReviewSidebar");
        Assert(body != null && sidebar == null, "clean DOCX hides sidebar and toolbar");
        var page0 = (ReviewPage)body.Items[0];
        Assert(page0.View != null, "clean DOCX realizes first page with minimal RichTextBox template");
        page0.View.Selection.Select(page0.View.Document.ContentStart, page0.View.Document.ContentEnd);
        string selected = body.SelectedText();
        Assert(selected.Contains("普通正文第 0 段") && selected.Contains("普通正文第 23 段"), "clean DOCX text selection works");
    }

    static void FormatOnlyMode(HwndSource host)
    {
        var book = new ReviewManuscript();
        var p = new ReviewParagraph();
        p.Runs.Add(new ReviewRun { Text = "格式改动正文" });
        book.Paragraphs.Add(p);
        book.Points.Add(new ReviewPoint { Kind = "format", Paragraph = 0, Run = 0, EndParagraph = 0, EndRun = 1 });
        var pane = new ReviewPane(book);
        host.RootVisual = pane;
        Layout(pane);
        var sidebar = FindList(pane, "ReviewSidebar");
        Assert(sidebar != null && sidebar.Items.Count == 0, "format-only DOCX keeps sidebar with 0 default items");
        var menu = pane.BuildFilterMenu();
        var showFormat = (MenuItem)menu.Items[7];
        showFormat.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent, showFormat));
        Layout(pane);
        Assert(sidebar.Items.Count == 1, "toggling hide-format reveals format change");
    }

    static void VirtualizationAndSync(HwndSource host)
    {
        const int total = 3304;
        var book = new ReviewManuscript();
        for (int i = 0; i < total; i++)
        {
            var p = new ReviewParagraph();
            p.Runs.Add(new ReviewRun { Text = "段落 " + i });
            book.Paragraphs.Add(p);
        }
        book.Points.Add(new ReviewPoint { Paragraph = 3000, Run = 0, EndParagraph = 3000, EndRun = 1, Kind = "replace", Before = "旧", Author = "甲" });
        book.Points.Add(new ReviewPoint { Paragraph = 3000, Run = 0, EndParagraph = 3000, EndRun = 1, Kind = "comment", Author = "乙", Text = "批注意见" });
        book.Points.Add(new ReviewPoint { Paragraph = total - 1, Run = 0, EndParagraph = total - 1, EndRun = 1, Kind = "insert", Author = "甲" });

        var pane = new ReviewPane(book);
        host.RootVisual = pane;
        Layout(pane);
        var body = (ReviewPageList)FindList(pane, "ReviewBody");
        var sidebar = FindList(pane, "ReviewSidebar");
        var pages = body.Items.Cast<ReviewPage>().ToArray();
        Assert(pages.Length == (total + ReviewPage.Size - 1) / ReviewPage.Size, "page size virtualization count matches");
        Assert(pages[0].View == null && pages[3000 / ReviewPage.Size].View != null, "initial deep revision jumps directly without realizing page 0");
        Assert(sidebar != null && sidebar.SelectedIndex == 0, "sidebar selects first revision");

        pane.Next();
        Layout(pane);
        Assert(sidebar.SelectedIndex == 1, "next advances sidebar");
        pane.Next();
        Layout(pane);
        Assert(sidebar.SelectedIndex == 2 && pages[pages.Length - 1].View != null, "jump to final paragraph realizes last page");

        var targetPage = pages[3000 / ReviewPage.Size];
        pane.Previous();
        Layout(pane);
        Assert(targetPage.View != null, "previous returns to target page");
        var block = (Paragraph)targetPage.View.Document.Blocks.ElementAt(3000 - targetPage.Start);
        var run = block.Inlines.FirstInline;
        var rect = run.ContentStart.GetCharacterRect(LogicalDirection.Forward);
        var hitPoint = new System.Windows.Point(rect.Left + 2, rect.Top + rect.Height / 2);
        body.ActivateAt(targetPage.View, hitPoint);
        Layout(pane);
        var secondEntry = (ReviewEntry)sidebar.Items[1];
        Assert(sidebar.SelectedIndex == 0 && secondEntry.Related, "body click selects primary and highlights overlapping sidebar entry");
    }

    static bool VisualTreeContains(DependencyObject root, object target)
    {
        if (root == null) return false;
        var item = root as ListBoxItem;
        if (item != null && object.ReferenceEquals(item.Content, target)) return true;
        int n = VisualTreeHelper.GetChildrenCount(root);
        for (int i = 0; i < n; i++)
            if (VisualTreeContains(VisualTreeHelper.GetChild(root, i), target)) return true;
        return false;
    }

    static void FreezePrevention(HwndSource host)
    {
        // 1. TSF/UIA isolation, lazy sidebar cache, container Content cleanup, LRU view reuse, and cross-page coalescing.
        var book = new ReviewManuscript();
        for (int i = 0; i < 2500; i++)
        {
            var p = new ReviewParagraph();
            p.Runs.Add(new ReviewRun { Text = "第 " + i + " 段正文内容，包含技术特征描述。" });
            book.Paragraphs.Add(p);
            if (i % 5 == 0)
            {
                book.Points.Add(new ReviewPoint {
                    Paragraph = i, Run = 0, EndParagraph = i, EndRun = 1,
                    Kind = (i % 10 == 0) ? "replace" : "comment",
                    Before = "旧描述", Author = "审阅人", CommentText = "请核实", Text = "请核实"
                });
            }
        }
        var pane = new ReviewPane(book);
        host.RootVisual = pane;
        Layout(pane);
        var body = (ReviewPageList)FindList(pane, "ReviewBody");
        var sidebar = FindList(pane, "ReviewSidebar");
        var pages = body.Items.Cast<ReviewPage>().ToArray();
        var firstView = pages[0].View;
        Assert(firstView != null, "freeze check realizes page 0");
        Assert(UIElementAutomationPeer.CreatePeerForElement(body) == null, "body list suppresses heavy UIA peer");
        Assert(UIElementAutomationPeer.CreatePeerForElement(sidebar) == null, "sidebar list suppresses heavy UIA peer");
        Assert(UIElementAutomationPeer.CreatePeerForElement(firstView) == null, "page RichTextBox suppresses DocumentAutomationPeer");
        Assert(!InputMethod.GetIsInputMethodEnabled(firstView) && InputMethod.GetIsInputMethodSuspended(firstView), "page RichTextBox disables TSF input method");

        // Rapid consecutive jumps across multiple pages within one input tick should coalesce cross-page layout.
        for (int i = 0; i < 20; i++) pane.Next();
        int targetPara = book.Points[20].Paragraph;
        int midPara = book.Points[10].Paragraph;
        Assert(pages[midPara / ReviewPage.Size].View == null, "rapid cross-page jumps coalesce without realizing intermediate pages");
        Layout(pane);
        Assert(pages[targetPara / ReviewPage.Size].View != null && sidebar.SelectedIndex == 20, "coalesced jump lands on final target page");
        Assert(((ReviewEntries)sidebar.ItemsSource).CachedCount < 50, "sidebar entries remain lazily cached");

        // Jump far away and verify page 0 container Content was cleared (no recycled ListBoxItem leak), then jump back to verify LRU reuse.
        var goTo = typeof(ReviewPane).GetMethod("GoTo", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
        goTo.Invoke(pane, new object[] { 490 });
        Layout(pane);
        Assert(pages[0].View == null && !VisualTreeContains(body, firstView), "recycled container clears ListBoxItem.Content without leaking view");
        goTo.Invoke(pane, new object[] { 0 });
        Layout(pane);
        Assert(object.ReferenceEquals(pages[0].View, firstView), "returning to recently visited page reuses LRU cached ReviewPageView");
        pane.Dispose();

        // 2. Huge multi-line table row splits into multiple visual paragraphs for sub-millisecond highlight switching.
        var tableBook = new ReviewManuscript();
        var bigRow = new ReviewParagraph { InTable = true };
        for (int i = 0; i < 120; i++)
        {
            if (i > 0) bigRow.Runs.Add(new ReviewRun { Text = "\n" });
            bigRow.Runs.Add(new ReviewRun { Text = "表格单元格第 " + i + " 行技术方案说明。", Changed = (i % 15 == 0) });
            if (i % 15 == 0)
            {
                int runIdx = bigRow.Runs.Count - 1;
                tableBook.Points.Add(new ReviewPoint {
                    Paragraph = 0, Run = runIdx, EndParagraph = 0, EndRun = runIdx + 1,
                    Kind = (i % 30 == 0) ? "replace" : "comment",
                    Before = "旧行文本", Author = "发明人", CommentText = "核对参数", Text = "核对参数"
                });
            }
        }
        tableBook.Paragraphs.Add(bigRow);
        var tablePane = new ReviewPane(tableBook);
        host.RootVisual = tablePane;
        Layout(tablePane);
        var tableBody = (ReviewPageList)FindList(tablePane, "ReviewBody");
        var page0 = (ReviewPage)tableBody.Items[0];
        Assert(page0.View != null && page0.View.Document.Blocks.Count > 2, "huge multi-line table row splits into multiple visual paragraphs");
        tablePane.Next();
        Layout(tablePane);
        tablePane.Previous();
        Layout(tablePane);
        Assert(FindList(tablePane, "ReviewSidebar").SelectedIndex == 0, "same-page highlight switching works on split table row");
        tablePane.Dispose();
    }

    static void ImageDecoding()
    {
        byte[] pngBytes;
        using (var bmp = new Bitmap(24, 16))
        using (var ms = new MemoryStream())
        {
            bmp.Save(ms, ImageFormat.Png);
            pngBytes = ms.ToArray();
        }
        var decodedPng = ReviewBitmap.Decode(pngBytes);
        Assert(decodedPng != null && decodedPng.IsFrozen && decodedPng.PixelWidth == 24 && decodedPng.PixelHeight == 16, "single-pass PNG decode");

        byte[] emfBytes;
        using (var refBmp = new Bitmap(1, 1))
        using (var refG = Graphics.FromImage(refBmp))
        using (var ms = new MemoryStream())
        {
            IntPtr hdc = refG.GetHdc();
            try
            {
                using (var mf = new Metafile(ms, hdc, new Rectangle(0, 0, 120, 60), MetafileFrameUnit.Pixel))
                using (var g = Graphics.FromImage(mf))
                {
                    g.DrawLine(Pens.Black, 0, 0, 100, 50);
                }
            }
            finally { refG.ReleaseHdc(hdc); }
            emfBytes = ms.ToArray();
        }
        var decodedEmf = ReviewBitmap.Decode(emfBytes);
        Assert(decodedEmf != null && decodedEmf.IsFrozen && decodedEmf.PixelWidth > 0 && decodedEmf.PixelHeight > 0, "direct LockBits EMF decode");
    }

    [STAThread]
    static int Main()
    {
        try
        {
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            using (var host = new HwndSource(new HwndSourceParameters("review-ui-test", 900, 600) { WindowStyle = 0 }))
            {
                CleanMode(host);
                FormatOnlyMode(host);
                VirtualizationAndSync(host);
                FreezePrevention(host);
            }
            ImageDecoding();
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex);
            return 1;
        }
    }
}
'@ | Set-Content -LiteralPath $source -Encoding UTF8
    $fw = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319"
    $refs = @("$env:LOCALAPPDATA\Programs\QuickLook\QuickLook.Common.dll")
    $refs += 'PresentationFramework', 'PresentationCore', 'WindowsBase' | ForEach-Object { "$fw\WPF\$_.dll" }
    $refs += 'System.Xaml', 'System.IO.Compression', 'System.IO.Compression.FileSystem', 'System.Xml', 'System.Xml.Linq', 'System.Drawing', 'Microsoft.CSharp' | ForEach-Object { "$fw\$_.dll" }
    $options = @('/nologo', '/target:exe', '/langversion:5', '/codepage:65001', "/out:$exe")
    $options += $refs | ForEach-Object { "/reference:$_" }
    $options += (Get-ChildItem "$PSScriptRoot\..\src" -Filter *.cs).FullName
    & "$fw\csc.exe" @options $source
    if ($LASTEXITCODE) { throw 'UI tests failed to compile' }
    & $exe
    if ($LASTEXITCODE) { throw 'UI tests failed' }
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force
}
