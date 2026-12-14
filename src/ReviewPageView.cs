using System;
using System.Collections.Generic;
using System.Text;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class ReviewPageView : RichTextBox
    {
        internal readonly ReviewPage Page;
        private readonly ReviewImageLoader images;
        private readonly Dictionary<ReviewPoint, Inline> anchors = new Dictionary<ReviewPoint, Inline>();
        private readonly Dictionary<ReviewPoint, Run> notes = new Dictionary<ReviewPoint, Run>();
        private readonly List<Spot> spots = new List<Spot>();
        private Run markedNote;

        private sealed class Spot
        {
            internal Inline Body;
            internal long Position;
            internal ReviewPoint Marker;
            internal Brush Background, Foreground;
            internal bool Selected;
        }

        internal ReviewPageView(ReviewPage page, ReviewImageLoader images, double viewportHeight)
        {
            Page = page;
            this.images = images;
            IsReadOnly = true;
            IsDocumentEnabled = true;
            IsInactiveSelectionHighlightEnabled = true;
            IsUndoEnabled = false;
            IsReadOnlyCaretVisible = false;
            BorderThickness = new Thickness(0);
            Background = Brushes.White;
            Foreground = ReviewPalette.Ink;
            Cursor = Cursors.IBeam;
            MaxWidth = 890;
            HorizontalAlignment = HorizontalAlignment.Stretch;
            Padding = new Thickness(22, page.Start == 0 ? 18 : 0, 22,
                page.End == page.Book.Paragraphs.Count ? Math.Min(180, Math.Max(52, viewportHeight / 4)) : 0);
            VerticalScrollBarVisibility = HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled;
            var flow = new FlowDocument { FontFamily = new FontFamily("Microsoft YaHei UI"), Foreground = ReviewPalette.Ink,
                FontSize = 16 };
            int cursor = page.FirstPoint;
            var ranges = page.Incoming;
            for (int p = page.Start; p < page.End; p++)
                AppendParagraph(flow, p, ref cursor, ref ranges);
            Document = flow;
            AutomationProperties.SetName(this, "改后正文");
        }

        private static string Marker(ReviewPoint point, ReviewRun run)
        {
            if (point.Kind == "delete") return "〔此处有删除〕";
            return run == null || (run.Source == null && string.IsNullOrEmpty(run.Text)) ? "〔" + ReviewEntry.KindName(point.Kind) + "〕" : null;
        }

        // Build the clipboard text for non-realized middle pages without constructing any WPF objects.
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

        private void AppendParagraph(FlowDocument flow, int p, ref int cursor, ref ReviewRanges ranges)
        {
            var data = Page.Book.Paragraphs[p];
            var points = Page.Book.Points;
            int first = cursor;
            var paragraph = new Paragraph { Margin = new Thickness(0, 0, 0, 7), LineHeight = 27 };
            if (data.HeadingLevel > 0)
            {
                paragraph.FontSize = data.HeadingLevel == 1 ? 21 : 18;
                paragraph.FontWeight = FontWeights.SemiBold;
                paragraph.Margin = new Thickness(0, 7, 0, 8);
            }
            if (data.InTable)
            {
                paragraph.BorderBrush = ReviewPalette.Line;
                paragraph.BorderThickness = new Thickness(0, 0, 0, 1);
                paragraph.Padding = new Thickness(4);
            }
            flow.Blocks.Add(paragraph);
            for (int index = 0; index <= data.Runs.Count; index++)
            {
                ReviewRun run = index < data.Runs.Count ? data.Runs[index] : null;
                Inline body = run == null ? null : TextInline(run);
                long position = ReviewRanges.Position(p, index);
                while (cursor < points.Count && points[cursor].Paragraph == p && points[cursor].Run == index)
                {
                    var point = points[cursor++];
                    ranges.Include(point);
                    string marker = Marker(point, run);
                    if (marker != null)
                    {
                        var sign = new Run(marker) { Foreground = point.Kind == "comment" ? ReviewPalette.Gold : ReviewPalette.Blue,
                            FontSize = 13, Background = point.Kind == "comment" ? ReviewPalette.Comment : ReviewPalette.Edit };
                        anchors.Add(point, sign);
                        Track(sign, position, point, point.Kind != "comment");
                        paragraph.Inlines.Add(sign);
                    }
                    else anchors.Add(point, body);
                }
                if (body == null) continue;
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
                var annotation = new Paragraph { Margin = new Thickness(10, 1, 0, 10), Padding = new Thickness(10, 2, 0, 2),
                    FontSize = 14, LineHeight = 23, BorderThickness = new Thickness(2, 0, 0, 0), BorderBrush = ReviewPalette.Gold };
                var label = new Run(string.IsNullOrWhiteSpace(note.Author) ? "批注" : note.Author) {
                    Foreground = ReviewPalette.Gold, FontWeight = FontWeights.SemiBold };
                label.Tag = note;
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
            var fallback = new TextBlock { Text = run.Text, Foreground = ReviewPalette.Muted, VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = HorizontalAlignment.Center };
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
            frame.Unloaded += (s, e) =>
            {
                if (cancel != null) cancel();
                cancel = null;
            };
            return new InlineUIContainer(frame);
        }

        private void Track(Inline body, long position, ReviewPoint marker, bool showHover)
        {
            var spot = new Spot { Body = body, Position = position, Marker = marker,
                Background = body.Background, Foreground = body.Foreground };
            body.Tag = spot;
            spots.Add(spot);
            if (!showHover) return;
            // A non-null placeholder enables WPF's opening event without building
            // tooltip controls or reading long revision text during layout.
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
            else ((Inline)sender).ToolTip = new TextBlock { Text = text.ToString(), MaxWidth = 470, MaxHeight = 330,
                TextWrapping = TextWrapping.Wrap, TextTrimming = TextTrimming.CharacterEllipsis };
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
            foreach (var spot in spots)
            {
                bool selected = point != null && (spot.Marker != null ? spot.Marker == point
                    : ReviewRanges.Contains(point, spot.Position));
                if (spot.Selected == selected) continue;
                spot.Selected = selected;
                spot.Body.Background = selected ? ReviewPalette.Active : spot.Background;
                spot.Body.Foreground = selected ? Brushes.White : spot.Foreground;
            }
            if (markedNote != null) { markedNote.Background = null; markedNote = null; }
            if (point != null && notes.TryGetValue(point, out markedNote)) markedNote.Background = ReviewPalette.Comment;
        }

        internal void Reveal(ReviewPoint point)
        {
            Inline marked;
            if (!anchors.TryGetValue(point, out marked)) return;
            var rect = marked.ContentStart.GetCharacterRect(LogicalDirection.Forward);
            if (!rect.IsEmpty) BringIntoView(new Rect(0, Math.Max(0, rect.Y - 55), 1, Math.Max(95, rect.Height + 65)));
        }
    }
}
