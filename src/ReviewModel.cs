using System;
using System.Collections.Generic;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class ReviewImage
    {
        private readonly Package package;
        private readonly ZipArchiveEntry entry;

        internal ReviewImage(Package package, ZipArchiveEntry entry)
        {
            this.package = package;
            this.entry = entry;
        }

        public byte[] Read() { return package.ReadEntry(entry); }
    }

    internal sealed class ReviewManuscript : IDisposable
    {
        public readonly List<ReviewParagraph> Paragraphs;
        public readonly List<ReviewPoint> Points = new List<ReviewPoint>();
        internal Package MediaPackage;

        internal ReviewManuscript() : this(new List<ReviewParagraph>()) { }
        internal ReviewManuscript(List<ReviewParagraph> paragraphs) { Paragraphs = paragraphs; }

        internal void Complete(CancellationToken token)
        {
            bool sorted = true;
            for (int i = 0; i < Points.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                var point = Points[i];
                var runs = Paragraphs[point.Paragraph].Runs;
                if (point.Run == runs.Count) runs.Add(new ReviewRun());
                if (i == 0) continue;
                var previous = Points[i - 1];
                if (previous.Paragraph > point.Paragraph ||
                    (previous.Paragraph == point.Paragraph && previous.Run > point.Run)) sorted = false;
            }
            if (!sorted)
            {
                var ordered = Points.OrderBy(p => p.Paragraph).ThenBy(p => p.Run).ToArray();
                Points.Clear();
                Points.AddRange(ordered);
            }
        }

        public void Dispose()
        {
            if (MediaPackage != null)
            {
                MediaPackage.Dispose();
                MediaPackage = null;
            }
        }
    }

    internal sealed class ReviewParagraph
    {
        public readonly List<ReviewRun> Runs = new List<ReviewRun>();
        public int HeadingLevel;
        public bool InTable;
    }

    internal sealed class ReviewRun
    {
        public string Text = "";
        public bool Changed, Commented, Bold, Italic, Superscript, Subscript;
        public ReviewImage Source;
        public double ImageWidth, ImageHeight;
    }

    internal sealed class ReviewPoint
    {
        public int Paragraph, Run;
        // EndRun is exclusive within EndParagraph. A standalone anchor has no extent.
        public int EndParagraph = -1, EndRun = -1;
        public string Kind, Author, Text;
        public string Before = "", CommentText = "";
        public string AfterOverride;
        public bool Resolved;
        public List<ReviewReply> Replies;

        internal void EndAt(int paragraph, int run)
        {
            if (paragraph < Paragraph || (paragraph == Paragraph && run <= Run)) return;
            EndParagraph = paragraph;
            EndRun = run;
        }
    }

    internal sealed class ReviewReply
    {
        public string Author, Text;
    }

    internal enum ReviewKind { All, Comments, Changes }

    internal sealed class ReviewFilter
    {
        internal ReviewKind Kind;
        internal string Author;
        internal bool HideResolved = true, HideFormat = true;
        internal int Comments { get; private set; }
        internal int Changes { get; private set; }

        internal bool IsDefault
        {
            get { return Kind == ReviewKind.All && Author == null && HideResolved && HideFormat; }
        }

        internal ReviewManuscript Apply(ReviewManuscript source)
        {
            Comments = Changes = 0;
            var view = new ReviewManuscript(source.Paragraphs);
            foreach (var point in source.Points)
            {
                if (point.Kind == "comment")
                {
                    if (HideResolved && point.Resolved) continue;
                    var visible = Author == null ? point : MatchThread(point);
                    if (visible == null) continue;
                    Comments++;
                    if (Kind != ReviewKind.Changes) view.Points.Add(visible);
                }
                else
                {
                    if (HideFormat && point.Kind == "format") continue;
                    if (Author != null && Author != (point.Author ?? "")) continue;
                    Changes++;
                    if (Kind != ReviewKind.Comments) view.Points.Add(point);
                }
            }
            return view;
        }

        private ReviewPoint MatchThread(ReviewPoint point)
        {
            bool includeRoot = (point.Author ?? "") == Author;
            if (point.Replies == null || point.Replies.Count == 0) return includeRoot ? point : null;
            var replies = point.Replies.FindAll(r => (r.Author ?? "") == Author);
            if (includeRoot && replies.Count == point.Replies.Count) return point;
            if (!includeRoot && replies.Count == 0) return null;
            string root = includeRoot ? point.CommentText : null;
            var text = new StringBuilder(root);
            foreach (var reply in replies)
            {
                if (text.Length > 0) text.Append('\n');
                text.Append("回复　").Append(reply.Text);
            }
            return new ReviewPoint {
                Paragraph = point.Paragraph, Run = point.Run,
                EndParagraph = point.EndParagraph, EndRun = point.EndRun,
                Kind = "comment", Author = Author, Resolved = point.Resolved,
                CommentText = root, Text = text.ToString(), Replies = replies
            };
        }

        internal static IEnumerable<string> Authors(ReviewManuscript source)
        {
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (var point in source.Points)
            {
                if (seen.Add(point.Author ?? "")) yield return point.Author ?? "";
                if (point.Replies == null) continue;
                foreach (var reply in point.Replies)
                    if (seen.Add(reply.Author ?? "")) yield return reply.Author ?? "";
            }
        }
    }

    internal struct ReviewRanges
    {
        private long edits, comments;

        internal static long Position(int paragraph, int run)
        {
            return ((long)paragraph << 32) | (uint)run;
        }

        private static long End(ReviewPoint point)
        {
            long start = Position(point.Paragraph, point.Run);
            if (point.Kind == "delete") return start;
            return Math.Max(start + 1, Position(point.EndParagraph, point.EndRun));
        }

        internal void Include(ReviewPoint point)
        {
            if (point.Kind == "comment") comments = Math.Max(comments, End(point));
            else edits = Math.Max(edits, End(point));
        }

        internal bool Edited(long position) { return edits > position; }
        internal bool Commented(long position) { return comments > position; }

        internal static bool Contains(ReviewPoint point, long position)
        {
            return Position(point.Paragraph, point.Run) <= position && position < End(point);
        }

        internal static List<ReviewPoint> Hits(ReviewPage page, long position, bool marker)
        {
            var results = new List<ReviewPoint>();
            int first = page.Incoming.Edited(position) || page.Incoming.Commented(position) ? 0 : page.FirstPoint;
            for (int i = first; i < page.Book.Points.Count; i++)
            {
                var point = page.Book.Points[i];
                long start = Position(point.Paragraph, point.Run);
                if (start > position) break;
                if ((marker && start == position) || End(point) > position) results.Add(point);
            }
            return results;
        }
    }
}
