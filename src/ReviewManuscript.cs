using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class ReviewManuscript : IDisposable
    {
        public readonly List<ReviewParagraph> Paragraphs;
        public readonly List<ReviewPoint> Points = new List<ReviewPoint>();
        internal ReviewMediaStore Media;

        internal ReviewManuscript() : this(new List<ReviewParagraph>()) { }
        internal ReviewManuscript(List<ReviewParagraph> paragraphs) { Paragraphs = paragraphs; }

        // Structural revisions may be discovered after the first run in a block.
        // Preserve insertion order for points that share the exact same position.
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

        public void Dispose() { if (Media != null) Media.Dispose(); }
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
}
