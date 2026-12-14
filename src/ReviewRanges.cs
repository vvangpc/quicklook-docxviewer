using System;
using System.Collections.Generic;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // Sorted starts let us paint unions of ranges with just two running end positions.
    // A page snapshots this state before its first paragraph, including long comments
    // that began on another page. Only a click or hover needs the individual overlaps.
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
