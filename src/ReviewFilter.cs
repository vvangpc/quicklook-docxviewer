using System;
using System.Collections.Generic;
using System.Text;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal enum ReviewKind { All, Comments, Changes }

    // One instance per preview. The visible book borrows paragraphs but never
    // takes ownership of the source document's media or changes its annotations.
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

        // A reply may belong to the selected author even if the parent does not.
        // Keep the original anchor, without disclosing the other authors' opinions.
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
}
