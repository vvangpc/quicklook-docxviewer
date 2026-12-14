using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml.Linq;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // A thread is attached once per manuscript. The ranges it highlights are local
    // to the current story and may overlap or span multiple paragraphs.
    internal sealed class ReviewComments
    {
        private static readonly XNamespace W = Package.W;
        private static readonly XNamespace W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
        private static readonly XNamespace W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
        private readonly Dictionary<string, Comment> comments = new Dictionary<string, Comment>();
        private readonly HashSet<string> active = new HashSet<string>();
        private readonly Package package;
        private readonly CancellationToken cancel;
        private bool loaded;

        private sealed class Comment
        {
            internal string Author, Text;
            internal bool Resolved;
            internal Comment Parent;
            internal ReviewPoint Point;
            internal readonly List<Comment> Replies = new List<Comment>();
        }

        internal ReviewComments(Package package, CancellationToken cancel)
        {
            this.package = package;
            this.cancel = cancel;
        }

        internal bool InRange { get { return active.Count > 0; } }
        internal void BeginStory() { active.Clear(); }

        private void Load()
        {
            loaded = true;
            var root = package.Xml("word/comments.xml");
            if (root == null) return;
            var byParagraph = new Dictionary<string, Comment>(StringComparer.OrdinalIgnoreCase);
            foreach (var entry in root.Elements(W + "comment"))
            {
                cancel.ThrowIfCancellationRequested();
                string id = Package.Val(entry, "id");
                if (id.Length == 0) continue;
                var comment = new Comment { Author = Package.Val(entry, "author") };
                var text = new StringBuilder();
                bool first = true;
                foreach (var p in entry.Descendants(W + "p"))
                {
                    string paragraphId = (string)p.Attribute(W14 + "paraId");
                    if (!string.IsNullOrEmpty(paragraphId)) byParagraph[paragraphId] = comment;
                    if (p.Ancestors().Any(ReviewMarkup.IsRemoved)) continue;
                    if (!first) text.Append('\n');
                    first = false;
                    AppendText(p, text);
                }
                comment.Text = text.ToString();
                comments[id] = comment;
            }
            var extended = package.Xml("word/commentsExtended.xml");
            if (extended == null) return;
            foreach (var e in extended.Elements())
            {
                cancel.ThrowIfCancellationRequested();
                Comment reply, parent;
                if (!byParagraph.TryGetValue((string)e.Attribute(W15 + "paraId") ?? "", out reply)) continue;
                string done = (string)e.Attribute(W15 + "done");
                reply.Resolved |= done == "1" || string.Equals(done, "true", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(done, "on", StringComparison.OrdinalIgnoreCase);
                if (byParagraph.TryGetValue((string)e.Attribute(W15 + "paraIdParent") ?? "", out parent) &&
                    parent != reply && reply.Parent == null)
                {
                    reply.Parent = parent;
                    parent.Replies.Add(reply);
                }
            }
        }

        private void AppendText(XElement container, StringBuilder text)
        {
            foreach (var child in container.Elements())
            {
                if (ReviewMarkup.IsRemoved(child) || child.Name == W + "p" || child.Name == W + "pPr"
                    || child.Name == W + "rPr" || child.Name == W + "sdtPr") continue;
                if (child.Name == Package.M + "oMath") text.Append(MathContent.RevisionText(child));
                else if (child.Name == ReviewMarkup.AlternateContent)
                {
                    var branch = ReviewMarkup.Branch(child);
                    if (branch != null) AppendText(branch, text);
                }
                else if (child.HasElements) AppendText(child, text);
                else text.Append(ReviewMarkup.TextValue(child));
            }
        }

        internal ReviewPoint Mark(XElement mark, int paragraph, int run)
        {
            if (!loaded) Load();
            string id = Package.Val(mark, "id");
            Comment comment;
            if (!comments.TryGetValue(id, out comment)) return null;
            if (mark.Name == W + "commentRangeEnd" && active.Remove(id))
                comment.Point.EndAt(paragraph, run);
            if (comment.Point != null) return null;
            if (mark.Name == W + "commentRangeStart") active.Add(id);
            // Some files anchor both replies and their parent, sometimes reply first.
            // Associate every member with one point, preserving the first range.
            if (comment.Parent != null)
            {
                var seen = new HashSet<Comment>();
                while (comment.Parent != null && seen.Add(comment)) comment = comment.Parent;
            }
            var point = new ReviewPoint { Kind = "comment", Author = comment.Author,
                CommentText = comment.Text, Resolved = comment.Resolved, Replies = new List<ReviewReply>() };
            comment.Point = point;
            point.Text = ThreadText(comment, point);
            return point;
        }

        private string ThreadText(Comment root, ReviewPoint point)
        {
            if (root.Replies.Count == 0) return root.Text;
            var lines = new List<string> { root.Text };
            var visited = new HashSet<Comment> { root };
            var pending = new Stack<Comment>();
            pending.Push(root);
            while (pending.Count > 0)
            {
                cancel.ThrowIfCancellationRequested();
                var current = pending.Pop();
                if (current != root)
                {
                    current.Point = point;
                    point.Replies.Add(new ReviewReply { Author = current.Author, Text = current.Text });
                    lines.Add(current.Author + "：" + current.Text);
                }
                for (int i = current.Replies.Count - 1; i >= 0; i--)
                    if (visited.Add(current.Replies[i])) pending.Push(current.Replies[i]);
            }
            return string.Join("\n", lines);
        }
    }
}
