using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml.Linq;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal static class ReviewMarkup
    {
        private static readonly XNamespace W = Package.W;
        private static readonly XNamespace MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        internal static readonly XName AlternateContent = MC + "AlternateContent";
        private static readonly HashSet<string> Changes = new HashSet<string>(StringComparer.Ordinal) {
            "ins", "del", "moveFrom", "moveTo", "pPrChange", "rPrChange", "sectPrChange",
            "tblPrChange", "tblPrExChange", "tblGridChange", "trPrChange", "tcPrChange",
            "cellIns", "cellDel", "cellMerge", "numberingChange"
        };

        internal static bool IsChange(string name) { return Changes.Contains(name); }
        internal static bool IsNormalNote(string type) { return string.IsNullOrEmpty(type) || type == "normal"; }
        internal static bool IsRemoved(XElement e) { return e.Name == W + "del" || e.Name == W + "moveFrom"; }

        internal static XElement Branch(XElement alternate)
        {
            return alternate.Elements(MC + "Choice").FirstOrDefault(choice =>
                    choice.Descendants().Any(n => n.Name.LocalName == "blip"))
                ?? alternate.Element(MC + "Fallback") ?? alternate.Elements(MC + "Choice").LastOrDefault();
        }

        internal static bool IsComment(XElement e)
        {
            if (e.Name.Namespace != W) return false;
            string name = e.Name.LocalName;
            return name == "commentRangeStart" || name == "commentRangeEnd" || name == "commentReference";
        }

        internal static string TextValue(XElement e)
        {
            if (e.Name == W + "t" || e.Name == Package.M + "t") return e.Value;
            if (e.Name == W + "tab" || e.Name == W + "ptab") return "\t";
            if (e.Name == W + "br" || e.Name == W + "cr") return "\n";
            if (e.Name == W + "noBreakHyphen") return "‑";
            if (e.Name == W + "softHyphen") return "\u00ad";
            return null;
        }
    }

    internal static class MathContent
    {
        private static readonly XNamespace M = Package.M;
        private static readonly XNamespace W = Package.W;

        private static bool IsMathChange(XElement node)
        {
            return ReviewMarkup.IsRemoved(node) || node.Name == W + "ins" || node.Name == W + "moveTo"
                || node.Name == W + "delText";
        }

        private static bool HasMathChange(XElement node)
        {
            foreach (var child in node.Elements())
            {
                if (IsMathChange(child)) return true;
                if (child.HasElements && HasMathChange(child)) return true;
            }
            return false;
        }

        internal static string RevisionText(XElement formula, bool original = false)
        {
            if (!HasMathChange(formula)) return LinearText(formula);
            var result = new XElement(formula);
            foreach (var mark in result.Descendants().Where(IsMathChange).Reverse().ToList())
            {
                if (mark.Name == W + "delText")
                {
                    if (original) mark.Name = W + "t";
                    else mark.Remove();
                }
                else if (ReviewMarkup.IsRemoved(mark) != original) mark.Remove();
                else mark.ReplaceWith(mark.Nodes().ToList());
            }
            return LinearText(result);
        }

        private static string Property(XElement owner, string name, string fallback)
        {
            var props = owner.Element(M + (owner.Name.LocalName + "Pr"));
            var property = props == null ? null : props.Element(M + name);
            return property == null ? fallback : (string)property.Attribute(M + "val") ?? fallback;
        }

        private static string Script(XElement owner, string name, string symbol)
        {
            string text = LinearText(owner.Element(M + name));
            return text.Length == 0 ? "" : symbol + "(" + text + ")";
        }

        internal static string LinearText(XElement node)
        {
            if (node == null) return "";
            XName name = node.Name;
            if (name == W + "del" || name == W + "moveFrom" ||
                name.LocalName.EndsWith("Pr", StringComparison.Ordinal) ||
                name.LocalName.EndsWith("Change", StringComparison.Ordinal)) return "";
            if (name == M + "t" || name == W + "t") return node.Value;
            if (name.Namespace == M)
            {
                switch (name.LocalName)
                {
                    case "f":
                        return "(" + LinearText(node.Element(M + "num")) + ")/(" + LinearText(node.Element(M + "den")) + ")";
                    case "sSub":
                    case "sSup":
                    case "sSubSup":
                    case "sPre":
                        string operand = LinearText(node.Element(M + "e"));
                        if (operand.Length > 1) operand = "(" + operand + ")";
                        string indices = Script(node, "sub", "_") + Script(node, "sup", "^");
                        return name.LocalName == "sPre" ? indices + operand : operand + indices;
                    case "rad":
                        string degree = LinearText(node.Element(M + "deg"));
                        string radicand = LinearText(node.Element(M + "e"));
                        return degree.Length == 0 ? "sqrt(" + radicand + ")" : "root(" + degree + "," + radicand + ")";
                    case "nary":
                        return Property(node, "chr", "∫") + Script(node, "sub", "_") + Script(node, "sup", "^") +
                            "(" + LinearText(node.Element(M + "e")) + ")";
                    case "bar":
                    case "acc":
                        return Property(node, "chr", name.LocalName == "bar" ? "¯" : "̂") + "(" + LinearText(node.Element(M + "e")) + ")";
                    case "d":
                        return Property(node, "begChr", "(") + string.Join(Property(node, "sepChr", "|"), node.Elements(M + "e").Select(LinearText)) + Property(node, "endChr", ")");
                    case "mr": return string.Join(", ", node.Elements(M + "e").Select(LinearText));
                    case "m": return "[" + string.Join("; ", node.Elements(M + "mr").Select(LinearText)) + "]";
                    case "eqArr": return string.Join("\n", node.Elements(M + "e").Select(LinearText));
                    case "limLow":
                    case "limUpp":
                        return LinearText(node.Element(M + "e")) + Script(node, "lim", name.LocalName == "limLow" ? "_" : "^");
                }
            }
            return string.Concat(node.Elements().Select(LinearText));
        }
    }

    internal sealed class ReviewComments
    {
        private static readonly XNamespace W = Package.W;
        private static readonly XNamespace W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
        private static readonly XNamespace W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

        private readonly Dictionary<string, Comment> comments = new Dictionary<string, Comment>(StringComparer.Ordinal);
        private readonly HashSet<string> active = new HashSet<string>(StringComparer.Ordinal);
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
                CollectParagraphs(entry, comment, byParagraph, text, ref first, false);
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

        private void CollectParagraphs(XElement container, Comment comment, Dictionary<string, Comment> byParagraph,
            StringBuilder text, ref bool first, bool insideRemoved)
        {
            foreach (var child in container.Elements())
            {
                bool removed = insideRemoved || ReviewMarkup.IsRemoved(child);
                if (child.Name == W + "p")
                {
                    string paragraphId = (string)child.Attribute(W14 + "paraId");
                    if (!string.IsNullOrEmpty(paragraphId)) byParagraph[paragraphId] = comment;
                    if (!removed)
                    {
                        if (!first) text.Append('\n');
                        first = false;
                        AppendText(child, text);
                    }
                    if (child.HasElements) CollectParagraphs(child, comment, byParagraph, text, ref first, removed);
                }
                else if (child.HasElements)
                {
                    CollectParagraphs(child, comment, byParagraph, text, ref first, removed);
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
            if (comment.Parent != null)
            {
                var seen = new HashSet<Comment>();
                while (comment.Parent != null && seen.Add(comment)) comment = comment.Parent;
            }
            var point = new ReviewPoint {
                Kind = "comment", Author = comment.Author,
                CommentText = comment.Text, Resolved = comment.Resolved, Replies = new List<ReviewReply>()
            };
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

    internal sealed class ReviewReader
    {
        private static readonly XNamespace W = Package.W;
        private readonly Package package;
        private readonly CancellationToken cancel;
        private readonly ReviewManuscript book = new ReviewManuscript();
        private readonly Numbering numbering;
        private readonly ReviewComments comments;
        private readonly Dictionary<XElement, string> replacements = new Dictionary<XElement, string>();
        private readonly Dictionary<XElement, string> pendingDeletions = new Dictionary<XElement, string>();
        private readonly HashSet<string> headerReferences = new HashSet<string>(StringComparer.Ordinal);
        private readonly HashSet<string> removedNotes = new HashSet<string>(StringComparer.Ordinal);
        private readonly HashSet<string> retainedNotes = new HashSet<string>(StringComparer.Ordinal);
        private readonly Dictionary<ZipArchiveEntry, ReviewImage> images = new Dictionary<ZipArchiveEntry, ReviewImage>();
        private string currentPart;
        private ReviewParagraph paragraph;
        private bool joinNext;
        private XElement runProperties;

        private ReviewReader(Package package, CancellationToken cancel)
        {
            this.package = package;
            this.cancel = cancel;
            comments = new ReviewComments(package, cancel);
            numbering = new Numbering(package);
        }

        public static ReviewManuscript Read(string path, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var package = new Package(path);
            try
            {
                var result = ReadPackage(package, token);
                if (result.MediaPackage == null) package.Dispose();
                return result;
            }
            catch { package.Dispose(); throw; }
        }

        internal static ReviewManuscript ReadPackage(Package package, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var reader = new ReviewReader(package, token);
            reader.currentPart = Package.MainPart;
            reader.ReadBlocks(package.BodyBlocks(token), false);
            foreach (string part in package.RelatedStories(reader.headerReferences))
                reader.ReadStory(part);
            token.ThrowIfCancellationRequested();
            reader.book.Complete(token);
            return reader.book;
        }

        private void BeginStory()
        {
            paragraph = null;
            joinNext = false;
            comments.BeginStory();
        }

        private void ReadStory(string part)
        {
            cancel.ThrowIfCancellationRequested();
            currentPart = part;
            var root = package.Xml(part, true);
            if (root.Name != W + "footnotes" && root.Name != W + "endnotes")
            {
                BeginStory();
                ReadBlocks(root.Elements(), false);
                return;
            }
            foreach (var note in root.Elements())
            {
                if (!ReviewMarkup.IsNormalNote(Package.Val(note, "type"))) continue;
                string id = Package.Val(note, "id");
                string key = note.Name.LocalName + id;
                if (removedNotes.Contains(key) && !retainedNotes.Contains(key)) continue;
                BeginStory();
                int start = book.Paragraphs.Count;
                int firstPoint = book.Points.Count;
                ReadBlocks(note.Elements(), false);
                if (book.Paragraphs.Count == start) continue;
                book.Paragraphs[start].Runs.Insert(0, new ReviewRun { Text = "[注" + id + "] " });
                for (int i = firstPoint; i < book.Points.Count; i++)
                {
                    if (book.Points[i].Paragraph == start) book.Points[i].Run++;
                    if (book.Points[i].EndParagraph == start) book.Points[i].EndRun++;
                }
            }
        }

        private void NewParagraph(bool table)
        {
            paragraph = new ReviewParagraph { InTable = table };
            book.Paragraphs.Add(paragraph);
        }

        private void AddText(string text, bool changed)
        {
            if (text.Length == 0) return;
            var run = new ReviewRun { Text = text, Changed = changed, Commented = comments.InRange };
            if (runProperties != null)
            {
                run.Bold = Enabled(runProperties.Element(W + "b"));
                run.Italic = Enabled(runProperties.Element(W + "i"));
                string alignment = Package.Val(runProperties.Element(W + "vertAlign"));
                run.Superscript = alignment == "superscript";
                run.Subscript = alignment == "subscript";
            }
            paragraph.Runs.Add(run);
        }

        private static bool Enabled(XElement property)
        {
            if (property == null) return false;
            string value = Package.Val(property);
            return value != "0" && value != "false" && value != "off";
        }

        private ReviewPoint AddPoint(XElement source, string kind)
        {
            var point = new ReviewPoint { Kind = kind, Author = Package.Val(source, "author"), Text = "" };
            AddPoint(point);
            return point;
        }

        private void AddPoint(ReviewPoint point)
        {
            point.Paragraph = book.Paragraphs.Count - 1;
            point.Run = paragraph.Runs.Count;
            book.Points.Add(point);
        }

        private void Finish(ReviewPoint point)
        {
            if (point != null) point.EndAt(book.Paragraphs.Count - 1, paragraph.Runs.Count);
        }

        private void Finish(int first, int limit)
        {
            for (int i = first; i < limit; i++) Finish(book.Points[i]);
        }

        private void DeleteAt(XElement source, XElement removedContainer = null)
        {
            DeleteAtText(source, removedContainer == null ? ReadRemoved(source) : ReadRemoved(removedContainer));
        }

        private void DeleteAtText(XElement source, string before)
        {
            var point = AddPoint(source, "delete");
            point.Before = before;
            paragraph.Runs.Add(new ReviewRun());
            Finish(point);
        }

        private string ReadRemoved(XElement source)
        {
            var text = new StringBuilder();
            AppendRemoved(source, text);
            return text.ToString();
        }

        private void AppendRemoved(XElement source, StringBuilder text)
        {
            bool block = false, cell = false;
            foreach (var e in source.Elements())
            {
                cancel.ThrowIfCancellationRequested();
                if (ReviewMarkup.IsComment(e)) CommentMark(e);
                else if (e.Name == W + "footnoteReference" || e.Name == W + "endnoteReference")
                    removedNotes.Add(e.Name.LocalName.Replace("Reference", "") + Package.Val(e, "id"));
                else if (e.Name == ReviewMarkup.AlternateContent)
                {
                    var branch = ReviewMarkup.Branch(e);
                    if (branch != null) AppendRemoved(branch, text);
                }
                else if (text == null || e.Name == W + "ins" || e.Name == W + "moveTo"
                    || (e.Name == W + "tc" && HasChildProperty(e, "tcPr", "cellIns"))
                    || (e.Name == W + "tr" && HasChildProperty(e, "trPr", "ins")))
                {
                    if (e.HasElements) AppendRemoved(e, null);
                }
                else if (e.Name == W + "delText") text.Append(e.Value);
                else if (e.Name.Namespace == W && e.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal)) continue;
                else if (e.Name.Namespace == Package.M && e.HasElements)
                {
                    VisitFormulaComments(e);
                    text.Append(MathContent.RevisionText(e, true));
                }
                else
                {
                    string value = ReviewMarkup.TextValue(e);
                    if (value != null) { text.Append(value); continue; }
                    if (e.Name == W + "p" || e.Name == W + "tr" || e.Name == W + "tbl")
                    {
                        if (block) text.Append('\n');
                        block = true;
                    }
                    else if (e.Name == W + "tc")
                    {
                        if (cell) text.Append('\t');
                        cell = true;
                    }
                    if (e.HasElements) AppendRemoved(e, text);
                }
            }
        }

        private void VisitFormulaComments(XElement container)
        {
            foreach (var child in container.Elements())
            {
                if (ReviewMarkup.IsComment(child)) CommentMark(child);
                else if (child.HasElements) VisitFormulaComments(child);
            }
        }

        private static bool HasChildProperty(XElement container, string propName, string markerName)
        {
            var props = container.Element(W + propName);
            return props != null && props.Element(W + markerName) != null;
        }

        private void ReadSectionReferences(XElement section)
        {
            if (section == null) return;
            foreach (var reference in section.Elements())
            {
                if (reference.Name != W + "headerReference" && reference.Name != W + "footerReference") continue;
                string id = (string)reference.Attribute(Package.R + "id");
                if (id != null) headerReferences.Add(id);
            }
        }

        private void CommentMark(XElement mark)
        {
            var point = comments.Mark(mark, book.Paragraphs.Count - 1, paragraph.Runs.Count);
            if (point != null) AddPoint(point);
        }

        // Fast direct scan for tracked property changes without LINQ iterator/closure allocations.
        private void CollectPropertyChanges(XElement parent, Action<XElement> onMatch)
        {
            foreach (var child in parent.Elements())
            {
                if (child.Name.Namespace == W)
                {
                    string local = child.Name.LocalName;
                    if (local.EndsWith("Change", StringComparison.Ordinal))
                    {
                        onMatch(child);
                        continue;
                    }
                    if (local == "cellMerge") onMatch(child);
                }
                if (child.HasElements) CollectPropertyChanges(child, onMatch);
            }
        }

        private bool AddFormatChanges(XElement props)
        {
            bool found = false;
            CollectPropertyChanges(props, mark => { AddPoint(mark, "format"); found = true; });
            return found;
        }

        private static bool HasSurvivingContent(XElement container)
        {
            foreach (var child in container.Elements())
            {
                if (ReviewMarkup.IsRemoved(child)) continue;
                if (child.Name == W + "t" || child.Name == Package.M + "t"
                    || child.Name.LocalName == "blip" || child.Name.LocalName == "imagedata") return true;
                if (child.HasElements && HasSurvivingContent(child)) return true;
            }
            return false;
        }

        private static bool HasFormulaMarks(XElement container)
        {
            foreach (var child in container.Elements())
            {
                if (ReviewMarkup.IsComment(child) || (child.Name.Namespace == W && ReviewMarkup.IsChange(child.Name.LocalName)))
                    return true;
                if (child.HasElements && HasFormulaMarks(child)) return true;
            }
            return false;
        }

        private void ReadBlocks(IEnumerable<XElement> blocks, bool changed)
        {
            List<ReviewPoint> tableChanges = null;
            foreach (var e in blocks)
            {
                cancel.ThrowIfCancellationRequested();
                if (e.Name == W + "p") ReadParagraph(e, changed, false);
                else if (e.Name == ReviewMarkup.AlternateContent)
                {
                    var branch = ReviewMarkup.Branch(e);
                    if (branch != null) ReadBlocks(branch.Elements(), changed);
                }
                else if (e.Name == W + "tbl")
                {
                    joinNext = false;
                    ReadBlocks(e.Elements(), changed);
                    joinNext = false;
                }
                else if (e.Name == W + "tr") ReadRow(e, changed);
                else if (ReviewMarkup.IsRemoved(e))
                {
                    NewParagraph(false);
                    DeleteAt(e);
                    joinNext = false;
                }
                else if (e.Name == W + "ins" || e.Name == W + "moveTo")
                {
                    int start = book.Paragraphs.Count;
                    joinNext = false;
                    ReadBlocks(e.Elements(), true);
                    if (start == book.Paragraphs.Count) NewParagraph(false);
                    var point = new ReviewPoint {
                        Paragraph = start, Run = 0,
                        Kind = e.Name == W + "ins" ? "insert" : "move",
                        Author = Package.Val(e, "author"), Text = ""
                    };
                    Finish(point);
                    book.Points.Add(point);
                }
                else if (e.Name == W + "sdt" || e.Name == W + "sdtContent" || e.Name == W + "customXml") ReadBlocks(e.Elements(), changed);
                else if (ReviewMarkup.IsComment(e))
                {
                    if (paragraph == null) NewParagraph(false);
                    CommentMark(e);
                }
                else if (e.Name == W + "tblPr" || e.Name == W + "tblGrid" || e.Name == W + "sectPr")
                {
                    bool isSection = e.Name == W + "sectPr";
                    if (isSection) ReadSectionReferences(e);
                    CollectPropertyChanges(e, mark =>
                    {
                        if (!isSection || paragraph == null) NewParagraph(!isSection);
                        var point = AddPoint(mark, "format");
                        if (!isSection)
                        {
                            if (tableChanges == null) tableChanges = new List<ReviewPoint>();
                            tableChanges.Add(point);
                        }
                    });
                }
            }
            if (tableChanges != null) foreach (var point in tableChanges) Finish(point);
        }

        private void ReadRow(XElement row, bool changed)
        {
            NewParagraph(true);
            joinNext = false;
            ReadRowContent(row, changed);
            joinNext = false;
        }

        private void ReadRowContent(XElement row, bool changed)
        {
            int firstMark = book.Points.Count;
            var tableProperties = row.Element(W + "tblPrEx");
            if (tableProperties != null) AddFormatChanges(tableProperties);
            var props = row.Element(W + "trPr");
            if (props != null)
            {
                var removed = props.Elements().FirstOrDefault(ReviewMarkup.IsRemoved);
                if (removed != null) { DeleteAt(removed, row); return; }
                var added = props.Element(W + "ins");
                if (added != null) { AddPoint(added, "insert"); changed = true; }
                AddFormatChanges(props);
            }
            bool first = true;
            int markLimit = book.Points.Count;
            ReadCells(row, changed, ref first);
            Finish(firstMark, markLimit);
        }

        private void ReadCells(XElement container, bool changed, ref bool first)
        {
            foreach (var cell in container.Elements())
            {
                cancel.ThrowIfCancellationRequested();
                if (cell.Name == ReviewMarkup.AlternateContent)
                {
                    var branch = ReviewMarkup.Branch(cell);
                    if (branch != null) ReadCells(branch, changed, ref first);
                    continue;
                }
                if (ReviewMarkup.IsRemoved(cell)) { DeleteAt(cell); continue; }
                if (ReviewMarkup.IsComment(cell)) { CommentMark(cell); continue; }
                if (cell.Name != W + "tc")
                {
                    if (cell.Name == W + "trPr" || cell.Name == W + "tblPrEx" || cell.Name == W + "sdtPr") continue;
                    bool inserted = cell.Name == W + "ins" || cell.Name == W + "moveTo";
                    var point = inserted ? AddPoint(cell, cell.Name == W + "ins" ? "insert" : "move") : null;
                    ReadCells(cell, changed || inserted, ref first);
                    Finish(point);
                    continue;
                }
                if (!first) AddText("\t", changed);
                first = false;
                var cellProps = cell.Element(W + "tcPr");
                bool cellChanged = changed;
                int firstMark = book.Points.Count;
                if (cellProps != null)
                {
                    var del = cellProps.Element(W + "cellDel");
                    if (del != null) { DeleteAt(del, cell); continue; }
                    var ins = cellProps.Element(W + "cellIns");
                    if (ins != null) { AddPoint(ins, "insert"); cellChanged = true; }
                    AddFormatChanges(cellProps);
                }
                bool firstLine = true;
                int markLimit = book.Points.Count;
                ReadCellBlocks(cell, cellChanged, ref firstLine);
                Finish(firstMark, markLimit);
                joinNext = false;
            }
        }

        private void ReadCellBlocks(XElement container, bool changed, ref bool firstLine)
        {
            foreach (var child in container.Elements())
            {
                cancel.ThrowIfCancellationRequested();
                if (child.Name == ReviewMarkup.AlternateContent)
                {
                    var branch = ReviewMarkup.Branch(child);
                    if (branch != null) ReadCellBlocks(branch, changed, ref firstLine);
                    continue;
                }
                if (child.Name == W + "tcPr" || child.Name == W + "tblPr" || child.Name == W + "sdtPr") continue;
                if (ReviewMarkup.IsRemoved(child)) { DeleteAt(child); continue; }
                if (ReviewMarkup.IsComment(child)) { CommentMark(child); continue; }
                if (child.Name == W + "p" || child.Name == W + "tr")
                {
                    if (!firstLine && !joinNext) AddText("\n", changed);
                    firstLine = false;
                    if (child.Name == W + "p") ReadParagraph(child, changed, true);
                    else ReadRowContent(child, changed);
                    continue;
                }
                bool inserted = child.Name == W + "ins" || child.Name == W + "moveTo";
                var point = inserted ? AddPoint(child, child.Name == W + "ins" ? "insert" : "move") : null;
                ReadCellBlocks(child, changed || inserted, ref firstLine);
                Finish(point);
            }
        }

        private void ReadParagraph(XElement e, bool changed, bool inRow)
        {
            var props = e.Element(W + "pPr");
            if (props != null) ReadSectionReferences(props.Element(W + "sectPr"));
            XElement end = null;
            if (props != null)
            {
                var pRPr = props.Element(W + "rPr");
                if (pRPr != null)
                {
                    foreach (var n in pRPr.Elements())
                    {
                        if (ReviewMarkup.IsRemoved(n) || n.Name == W + "ins" || n.Name == W + "moveTo")
                        {
                            end = n;
                            break;
                        }
                    }
                }
            }
            bool continuing = joinNext;
            if (!inRow && (!continuing || paragraph == null)) NewParagraph(false);
            joinNext = end != null && ReviewMarkup.IsRemoved(end);
            bool emptyDeleted = joinNext && !HasSurvivingContent(e);
            if (props != null && (!continuing || inRow))
            {
                if (!inRow) paragraph.HeadingLevel = numbering.Heading(props);
                if (!emptyDeleted) AddText(numbering.Next(props), changed);
            }
            int firstMark = book.Points.Count;
            if (props != null) AddFormatChanges(props);
            int markLimit = book.Points.Count;
            foreach (var n in e.Elements())
                if (n != props) Inline(n, changed);
            Finish(firstMark, markLimit);
            if (end != null && !emptyDeleted)
            {
                if (ReviewMarkup.IsRemoved(end)) DeleteAt(end);
                else
                {
                    var point = AddPoint(end, end.Name == W + "moveTo" ? "move" : "insert");
                    paragraph.Runs.Add(new ReviewRun { Changed = true });
                    Finish(point);
                }
            }
            else if (emptyDeleted)
            {
                if (paragraph.Runs.Count == 0) DeleteAt(end);
                joinNext = continuing;
            }
        }

        private static bool IsTransparentInlineMark(XElement e)
        {
            if (ReviewMarkup.IsComment(e)) return true;
            if (e.Name.Namespace != W) return false;
            switch (e.Name.LocalName)
            {
                case "bookmarkStart":
                case "bookmarkEnd":
                case "proofErr":
                case "permStart":
                case "permEnd":
                case "lastRenderedPageBreak":
                case "moveFromRangeStart":
                case "moveFromRangeEnd":
                case "moveToRangeStart":
                case "moveToRangeEnd":
                    return true;
                default:
                    return false;
            }
        }

        private void HandleInlineRemoved(XElement e)
        {
            if (e.Name != W + "del")
            {
                DeleteAt(e);
                return;
            }
            string prefix;
            string removed;
            if (pendingDeletions.TryGetValue(e, out prefix))
            {
                pendingDeletions.Remove(e);
                removed = prefix + ReadRemoved(e);
            }
            else
            {
                removed = ReadRemoved(e);
            }
            string author = Package.Val(e, "author");
            foreach (var other in e.ElementsAfterSelf())
            {
                if (IsTransparentInlineMark(other)) continue;
                if (other.Name == W + "del" && Package.Val(other, "author") == author && !pendingDeletions.ContainsKey(other))
                {
                    pendingDeletions.Add(other, removed);
                    return;
                }
                if (other.Name == W + "ins" && Package.Val(other, "author") == author && !replacements.ContainsKey(other))
                {
                    replacements.Add(other, removed);
                    return;
                }
                DeleteAtText(e, removed);
                return;
            }
            DeleteAtText(e, removed);
        }

        private void Inline(XElement e, bool changed, bool inFormula = false)
        {
            cancel.ThrowIfCancellationRequested();
            if (e.Name == W + "r")
            {
                var props = e.Element(W + "rPr");
                int firstMark = book.Points.Count;
                if (props != null && AddFormatChanges(props)) changed = true;
                int markLimit = book.Points.Count;
                var outerProperties = runProperties;
                runProperties = props;
                foreach (var child in e.Elements())
                    if (child != props) Inline(child, changed, inFormula);
                runProperties = outerProperties;
                Finish(firstMark, markLimit);
                return;
            }
            string value = ReviewMarkup.TextValue(e);
            if (value != null) { AddText(value, changed); return; }
            if (ReviewMarkup.IsComment(e)) { CommentMark(e); return; }
            if (ReviewMarkup.IsRemoved(e))
            {
                HandleInlineRemoved(e);
                return;
            }
            ReviewPoint change = null;
            if (e.Name == W + "ins" || e.Name == W + "moveTo")
            {
                string before;
                if (replacements.TryGetValue(e, out before))
                {
                    replacements.Remove(e);
                    change = AddPoint(e, "replace");
                    change.Before = before;
                }
                else change = AddPoint(e, e.Name == W + "moveTo" ? "move" : "insert");
                if (inFormula) change.AfterOverride = MathContent.RevisionText(e);
                changed = true;
            }
            else if (e.Name == W + "rPr" || e.Name == W + "pPr" || e.Name == W + "sdtPr" || e.Name == W + "sdtEndPr"
                || e.Name == W + "delText" || e.Name == W + "delInstrText" || e.Name == W + "instrText") return;
            else if (e.Name == Package.M + "oMath")
            {
                ReadFormula(e, changed); return;
            }
            else if (e.Name == W + "footnoteReference" || e.Name == W + "endnoteReference")
            {
                string id = Package.Val(e, "id");
                retainedNotes.Add(e.Name.LocalName.Replace("Reference", "") + id);
                AddText("[注" + id + "]", changed); return;
            }
            else if (e.Name.LocalName == "blip" || e.Name.LocalName == "imagedata")
            {
                AddImage(e, changed); return;
            }
            else if (e.Name == ReviewMarkup.AlternateContent)
            {
                var branch = ReviewMarkup.Branch(e);
                if (branch != null) Inline(branch, changed, inFormula);
                return;
            }
            foreach (var child in e.Elements()) Inline(child, changed, inFormula);
            Finish(change);
        }

        private void ReadFormula(XElement formula, bool changed)
        {
            if (!HasFormulaMarks(formula))
            {
                AddText(MathContent.LinearText(formula), changed); return;
            }
            string linear = MathContent.RevisionText(formula);
            int start = paragraph.Runs.Count;
            foreach (var child in formula.Elements()) Inline(child, changed, true);
            int position = 0;
            for (int i = start; i < paragraph.Runs.Count; i++)
            {
                var run = paragraph.Runs[i];
                if (run.Text.Length == 0) continue;
                int offset = linear.IndexOf(run.Text, position, StringComparison.Ordinal);
                if (offset < 0)
                {
                    for (int j = start; j < paragraph.Runs.Count; j++) paragraph.Runs[j].Text = "";
                    AddText(linear, true); return;
                }
                string prefix = linear.Substring(position, offset - position);
                position = offset + run.Text.Length;
                run.Text = prefix + run.Text;
            }
            if (position < linear.Length) AddText(linear.Substring(position), changed);
        }

        private void AddImage(XElement image, bool changed)
        {
            string id = (string)image.Attribute(Package.R + (image.Name.LocalName == "blip" ? "embed" : "id"));
            var entry = id == null ? null : package.RelatedEntry(currentPart, id);
            ReviewImage source = null;
            if (entry != null && entry.Length > 0 && entry.Length <= int.MaxValue && !images.TryGetValue(entry, out source))
            {
                book.MediaPackage = package;
                source = new ReviewImage(package, entry);
                images.Add(entry, source);
            }
            var run = new ReviewRun { Source = source, Text = "[图片]", Changed = changed, Commented = comments.InRange };
            var drawing = image.Ancestors().FirstOrDefault(e => e.Name.LocalName == "inline" || e.Name.LocalName == "anchor");
            if (drawing != null)
            {
                var extent = drawing.Elements().FirstOrDefault(e => e.Name.LocalName == "extent");
                long width, height;
                if (extent != null && long.TryParse((string)extent.Attribute("cx"), out width)
                    && long.TryParse((string)extent.Attribute("cy"), out height) && width > 0 && height > 0)
                {
                    run.ImageWidth = width / 9525.0;
                    run.ImageHeight = height / 9525.0;
                }
            }
            if (run.ImageWidth <= 0 || run.ImageHeight <= 0)
            {
                var shape = image.Ancestors().FirstOrDefault(e => e.Name.LocalName == "shape");
                double width, height;
                if (shape != null && TryReadVmlSize((string)shape.Attribute("style"), out width, out height))
                {
                    run.ImageWidth = width;
                    run.ImageHeight = height;
                }
            }
            paragraph.Runs.Add(run);
        }

        private static bool TryReadVmlSize(string style, out double width, out double height)
        {
            width = 0;
            height = 0;
            if (string.IsNullOrEmpty(style)) return false;
            string[] parts = style.Split(';');
            for (int i = 0; i < parts.Length; i++)
            {
                string part = parts[i];
                int colon = part.IndexOf(':');
                if (colon <= 0) continue;
                string key = part.Substring(0, colon).Trim();
                bool isWidth = string.Equals(key, "width", StringComparison.OrdinalIgnoreCase);
                bool isHeight = !isWidth && string.Equals(key, "height", StringComparison.OrdinalIgnoreCase);
                if (!isWidth && !isHeight) continue;
                double pixels;
                if (!TryParseCssLength(part.Substring(colon + 1).Trim(), out pixels)) continue;
                if (isWidth) width = pixels;
                else height = pixels;
            }
            return width > 0 && height > 0;
        }

        private static bool TryParseCssLength(string value, out double pixels)
        {
            pixels = 0;
            if (string.IsNullOrEmpty(value)) return false;
            int split = 0;
            while (split < value.Length)
            {
                char c = value[split];
                if ((c >= '0' && c <= '9') || c == '.' || c == '+' || c == '-') split++;
                else break;
            }
            if (split == 0) return false;
            double number;
            if (!double.TryParse(value.Substring(0, split), NumberStyles.Float, CultureInfo.InvariantCulture, out number) || number <= 0)
                return false;
            string unit = value.Substring(split).Trim().ToLowerInvariant();
            if (unit.Length == 0 || unit == "px") { pixels = number; return true; }
            if (unit == "pt") { pixels = number * (96.0 / 72.0); return true; }
            if (unit == "in") { pixels = number * 96.0; return true; }
            if (unit == "cm") { pixels = number * (96.0 / 2.54); return true; }
            if (unit == "mm") { pixels = number * (96.0 / 25.4); return true; }
            return false;
        }
    }
}
