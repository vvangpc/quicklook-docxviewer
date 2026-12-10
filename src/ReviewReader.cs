using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Xml.Linq;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class ReviewManuscript : IDisposable
    {
        public readonly List<ReviewParagraph> Paragraphs = new List<ReviewParagraph>();
        public readonly List<ReviewPoint> Points = new List<ReviewPoint>();
        internal ReviewMediaStore Media;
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
        public string Kind, Author, Text;
    }

    internal sealed class ReviewReader
    {
        private static readonly XNamespace W = Package.W;
        private static readonly XNamespace W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
        private static readonly XNamespace W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
        private readonly Package package;
        private readonly CancellationToken cancel;
        private readonly ReviewManuscript book = new ReviewManuscript();
        private readonly Numbering numbering;
        private readonly Dictionary<string, ReviewComment> comments = new Dictionary<string, ReviewComment>();
        private readonly HashSet<string> anchored = new HashSet<string>();
        private readonly HashSet<string> active = new HashSet<string>();
        private readonly HashSet<string> headerReferences = new HashSet<string>();
        private readonly HashSet<string> removedNotes = new HashSet<string>();
        private readonly HashSet<string> retainedNotes = new HashSet<string>();
        private readonly Dictionary<string, ReviewImage> images = new Dictionary<string, ReviewImage>();
        private readonly string path;
        private readonly long fileLength;
        private readonly DateTime fileWriteTime;
        private Dictionary<string, string> relationships;
        private ReviewParagraph paragraph;
        private bool joinNext;
        private XElement runProperties;

        private sealed class ReviewComment
        {
            public string Author, Text, Parent;
            public readonly List<string> Replies = new List<string>();
        }

        private ReviewReader(string path, Package package, CancellationToken cancel)
        {
            this.package = package;
            this.cancel = cancel;
            this.path = path;
            var file = new FileInfo(path);
            fileLength = file.Length;
            fileWriteTime = file.LastWriteTimeUtc;
            numbering = new Numbering(package.Xml("word/numbering.xml"), package.Xml("word/styles.xml"));
        }

        public static ReviewManuscript Read(string path, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var package = new Package(path);
            try
            {
                var reader = new ReviewReader(path, package, token);
                reader.ReadComments();
                foreach (string part in package.StoryParts(reader.headerReferences))
                    reader.ReadStory(part);
                // Structural changes can be discovered after the first text in a block.
                var ordered = reader.book.Points.OrderBy(p => p.Paragraph).ThenBy(p => p.Run).ToList();
                reader.book.Points.Clear();
                reader.book.Points.AddRange(ordered);
                foreach (var point in ordered)
                {
                    var runs = reader.book.Paragraphs[point.Paragraph].Runs;
                    if (point.Run == runs.Count) runs.Add(new ReviewRun());
                }
                if (reader.book.Media == null) package.Dispose();
                return reader.book;
            }
            catch { package.Dispose(); throw; }
        }

        private void ReadComments()
        {
            var root = package.Xml("word/comments.xml");
            if (root == null) return;
            var byParagraph = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var entry in root.Elements(W + "comment"))
            {
                cancel.ThrowIfCancellationRequested();
                string id = Package.Val(entry, "id");
                var lines = new List<string>();
                foreach (var p in entry.Descendants(W + "p"))
                {
                    string paragraphId = (string)p.Attribute(W14 + "paraId");
                    if (paragraphId != null) byParagraph[paragraphId] = id;
                    lines.Add(string.Concat(p.Descendants().Where(n => !n.Ancestors().Any(IsRemoved)).Select(TextValue)));
                }
                comments[id] = new ReviewComment { Author = Package.Val(entry, "author"), Text = string.Join("\n", lines) };
            }
            var extended = package.Xml("word/commentsExtended.xml");
            if (extended == null) return;
            foreach (var e in extended.Elements())
            {
                string id, parent;
                if (byParagraph.TryGetValue((string)e.Attribute(W15 + "paraId") ?? "", out id)
                    && byParagraph.TryGetValue((string)e.Attribute(W15 + "paraIdParent") ?? "", out parent)
                    && parent != id && comments[id].Parent == null)
                {
                    comments[id].Parent = parent;
                    comments[parent].Replies.Add(id);
                }
            }
        }

        private void ReadStory(string part)
        {
            cancel.ThrowIfCancellationRequested();
            var root = package.Xml(part, part == "word/document.xml");
            if (root == null) return;
            paragraph = null;
            joinNext = false;
            active.Clear();
            relationships = ReadRelationships(part);
            if (part == "word/document.xml")
            {
                var body = root.Element(W + "body");
                if (body == null) throw new InvalidDataException("主文档缺少正文。");
                ReadBlocks(body, false);
            }
            else if (root.Name == W + "footnotes" || root.Name == W + "endnotes")
            {
                foreach (var note in root.Elements().Where(n => Package.Val(n, "type") == "" || Package.Val(n, "type") == "normal"))
                {
                    string key = note.Name.LocalName + Package.Val(note, "id");
                    if (removedNotes.Contains(key) && !retainedNotes.Contains(key)) continue;
                    paragraph = null;
                    joinNext = false;
                    active.Clear();
                    int start = book.Paragraphs.Count;
                    int firstPoint = book.Points.Count;
                    ReadBlocks(note, false);
                    if (book.Paragraphs.Count > start)
                    {
                        var first = book.Paragraphs[start];
                        first.Runs.Insert(0, new ReviewRun { Text = "[注" + Package.Val(note, "id") + "] " });
                        for (int i = firstPoint; i < book.Points.Count; i++)
                            if (book.Points[i].Paragraph == start) book.Points[i].Run++;
                    }
                }
            }
            else ReadBlocks(root, false);
        }

        private Dictionary<string, string> ReadRelationships(string part)
        {
            var map = new Dictionary<string, string>();
            string file = part.Substring(part.LastIndexOf('/') + 1);
            var rels = package.Xml(part.Substring(0, part.Length - file.Length) + "_rels/" + file + ".rels");
            if (rels == null) return map;
            var from = new Uri("https://package.invalid/" + part);
            foreach (var e in rels.Elements())
            {
                string id = (string)e.Attribute("Id"), target = (string)e.Attribute("Target");
                Uri uri;
                if (id != null && target != null && (string)e.Attribute("TargetMode") != "External"
                    && Uri.TryCreate(from, target, out uri) && uri.Host == from.Host)
                    map[id] = Uri.UnescapeDataString(uri.AbsolutePath.TrimStart('/'));
            }
            return map;
        }

        private static bool IsRemoved(XElement e) { return e.Name == W + "del" || e.Name == W + "moveFrom"; }

        private static bool IsComment(XElement e)
        {
            return e.Name == W + "commentRangeStart" || e.Name == W + "commentRangeEnd" || e.Name == W + "commentReference";
        }

        private static string TextValue(XElement e)
        {
            if (e.Name == W + "t" || e.Name == Package.M + "t") return e.Value;
            if (e.Name == W + "tab" || e.Name == W + "ptab") return "\t";
            if (e.Name == W + "br" || e.Name == W + "cr") return "\n";
            if (e.Name == W + "noBreakHyphen") return "‑";
            if (e.Name == W + "softHyphen") return "\u00ad";
            return null;
        }

        private void NewParagraph(bool table)
        {
            paragraph = new ReviewParagraph { InTable = table };
            book.Paragraphs.Add(paragraph);
        }

        private void AddText(string text, bool changed)
        {
            if (text.Length == 0) return;
            var run = new ReviewRun { Text = text, Changed = changed, Commented = active.Count > 0 };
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
            var point = new ReviewPoint { Paragraph = book.Paragraphs.Count - 1, Run = paragraph.Runs.Count,
                Kind = kind, Author = Package.Val(source, "author"), Text = "" };
            book.Points.Add(point);
            return point;
        }

        private void DeleteAt(XElement source)
        {
            AddPoint(source, "delete");
            RemovedAnchors(source);
            paragraph.Runs.Add(new ReviewRun());
        }

        private void RemovedAnchors(XElement source)
        {
            foreach (var e in source.Descendants())
            {
                if (IsComment(e)) CommentMark(e);
                else if (e.Name == W + "footnoteReference" || e.Name == W + "endnoteReference")
                    removedNotes.Add(e.Name.LocalName.Replace("Reference", "") + Package.Val(e, "id"));
            }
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
            string id = Package.Val(mark, "id");
            if (!comments.ContainsKey(id)) return;
            if (mark.Name == W + "commentRangeEnd") active.Remove(id);
            if (mark.Name == W + "commentRangeStart") active.Add(id);
            if (!anchored.Add(id)) return;
            var comment = comments[id];
            var point = AddPoint(mark, "comment");
            point.Author = comment.Author;
            var lines = new List<string> { comment.Text };
            AddReplies(comment, lines, new HashSet<string> { id });
            point.Text = string.Join("\n", lines);
        }

        private void AddReplies(ReviewComment parent, List<string> lines, HashSet<string> visited)
        {
            foreach (var id in parent.Replies)
            {
                if (!visited.Add(id)) continue;
                var reply = comments[id];
                lines.Add(reply.Author + "：" + reply.Text);
                AddReplies(reply, lines, visited);
            }
        }

        private void ReadBlocks(XElement container, bool changed)
        {
            foreach (var e in container.Elements())
            {
                cancel.ThrowIfCancellationRequested();
                if (e.Name == W + "p") ReadParagraph(e, changed, false);
                else if (e.Name == W + "tbl")
                {
                    joinNext = false;
                    ReadBlocks(e, changed);
                    joinNext = false;
                }
                else if (e.Name == W + "tr") ReadRow(e, changed);
                else if (IsRemoved(e))
                {
                    NewParagraph(false);
                    DeleteAt(e);
                    joinNext = false;
                }
                else if (e.Name == W + "ins" || e.Name == W + "moveTo")
                {
                    int start = book.Paragraphs.Count;
                    joinNext = false;
                    ReadBlocks(e, true);
                    if (start == book.Paragraphs.Count) NewParagraph(false);
                    book.Points.Add(new ReviewPoint { Paragraph = start, Run = 0, Kind = e.Name == W + "ins" ? "insert" : "move",
                        Author = Package.Val(e, "author"), Text = "" });
                }
                else if (e.Name == W + "sdt" || e.Name == W + "sdtContent" || e.Name == W + "customXml") ReadBlocks(e, changed);
                else if (IsComment(e))
                {
                    if (paragraph == null) NewParagraph(false);
                    CommentMark(e);
                }
                else if (e.Name == W + "tblPr" || e.Name == W + "tblGrid" || e.Name == W + "sectPr")
                {
                    if (e.Name == W + "sectPr") ReadSectionReferences(e);
                    foreach (var mark in PropertyChanges(e))
                    {
                        if (e.Name != W + "sectPr" || paragraph == null) NewParagraph(e.Name != W + "sectPr");
                        AddPoint(mark, "format");
                    }
                }
            }
        }

        private static IEnumerable<XElement> PropertyChanges(XElement props)
        {
            return props.Descendants().Where(e => e.Name.Namespace == W && (e.Name.LocalName.EndsWith("Change", StringComparison.Ordinal)
                || e.Name.LocalName == "cellMerge") && !e.Ancestors().TakeWhile(a => a != props)
                    .Any(a => a.Name.LocalName.EndsWith("Change", StringComparison.Ordinal)));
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
            var tableProperties = row.Element(W + "tblPrEx");
            if (tableProperties != null)
                foreach (var mark in PropertyChanges(tableProperties)) AddPoint(mark, "format");
            var props = row.Element(W + "trPr");
            if (props != null)
            {
                var removed = props.Elements().FirstOrDefault(IsRemoved);
                if (removed != null)
                {
                    RemovedAnchors(row);
                    DeleteAt(removed); return;
                }
                var added = props.Element(W + "ins");
                if (added != null) { AddPoint(added, "insert"); changed = true; }
                foreach (var mark in PropertyChanges(props)) AddPoint(mark, "format");
            }
            bool first = true;
            ReadCells(row, changed, ref first);
        }

        private void ReadCells(XElement container, bool changed, ref bool first)
        {
            foreach (var cell in container.Elements())
            {
                if (IsRemoved(cell)) { DeleteAt(cell); continue; }
                if (IsComment(cell)) { CommentMark(cell); continue; }
                if (cell.Name != W + "tc")
                {
                    if (cell.Name == W + "trPr" || cell.Name == W + "tblPrEx" || cell.Name == W + "sdtPr") continue;
                    bool inserted = cell.Name == W + "ins" || cell.Name == W + "moveTo";
                    if (inserted) AddPoint(cell, cell.Name == W + "ins" ? "insert" : "move");
                    ReadCells(cell, changed || inserted, ref first);
                    continue;
                }
                if (!first) AddText("\t", changed);
                first = false;
                var cellProps = cell.Element(W + "tcPr");
                bool cellChanged = changed;
                if (cellProps != null)
                {
                    var del = cellProps.Element(W + "cellDel");
                    if (del != null)
                    {
                        RemovedAnchors(cell);
                        DeleteAt(del); continue;
                    }
                    var ins = cellProps.Element(W + "cellIns");
                    if (ins != null) { AddPoint(ins, "insert"); cellChanged = true; }
                    foreach (var mark in PropertyChanges(cellProps)) AddPoint(mark, "format");
                }
                bool firstLine = true;
                ReadCellBlocks(cell, cellChanged, ref firstLine);
                joinNext = false;
            }
        }

        private void ReadCellBlocks(XElement container, bool changed, ref bool firstLine)
        {
            foreach (var child in container.Elements())
            {
                if (child.Name == W + "tcPr" || child.Name == W + "tblPr" || child.Name == W + "sdtPr") continue;
                if (IsRemoved(child)) { DeleteAt(child); continue; }
                if (IsComment(child)) { CommentMark(child); continue; }
                if (child.Name == W + "p" || child.Name == W + "tr")
                {
                    if (!firstLine && !joinNext) AddText("\n", changed);
                    firstLine = false;
                    if (child.Name == W + "p") ReadParagraph(child, changed, true);
                    else ReadRowContent(child, changed);
                    continue;
                }
                bool inserted = child.Name == W + "ins" || child.Name == W + "moveTo";
                if (inserted) AddPoint(child, child.Name == W + "ins" ? "insert" : "move");
                ReadCellBlocks(child, changed || inserted, ref firstLine);
            }
        }

        private void ReadParagraph(XElement e, bool changed, bool inRow)
        {
            var props = e.Element(W + "pPr");
            if (props != null) ReadSectionReferences(props.Element(W + "sectPr"));
            var end = props == null ? null : props.Elements(W + "rPr").Elements().FirstOrDefault(n =>
                IsRemoved(n) || n.Name == W + "ins" || n.Name == W + "moveTo");
            bool continuing = joinNext;
            if (!inRow && (!continuing || paragraph == null)) NewParagraph(false);
            joinNext = end != null && IsRemoved(end);
            bool emptyDeleted = joinNext && !e.Descendants().Any(n => (n.Name == W + "t" || n.Name == Package.M + "t"
                || n.Name.LocalName == "blip" || n.Name.LocalName == "imagedata") && !n.Ancestors().Any(IsRemoved));
            if (props != null && (!continuing || inRow))
            {
                if (!inRow) paragraph.HeadingLevel = numbering.Heading(e);
                if (!emptyDeleted) AddText(numbering.Next(e, "final"), changed);
            }
            if (props != null)
                foreach (var mark in PropertyChanges(props)) AddPoint(mark, "format");
            foreach (var n in e.Elements().Where(n => n != props)) Inline(n, changed);
            if (end != null && !emptyDeleted)
            {
                if (IsRemoved(end)) DeleteAt(end);
                else { AddPoint(end, "insert"); paragraph.Runs.Add(new ReviewRun { Changed = true }); }
            }
            else if (emptyDeleted)
            {
                if (paragraph.Runs.Count == 0) DeleteAt(end);
                // A wholly removed list item never consumes the next surviving item's number.
                joinNext = continuing;
            }
        }

        private static XElement ReplacementMate(XElement mark, bool forward)
        {
            var siblings = forward ? mark.ElementsAfterSelf() : mark.ElementsBeforeSelf().Reverse();
            var other = siblings.FirstOrDefault(e => !IsComment(e) && e.Name != W + "bookmarkStart" && e.Name != W + "bookmarkEnd");
            return other != null && other.Name == W + (forward ? "ins" : "del")
                && Package.Val(other, "author") == Package.Val(mark, "author") ? other : null;
        }

        private void Inline(XElement e, bool changed)
        {
            cancel.ThrowIfCancellationRequested();
            string value = TextValue(e);
            if (value != null) { AddText(value, changed); return; }
            if (IsComment(e)) { CommentMark(e); return; }
            if (IsRemoved(e))
            {
                if (e.Name == W + "del" && ReplacementMate(e, true) != null)
                {
                    RemovedAnchors(e);
                }
                else DeleteAt(e);
                return;
            }
            if (e.Name == W + "ins" || e.Name == W + "moveTo")
            {
                string kind = e.Name == W + "moveTo" ? "move" : ReplacementMate(e, false) == null ? "insert" : "replace";
                AddPoint(e, kind);
                changed = true;
            }
            else if (e.Name == W + "r")
            {
                var props = e.Element(W + "rPr");
                if (props != null)
                    foreach (var mark in PropertyChanges(props)) { AddPoint(mark, "format"); changed = true; }
                var outerProperties = runProperties;
                runProperties = props;
                foreach (var child in e.Elements().Where(n => n != props)) Inline(child, changed);
                runProperties = outerProperties;
                return;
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
            else if (e.Name.LocalName == "AlternateContent")
            {
                var branch = e.Elements().FirstOrDefault(n => n.Name.LocalName == "Choice" && n.Descendants().Any(x => x.Name.LocalName == "blip"))
                    ?? e.Elements().LastOrDefault();
                if (branch != null) Inline(branch, changed);
                return;
            }
            foreach (var child in e.Elements()) Inline(child, changed);
        }

        private void ReadFormula(XElement formula, bool changed)
        {
            if (!formula.Descendants().Any(n => IsComment(n) || n.Name.Namespace == W && Package.Changes.Contains(n.Name.LocalName)))
            {
                AddText(MathContent.LinearText(formula), changed); return;
            }
            // Produce the accepted OMML tree first: tracked wrappers can surround the
            // numerator or the exponent itself, where OMML requires a direct child.
            var accepted = new XElement(formula);
            foreach (var mark in accepted.Descendants().Where(n => IsRemoved(n) || n.Name == W + "ins" || n.Name == W + "moveTo").Reverse().ToList())
            {
                if (IsRemoved(mark)) mark.Remove();
                else mark.ReplaceWith(mark.Nodes().ToList());
            }
            string linear = MathContent.LinearText(accepted);
            int start = paragraph.Runs.Count;
            foreach (var child in formula.Elements()) Inline(child, changed);
            // Keep the anchor-bearing runs, adding the operators and delimiters from
            // the linear form (fractions, roots, exponents and matrices).
            int position = 0;
            for (int i = start; i < paragraph.Runs.Count; i++)
            {
                var run = paragraph.Runs[i];
                if (run.Text.Length == 0) continue;
                int offset = linear.IndexOf(run.Text, position, StringComparison.Ordinal);
                if (offset < 0)
                {
                    // Some Office math structures reorder operands. Keep all points
                    // at the equation and display its complete accepted expression.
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
            string part;
            ReviewImage source = null;
            if (id != null && relationships.TryGetValue(id, out part) && !images.TryGetValue(part, out source))
            {
                var entry = package.Zip.GetEntry(part);
                if (entry != null && entry.Length <= int.MaxValue)
                {
                    if (book.Media == null) book.Media = new ReviewMediaStore(path, fileLength, fileWriteTime, package);
                    source = new ReviewImage(book.Media, entry);
                }
                images[part] = source;
            }
            var run = new ReviewRun { Source = source, Text = "[图片]", Changed = changed, Commented = active.Count > 0 };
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
            paragraph.Runs.Add(run);
        }
    }
}
