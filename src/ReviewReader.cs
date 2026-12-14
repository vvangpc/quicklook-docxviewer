using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml.Linq;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class ReviewReader
    {
        private static readonly XNamespace W = Package.W;
        private readonly Package package;
        private readonly CancellationToken cancel;
        private readonly ReviewManuscript book = new ReviewManuscript();
        private readonly Numbering numbering;
        private readonly ReviewComments comments;
        private readonly Dictionary<XElement, string> replacements = new Dictionary<XElement, string>();
        private readonly HashSet<string> headerReferences = new HashSet<string>();
        private readonly HashSet<string> removedNotes = new HashSet<string>();
        private readonly HashSet<string> retainedNotes = new HashSet<string>();
        private readonly Dictionary<ZipArchiveEntry, ReviewImage> images = new Dictionary<ZipArchiveEntry, ReviewImage>();
        private readonly string path;
        private readonly long fileLength;
        private readonly DateTime fileWriteTime;
        private string currentPart;
        private ReviewParagraph paragraph;
        private bool joinNext;
        private XElement runProperties;

        private ReviewReader(string path, Package package, CancellationToken cancel)
        {
            this.package = package;
            this.cancel = cancel;
            this.path = path;
            if (path != null)
            {
                var file = new FileInfo(path);
                fileLength = file.Length;
                fileWriteTime = file.LastWriteTimeUtc;
            }
            comments = new ReviewComments(package, cancel);
            numbering = new Numbering(package.Xml("word/numbering.xml"), package.Xml("word/styles.xml"));
        }

        public static ReviewManuscript Read(string path, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var package = new Package(path);
            try
            {
                var result = ReadPackage(package, path, token);
                if (result.Media == null) package.Dispose();
                return result;
            }
            catch { package.Dispose(); throw; }
        }

        internal static ReviewManuscript ReadPackage(Package package, string path, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var reader = new ReviewReader(path, package, token);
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

        // Only close the marks opened by this element. Its children own their own extents.
        private void Finish(int first, int limit)
        {
            for (int i = first; i < limit; i++) Finish(book.Points[i]);
        }

        private void DeleteAt(XElement source, XElement removedContainer = null)
        {
            // Row and cell change marks live in their properties, outside the deleted content.
            string previous = removedContainer == null ? null : ReadRemoved(removedContainer);
            var point = AddPoint(source, "delete");
            point.Before = previous ?? ReadRemoved(source);
            paragraph.Runs.Add(new ReviewRun());
            Finish(point);
        }

        private string ReadRemoved(XElement source)
        {
            var text = new StringBuilder();
            AppendRemoved(source, text);
            return text.ToString();
        }

        // A null destination visits only anchors in nested insertions. Those runs
        // are absent from the previous version of a deleted row or cell.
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
                    || (e.Name == W + "tc" && e.Elements(W + "tcPr").Elements(W + "cellIns").Any())
                    || (e.Name == W + "tr" && e.Elements(W + "trPr").Elements(W + "ins").Any()))
                {
                    if (e.HasElements) AppendRemoved(e, null);
                }
                else if (e.Name == W + "delText") text.Append(e.Value);
                else if (e.Name.Namespace == W && e.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal)) continue;
                else if (e.Name.Namespace == Package.M && e.HasElements)
                {
                    foreach (var mark in e.Descendants().Where(ReviewMarkup.IsComment)) CommentMark(mark);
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
                    var point = new ReviewPoint { Paragraph = start, Run = 0, Kind = e.Name == W + "ins" ? "insert" : "move",
                        Author = Package.Val(e, "author"), Text = "" };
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
                    if (e.Name == W + "sectPr") ReadSectionReferences(e);
                    foreach (var mark in PropertyChanges(e))
                    {
                        if (e.Name != W + "sectPr" || paragraph == null) NewParagraph(e.Name != W + "sectPr");
                        var point = AddPoint(mark, "format");
                        if (e.Name == W + "sectPr") continue;
                        if (tableChanges == null) tableChanges = new List<ReviewPoint>();
                        tableChanges.Add(point);
                    }
                }
            }
            if (tableChanges != null) foreach (var point in tableChanges) Finish(point);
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
            int firstMark = book.Points.Count;
            var tableProperties = row.Element(W + "tblPrEx");
            if (tableProperties != null)
                foreach (var mark in PropertyChanges(tableProperties)) AddPoint(mark, "format");
            var props = row.Element(W + "trPr");
            if (props != null)
            {
                var removed = props.Elements().FirstOrDefault(ReviewMarkup.IsRemoved);
                if (removed != null)
                {
                    DeleteAt(removed, row); return;
                }
                var added = props.Element(W + "ins");
                if (added != null) { AddPoint(added, "insert"); changed = true; }
                foreach (var mark in PropertyChanges(props)) AddPoint(mark, "format");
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
                    if (del != null)
                    {
                        DeleteAt(del, cell); continue;
                    }
                    var ins = cellProps.Element(W + "cellIns");
                    if (ins != null) { AddPoint(ins, "insert"); cellChanged = true; }
                    foreach (var mark in PropertyChanges(cellProps)) AddPoint(mark, "format");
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
            var end = props == null ? null : props.Elements(W + "rPr").Elements().FirstOrDefault(n =>
                ReviewMarkup.IsRemoved(n) || n.Name == W + "ins" || n.Name == W + "moveTo");
            bool continuing = joinNext;
            if (!inRow && (!continuing || paragraph == null)) NewParagraph(false);
            joinNext = end != null && ReviewMarkup.IsRemoved(end);
            bool emptyDeleted = joinNext && !e.Descendants().Any(n => (n.Name == W + "t" || n.Name == Package.M + "t"
                || n.Name.LocalName == "blip" || n.Name.LocalName == "imagedata") && !n.Ancestors().Any(ReviewMarkup.IsRemoved));
            if (props != null && (!continuing || inRow))
            {
                if (!inRow) paragraph.HeadingLevel = numbering.Heading(props);
                if (!emptyDeleted) AddText(numbering.Next(props), changed);
            }
            int firstMark = book.Points.Count;
            if (props != null)
                foreach (var mark in PropertyChanges(props)) AddPoint(mark, "format");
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
                // A wholly removed list item never consumes the next surviving item's number.
                joinNext = continuing;
            }
        }

        // Only look forward from a deletion. Looking up previous siblings for every
        // insertion rescans the whole paragraph on LINQ to XML's linked node list.
        private bool PairReplacement(XElement deletion)
        {
            foreach (var other in deletion.ElementsAfterSelf())
            {
                if (ReviewMarkup.IsComment(other) || other.Name == W + "bookmarkStart" || other.Name == W + "bookmarkEnd") continue;
                if (other.Name != W + "ins" || Package.Val(other, "author") != Package.Val(deletion, "author")
                    || replacements.ContainsKey(other)) return false;
                replacements.Add(other, ReadRemoved(deletion));
                return true;
            }
            return false;
        }

        private void Inline(XElement e, bool changed, bool inFormula = false)
        {
            cancel.ThrowIfCancellationRequested();
            if (e.Name == W + "r")
            {
                var props = e.Element(W + "rPr");
                int firstMark = book.Points.Count;
                if (props != null)
                    foreach (var mark in PropertyChanges(props)) { AddPoint(mark, "format"); changed = true; }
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
                if (e.Name != W + "del" || !PairReplacement(e)) DeleteAt(e);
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
                // Keep the operand's own notation, before layout adds delimiters from
                // the surrounding formula (e.g. ")/(" before a new denominator).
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
            if (!formula.Descendants().Any(n => ReviewMarkup.IsComment(n) || n.Name.Namespace == W && ReviewMarkup.IsChange(n.Name.LocalName)))
            {
                AddText(MathContent.LinearText(formula), changed); return;
            }
            string linear = MathContent.RevisionText(formula);
            int start = paragraph.Runs.Count;
            foreach (var child in formula.Elements()) Inline(child, changed, true);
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
            var entry = id == null ? null : package.RelatedEntry(currentPart, id);
            ReviewImage source = null;
            if (entry != null && entry.Length <= int.MaxValue && !images.TryGetValue(entry, out source))
            {
                if (book.Media == null) book.Media = new ReviewMediaStore(path, fileLength, fileWriteTime, package);
                source = new ReviewImage(book.Media, entry);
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
            paragraph.Runs.Add(run);
        }
    }
}
