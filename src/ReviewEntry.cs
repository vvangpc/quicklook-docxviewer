using System;
using System.Collections.Generic;
using System.Text;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class ReviewEntry
    {
        private const int PreviewLength = 72;
        private readonly ReviewManuscript manuscript;
        private string preview;

        internal ReviewEntry(ReviewManuscript manuscript, int index)
        {
            this.manuscript = manuscript;
            Index = index;
        }

        public int Index { get; private set; }
        private ReviewPoint Point { get { return manuscript.Points[Index]; } }

        public string Label
        {
            get
            {
                var point = Point;
                return string.IsNullOrWhiteSpace(point.Author) ? KindName(point.Kind)
                    : KindName(point.Kind) + " · " + point.Author;
            }
        }

        public string Preview { get { return preview ?? (preview = BuildPreview()); } }

        internal static string KindName(string kind)
        {
            switch (kind)
            {
                case "insert": return "新增";
                case "replace": return "替换";
                case "delete": return "删除";
                case "comment": return "批注";
                case "move": return "移动";
                default: return "格式修改";
            }
        }

        private string BuildPreview()
        {
            var point = Point;
            var runs = manuscript.Paragraphs[point.Paragraph].Runs;
            var text = new StringBuilder();
            if (point.Kind == "comment")
            {
                Append(text, point.Text);
                if (text.Length > 0) return Finish(text);
            }
            string location = "第 " + (point.Paragraph + 1) + " 段";
            if (point.Kind == "delete")
            {
                string before = Neighbour(runs, point.Run - 1, -1);
                string after = Neighbour(runs, point.Run + 1, 1);
                return before.Length + after.Length > 0
                    ? before + "〔此处有删除〕" + after : location + " · 此处有删除";
            }

            // Word can split one insertion into several formatted runs. Bound it at the
            // next revision so adjacent edits in the same sentence get distinct excerpts.
            int end = runs.Count;
            int low = Index + 1, high = manuscript.Points.Count;
            while (low < high)
            {
                int middle = low + (high - low) / 2;
                var next = manuscript.Points[middle];
                if (next.Paragraph == point.Paragraph && next.Run == point.Run) low = middle + 1;
                else high = middle;
            }
            if (low < manuscript.Points.Count && manuscript.Points[low].Paragraph == point.Paragraph)
                end = manuscript.Points[low].Run;
            for (int i = point.Run; i < end && text.Length <= PreviewLength; i++)
            {
                var run = runs[i];
                if (i > point.Run && !run.Changed) break;
                Append(text, run.Text);
            }
            return text.Length > 0 ? Finish(text) : location;
        }

        private static string Neighbour(List<ReviewRun> runs, int index, int direction)
        {
            const int length = 18;
            for (int seen = 0; seen < 24 && index >= 0 && index < runs.Count; seen++, index += direction)
            {
                string text = runs[index].Text;
                if (string.IsNullOrWhiteSpace(text)) continue;
                if (text.Length > length)
                {
                    int cut = direction > 0 ? length : text.Length - length;
                    if (char.IsLowSurrogate(text[cut])) cut += direction > 0 ? -1 : 1;
                    text = direction > 0 ? text.Substring(0, cut) + "…" : "…" + text.Substring(cut);
                }
                var excerpt = new StringBuilder();
                Append(excerpt, text);
                return Finish(excerpt);
            }
            return "";
        }

        private static void Append(StringBuilder result, string value)
        {
            if (value == null) return;
            foreach (char c in value)
            {
                if (result.Length > PreviewLength) break;
                if (!char.IsWhiteSpace(c)) result.Append(c);
                else if (result.Length > 0 && result[result.Length - 1] != ' ') result.Append(' ');
            }
        }

        private static string Finish(StringBuilder text)
        {
            if (text.Length <= PreviewLength) return text.ToString().TrimEnd();
            int length = char.IsHighSurrogate(text[PreviewLength - 1]) ? PreviewLength - 1 : PreviewLength;
            return text.ToString(0, length).TrimEnd() + "…";
        }
    }
}
