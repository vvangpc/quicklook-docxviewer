using System;
using System.Text;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // Never use a two-line sidebar preview as the data source for copying.
    internal static class ReviewText
    {
        private static string Clip(string text, int limit)
        {
            if (text == null || text.Length <= limit) return text;
            int cut = limit;
            if (cut > 0 && char.IsHighSurrogate(text[cut - 1])) cut--;
            return text.Substring(0, cut) + "…";
        }

        internal static string Range(ReviewManuscript book, ReviewPoint point, int limit = int.MaxValue)
        {
            if (point.AfterOverride != null) return Clip(point.AfterOverride, limit);
            if (point.EndParagraph < point.Paragraph) return "";
            var result = new StringBuilder();
            for (int p = point.Paragraph; p <= point.EndParagraph; p++)
            {
                if (p != point.Paragraph) result.AppendLine();
                var runs = book.Paragraphs[p].Runs;
                int stop = p == point.EndParagraph ? point.EndRun : runs.Count;
                for (int r = p == point.Paragraph ? point.Run : 0; r < stop; r++)
                {
                    string text = runs[r].Text;
                    if (string.IsNullOrEmpty(text)) continue;
                    if (text.Length > limit - result.Length)
                    {
                        int take = Math.Max(0, limit - result.Length);
                        if (take > 0 && char.IsHighSurrogate(text[take - 1])) take--;
                        return result.Append(text, 0, take).Append('…').ToString();
                    }
                    result.Append(text);
                }
                if (result.Length >= limit && p < point.EndParagraph) return result.Append('…').ToString();
            }
            return result.ToString();
        }

        internal static string Hover(ReviewManuscript book, ReviewPoint point)
        {
            if (point.Kind == "comment") return Clip(point.Text, 600);
            return Change(book, point, 450);
        }

        private static string Change(ReviewManuscript book, ReviewPoint point, int limit = int.MaxValue)
        {
            string before = string.IsNullOrEmpty(point.Before) ? "〔无可提取文字〕" : Clip(point.Before, limit);
            if (point.Kind == "delete") return "删除前　" + before;
            string after = Range(book, point, limit);
            if (point.Kind == "format") return after.Length == 0 ? "格式修改" : "格式修改　" + after;
            if (after.Length == 0) after = "〔无可提取文字〕";
            if (point.Kind == "replace") return "修改前　" + before + Environment.NewLine + "修改后　" + after;
            return (point.Kind == "move" ? "移入　" : "新增　") + after;
        }

        internal static string Summary(ReviewManuscript book)
        {
            var output = new StringBuilder();
            for (int i = 0; i < book.Points.Count; i++)
            {
                var point = book.Points[i];
                if (i > 0) output.AppendLine().AppendLine();
                output.Append(i + 1).Append(". 第 ").Append(point.Paragraph + 1).Append(" 段 · ")
                    .Append(ReviewEntry.KindName(point.Kind));
                if (point.Resolved) output.Append("（已解决）");
                if (point.Kind != "comment")
                {
                    if (!string.IsNullOrWhiteSpace(point.Author)) output.Append(" · ").Append(point.Author);
                    output.AppendLine().Append(Change(book, point));
                    continue;
                }
                string quote = Range(book, point);
                if (quote.Length > 0) output.AppendLine().Append("对应正文　").Append(quote);
                if (point.CommentText != null)
                    output.AppendLine().Append(string.IsNullOrWhiteSpace(point.Author) ? "批注" : point.Author)
                        .Append("　").Append(point.CommentText);
                if (point.Replies != null)
                    foreach (var reply in point.Replies)
                        output.AppendLine().Append("回复　").Append(reply.Author).Append("　").Append(reply.Text);
            }
            return output.ToString();
        }
    }
}
