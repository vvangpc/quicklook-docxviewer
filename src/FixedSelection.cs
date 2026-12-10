using System;
using System.Text;
using System.Text.RegularExpressions;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class FixedSelection
    {
        private readonly string source;
        // Word's fixed layout can split mixed-script runs and add spacing between them.
        // Ignore interior spacing only for comparison. Always publish the selected glyphs.
        internal FixedSelection(string story)
        {
            source=Comparable(story??"");
        }
        private static string Comparable(string text)
        {
            text=text.Replace("\r\n","\n").Replace('\r','\n').Replace('\v','\n');
            var output=new StringBuilder(text.Length);
            for(int i=0;i<text.Length;){
                if(text[i]=='\n' || !char.IsWhiteSpace(text[i])){output.Append(text[i++]);continue;}
                int start=i++;
                while(i<text.Length && text[i]!='\n' && char.IsWhiteSpace(text[i]))i++;
                if(i==text.Length || text[i]=='\n')output.Append(text,start,i-start);
            }
            return output.ToString();
        }
        internal string Correct(string selected)
        {
            // Word emits a printable space glyph for a paragraph mark. Retain actual
            // trailing spaces, including in repeated paragraphs with ambiguous text.
            string candidate=Regex.Replace(selected,@" (?=\r\n|\r|\n)","");
            if(candidate==selected || source.IndexOf(Comparable(selected),StringComparison.Ordinal)>=0)return selected;
            return source.IndexOf(Comparable(candidate),StringComparison.Ordinal)>=0?candidate:selected;
        }
    }
}
