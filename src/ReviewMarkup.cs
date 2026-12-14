using System;
using System.Collections.Generic;
using System.Linq;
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

        // Prefer the embedded DrawingML image when available. For other unsupported
        // extensions Word supplies a fallback. Never display or count both branches.
        internal static XElement Branch(XElement alternate)
        {
            return alternate.Elements(MC + "Choice").FirstOrDefault(choice =>
                    choice.Descendants().Any(n => n.Name.LocalName == "blip"))
                ?? alternate.Element(MC + "Fallback") ?? alternate.Elements(MC + "Choice").LastOrDefault();
        }

        internal static bool IsNormalNote(string type) { return string.IsNullOrEmpty(type) || type == "normal"; }
        internal static bool IsRemoved(XElement e) { return e.Name == W + "del" || e.Name == W + "moveFrom"; }

        internal static bool IsComment(string name)
        {
            return name == "commentRangeStart" || name == "commentRangeEnd" || name == "commentReference";
        }

        internal static bool IsComment(XElement e)
        {
            return e.Name.Namespace == W && IsComment(e.Name.LocalName);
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
}
