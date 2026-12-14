using System.Linq;
using System.Xml.Linq;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal static class MathContent
    {
        private static readonly XNamespace M = Package.M;
        private static readonly XNamespace W = Package.W;

        private static bool MathChange(XElement node)
        {
            return ReviewMarkup.IsRemoved(node) || node.Name == W + "ins" || node.Name == W + "moveTo"
                || node.Name == W + "delText";
        }

        internal static string RevisionText(XElement formula, bool original = false)
        {
            // Restore the selected OMML tree first: tracked wrappers can surround the
            // numerator or the exponent itself, where OMML requires a direct child.
            if (!formula.Descendants().Any(MathChange)) return LinearText(formula);
            var result = new XElement(formula);
            foreach (var mark in result.Descendants().Where(MathChange).Reverse().ToList())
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
            if (name == Package.W + "del" || name == Package.W + "moveFrom" ||
                name.LocalName.EndsWith("Pr") || name.LocalName.EndsWith("Change")) return "";
            if (name == M + "t" || name == Package.W + "t") return node.Value;
            if (name.Namespace == M)
            {
                switch (name.LocalName)
                {
                    case "f":
                        return "(" + LinearText(node.Element(M + "num")) + ")/(" + LinearText(node.Element(M + "den")) + ")";
                    case "sSub": case "sSup": case "sSubSup": case "sPre":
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
                    case "bar": case "acc":
                        return Property(node, "chr", name.LocalName == "bar" ? "¯" : "̂") + "(" + LinearText(node.Element(M + "e")) + ")";
                    case "d":
                        return Property(node, "begChr", "(") + string.Join(Property(node, "sepChr", "|"), node.Elements(M + "e").Select(LinearText)) + Property(node, "endChr", ")");
                    case "mr": return string.Join(", ", node.Elements(M + "e").Select(LinearText));
                    case "m": return "[" + string.Join("; ", node.Elements(M + "mr").Select(LinearText)) + "]";
                    case "eqArr": return string.Join("\n", node.Elements(M + "e").Select(LinearText));
                    case "limLow": case "limUpp":
                        return LinearText(node.Element(M + "e")) + Script(node, "lim", name.LocalName == "limLow" ? "_" : "^");
                }
            }
            return string.Concat(node.Elements().Select(LinearText));
        }
    }
}
