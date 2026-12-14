using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // Shared definitions are indexed once per document. Only list instances carry
    // counters: two numIds based on one abstractNum must advance independently.
    internal sealed class Numbering
    {
        private static readonly XNamespace W = Package.W;
        private static readonly Regex HeadingName = new Regex(@"(?:heading|标题)\s*([1-4])", RegexOptions.IgnoreCase);
        private static readonly Regex HeadingId = new Regex(@"^(?:heading|标题)\s*([1-4])$", RegexOptions.IgnoreCase);
        private static readonly Regex Placeholder = new Regex(@"%([1-9])");
        private static readonly string[] RomanSymbols = { "M","CM","D","CD","C","XC","L","XL","X","IX","V","IV","I" };
        private static readonly int[] RomanValues = { 1000,900,500,400,100,90,50,40,10,9,5,4,1 };
        private readonly Dictionary<string, XElement> styles, instances, definitions;
        private readonly Dictionary<string, Style> resolved = new Dictionary<string, Style>();
        private readonly Dictionary<string, Level[]> lists = new Dictionary<string, Level[]>();

        private sealed class Style
        {
            internal int Heading;
            internal string NumberId, Level;
        }

        private sealed class Level
        {
            internal string Pattern, Format;
            internal int Start, Restart;
            internal int? Current;
        }

        internal Numbering(XElement numbering, XElement styles)
        {
            this.styles = Index(styles, "style", "styleId");
            instances = Index(numbering, "num", "numId");
            definitions = Index(numbering, "abstractNum", "abstractNumId");
        }

        private static Dictionary<string, XElement> Index(XElement root, string tag, string key)
        {
            var result = new Dictionary<string, XElement>(StringComparer.Ordinal);
            if (root != null)
                foreach (var element in root.Elements(W + tag))
                {
                    string id = Package.Val(element, key);
                    if (id.Length > 0 && !result.ContainsKey(id)) result.Add(id, element);
                }
            return result;
        }

        private static int Integer(string value, int fallback)
        {
            int number;
            return int.TryParse(value, out number) ? number : fallback;
        }

        private static int Outline(XElement properties)
        {
            int level = Integer(Package.Val(properties.Element(W + "outlineLvl")), 9);
            return level >= 0 && level < 4 ? level + 1 : 0;
        }

        private static string Value(XElement parent, string name)
        {
            var property = parent == null ? null : parent.Element(W + name);
            return property == null ? null : (string)property.Attribute(W + "val");
        }

        private Style Inherited(XElement properties)
        {
            string id = Package.Val(properties.Element(W + "pStyle"));
            Style result;
            if (resolved.TryGetValue(id, out result)) return result;
            result = new Style();
            resolved.Add(id, result);
            var visited = new HashSet<string>();
            int headingName = 0;
            XElement style;
            for (string key = id; styles.TryGetValue(key, out style) && visited.Add(key);
                key = Package.Val(style.Element(W + "basedOn")))
            {
                var props = style.Element(W + "pPr");
                if (props != null)
                {
                    if (result.Heading == 0) result.Heading = Outline(props);
                    var number = props.Element(W + "numPr");
                    if (number != null)
                    {
                        if (result.NumberId == null) result.NumberId = Value(number, "numId");
                        if (result.Level == null) result.Level = Value(number, "ilvl");
                    }
                }
                if (headingName == 0)
                    headingName = Integer(HeadingName.Match(Package.Val(style.Element(W + "name"))).Groups[1].Value, 0);
            }
            if (result.Heading == 0)
                result.Heading = headingName != 0 ? headingName : Integer(HeadingId.Match(id).Groups[1].Value, 0);
            return result;
        }

        internal int Heading(XElement properties)
        {
            int direct = Outline(properties);
            return direct != 0 ? direct : Inherited(properties).Heading;
        }

        private Level[] Levels(string id)
        {
            Level[] levels;
            if (lists.TryGetValue(id, out levels)) return levels;
            XElement instance, definition;
            if (!instances.TryGetValue(id, out instance) ||
                !definitions.TryGetValue(Package.Val(instance.Element(W + "abstractNumId")), out definition)) return null;
            levels = new Level[9];
            var overrides = Index(instance, "lvlOverride", "ilvl");
            var defaults = Index(definition, "lvl", "ilvl");
            for (int i = 0; i < levels.Length; i++)
            {
                XElement ov, level;
                overrides.TryGetValue(i.ToString(), out ov);
                level = ov == null ? null : ov.Element(W + "lvl");
                if (level == null && !defaults.TryGetValue(i.ToString(), out level)) continue;
                levels[i] = new Level {
                    Start = Integer(Package.Val(ov == null ? null : ov.Element(W + "startOverride")),
                        Integer(Package.Val(level.Element(W + "start")), 1)),
                    Restart = Integer(Package.Val(level.Element(W + "lvlRestart")), i),
                    Pattern = Package.Val(level.Element(W + "lvlText")),
                    Format = Package.Val(level.Element(W + "numFmt"))
                };
            }
            lists.Add(id, levels);
            return levels;
        }

        internal string Next(XElement properties)
        {
            if (instances.Count == 0) return "";
            var number = properties.Element(W + "numPr");
            string id = Value(number, "numId") ?? Inherited(properties).NumberId;
            if (string.IsNullOrEmpty(id) || id == "0") return "";
            int i = Integer(Value(number, "ilvl") ?? Inherited(properties).Level, 0);
            if (i < 0 || i > 8) return "";
            var levels = Levels(id);
            if (levels == null || levels[i] == null) return "";
            var current = levels[i];
            current.Current = current.Current.HasValue ? current.Current.Value + 1 : current.Start;
            for (int j = i + 1; j < levels.Length; j++)
                if (levels[j] != null && levels[j].Restart > i) levels[j].Current = null;
            return Placeholder.Replace(current.Pattern, m => {
                var level = levels[m.Value[1] - '1'];
                return level == null ? "1" : Format(level.Current ?? level.Start, level.Format);
            }) + " ";
        }

        private static string Format(int value, string format)
        {
            if (format == "lowerLetter" || format == "upperLetter")
            {
                string letters = "";
                for (int n = value; n > 0; n = (n - 1) / 26)
                    letters = (char)((format == "upperLetter" ? 'A' : 'a') + (n - 1) % 26) + letters;
                return letters;
            }
            if ((format == "upperRoman" || format == "lowerRoman") && value > 0 && value < 4000)
            {
                string roman = "";
                for (int i = 0; i < RomanValues.Length; i++)
                    while (value >= RomanValues[i]) { value -= RomanValues[i]; roman += RomanSymbols[i]; }
                return format == "lowerRoman" ? roman.ToLowerInvariant() : roman;
            }
            return format == "decimalZero" ? value.ToString("00") : value.ToString();
        }
    }
}
