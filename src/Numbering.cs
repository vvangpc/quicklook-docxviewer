using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // Stream word/styles.xml once with XmlReader and load word/numbering.xml lazily
    // only when a paragraph actually references a non-zero numId.
    internal sealed class Numbering
    {
        private static readonly XNamespace W = Package.W;
        private static readonly string WNs = Package.W.NamespaceName;
        private static readonly Regex HeadingName = new Regex(@"(?:heading|标题)\s*([1-4])", RegexOptions.IgnoreCase);
        private static readonly Regex HeadingId = new Regex(@"^(?:heading|标题)\s*([1-4])$", RegexOptions.IgnoreCase);
        private static readonly Regex Placeholder = new Regex(@"%([1-9])");
        private static readonly string[] RomanSymbols = { "M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I" };
        private static readonly int[] RomanValues = { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 };

        private readonly Package package;
        private readonly Dictionary<string, StyleDef> styles = new Dictionary<string, StyleDef>(StringComparer.Ordinal);
        private readonly Dictionary<string, ResolvedStyle> resolved = new Dictionary<string, ResolvedStyle>(StringComparer.Ordinal);
        private readonly Dictionary<string, Level[]> lists = new Dictionary<string, Level[]>(StringComparer.Ordinal);
        private Dictionary<string, XElement> instances;
        private Dictionary<string, XElement> definitions;
        private bool numberingLoaded;

        private sealed class StyleDef
        {
            internal string BasedOn;
            internal string Name;
            internal int Outline;
            internal string NumberId;
            internal string Level;
        }

        private sealed class ResolvedStyle
        {
            internal int Heading;
            internal string NumberId;
            internal string Level;
        }

        private sealed class Level
        {
            internal string Pattern, Format;
            internal int Start, Restart;
            internal int? Current;
        }

        internal Numbering(Package package)
        {
            this.package = package;
            LoadStyles();
        }

        private void LoadStyles()
        {
            using (var reader = package.Reader("word/styles.xml"))
            {
                if (reader == null) return;
                bool moved = reader.Read();
                while (moved)
                {
                    if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == WNs)
                    {
                        if (reader.Depth == 1 && (reader.LocalName == "latentStyles" || reader.LocalName == "docDefaults"))
                        {
                            reader.Skip();
                            moved = !reader.EOF;
                            continue;
                        }
                        if (reader.LocalName == "style")
                        {
                            string id = reader.GetAttribute("styleId", WNs) ?? "";
                            if (id.Length == 0 || styles.ContainsKey(id) || reader.IsEmptyElement)
                            {
                                reader.Skip();
                                moved = !reader.EOF;
                                continue;
                            }
                            var def = new StyleDef();
                            int styleDepth = reader.Depth;
                            moved = reader.Read();
                            while (moved && reader.Depth > styleDepth)
                            {
                                if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == WNs && reader.Depth == styleDepth + 1)
                                {
                                    string local = reader.LocalName;
                                    if (local == "name")
                                    {
                                        def.Name = reader.GetAttribute("val", WNs) ?? "";
                                        moved = reader.Read();
                                    }
                                    else if (local == "basedOn")
                                    {
                                        def.BasedOn = reader.GetAttribute("val", WNs) ?? "";
                                        moved = reader.Read();
                                    }
                                    else if (local == "pPr" && !reader.IsEmptyElement)
                                    {
                                        ReadStylePPr(reader, styleDepth + 1, def);
                                        moved = !reader.EOF;
                                    }
                                    else
                                    {
                                        reader.Skip();
                                        moved = !reader.EOF;
                                    }
                                }
                                else moved = reader.Read();
                            }
                            styles.Add(id, def);
                            continue;
                        }
                    }
                    moved = reader.Read();
                }
            }
        }

        private static void ReadStylePPr(XmlReader reader, int pPrDepth, StyleDef def)
        {
            bool moved = reader.Read();
            while (moved && reader.Depth > pPrDepth)
            {
                if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == WNs)
                {
                    if (reader.Depth == pPrDepth + 1)
                    {
                        string local = reader.LocalName;
                        if (local == "outlineLvl")
                        {
                            int level = Integer(reader.GetAttribute("val", WNs), 9);
                            if (level >= 0 && level < 4) def.Outline = level + 1;
                            moved = reader.Read();
                            continue;
                        }
                        if (local == "numPr" && !reader.IsEmptyElement)
                        {
                            int numDepth = reader.Depth;
                            moved = reader.Read();
                            while (moved && reader.Depth > numDepth)
                            {
                                if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == WNs && reader.Depth == numDepth + 1)
                                {
                                    if (reader.LocalName == "numId") def.NumberId = reader.GetAttribute("val", WNs);
                                    else if (reader.LocalName == "ilvl") def.Level = reader.GetAttribute("val", WNs);
                                }
                                moved = reader.Read();
                            }
                            continue;
                        }
                        reader.Skip();
                        moved = !reader.EOF;
                        continue;
                    }
                }
                moved = reader.Read();
            }
        }

        private void EnsureNumbering()
        {
            if (numberingLoaded) return;
            numberingLoaded = true;
            var root = package.Xml("word/numbering.xml");
            instances = Index(root, "num", "numId");
            definitions = Index(root, "abstractNum", "abstractNumId");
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

        private ResolvedStyle Inherited(XElement properties)
        {
            string id = Package.Val(properties.Element(W + "pStyle"));
            ResolvedStyle result;
            if (resolved.TryGetValue(id, out result)) return result;
            result = new ResolvedStyle();
            resolved.Add(id, result);
            var visited = new HashSet<string>(StringComparer.Ordinal);
            int headingName = 0;
            StyleDef style;
            for (string key = id; !string.IsNullOrEmpty(key) && styles.TryGetValue(key, out style) && visited.Add(key);
                key = style.BasedOn)
            {
                if (result.Heading == 0 && style.Outline != 0) result.Heading = style.Outline;
                if (result.NumberId == null && style.NumberId != null) result.NumberId = style.NumberId;
                if (result.Level == null && style.Level != null) result.Level = style.Level;
                if (headingName == 0 && !string.IsNullOrEmpty(style.Name))
                    headingName = Integer(HeadingName.Match(style.Name).Groups[1].Value, 0);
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
            EnsureNumbering();
            XElement instance, definition;
            if (!instances.TryGetValue(id, out instance) ||
                !definitions.TryGetValue(Package.Val(instance.Element(W + "abstractNumId")), out definition)) return null;
            levels = new Level[9];
            var overrides = Index(instance, "lvlOverride", "ilvl");
            var defaults = Index(definition, "lvl", "ilvl");
            for (int i = 0; i < levels.Length; i++)
            {
                XElement ov, level;
                string key = i.ToString();
                overrides.TryGetValue(key, out ov);
                level = ov == null ? null : ov.Element(W + "lvl");
                if (level == null && !defaults.TryGetValue(key, out level)) continue;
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
            var number = properties.Element(W + "numPr");
            string id = Value(number, "numId");
            ResolvedStyle inherited = null;
            if (id == null)
            {
                inherited = Inherited(properties);
                id = inherited.NumberId;
            }
            if (string.IsNullOrEmpty(id) || id == "0") return "";
            string levelValue = Value(number, "ilvl");
            if (levelValue == null)
            {
                if (inherited == null) inherited = Inherited(properties);
                levelValue = inherited.Level;
            }
            int i = Integer(levelValue, 0);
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
