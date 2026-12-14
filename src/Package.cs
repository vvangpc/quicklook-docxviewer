using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // One read handle per probe or manuscript. Nothing is cached across file versions.
    internal sealed class Package : IDisposable
    {
        public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        public static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        internal const string MainPart = "word/document.xml";

        private readonly ZipArchive zip;
        private readonly Dictionary<string, Dictionary<string, Relationship>> relationships =
            new Dictionary<string, Dictionary<string, Relationship>>(StringComparer.Ordinal);

        internal Package(MemoryStream input)
        {
            zip = new ZipArchive(input, ZipArchiveMode.Read, true);
        }

        public Package(string path)
        {
            var input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            try
            {
                zip = new ZipArchive(input, ZipArchiveMode.Read, false);
            }
            catch (InvalidDataException ex)
            {
                var header = new byte[8];
                using (input)
                {
                    input.Position = 0;
                    input.Read(header, 0, header.Length);
                }
                if (BitConverter.ToString(header) == "D0-CF-11-E0-A1-B1-1A-E1")
                    throw new InvalidDataException(StorageInfo.Encrypted(path)
                        ? "该文档已加密，请在 Word 中输入密码。" : "文件为旧版复合文档，扩展名与 DOCX 不符。", ex);
                throw new InvalidDataException(header[0] == 0x50 && header[1] == 0x4b
                    ? "DOCX 压缩包已损坏，请在 Word 中检查。" : "文件格式与 DOCX 不符。", ex);
            }
            catch { input.Dispose(); throw; }
        }

        internal XmlReader Reader(string part, bool required = false)
        {
            var entry = zip.GetEntry(part);
            if (entry == null)
            {
                if (required) throw new InvalidDataException("缺少 " + part);
                return null;
            }
            var stream = entry.Open();
            try
            {
                return XmlReader.Create(stream, new XmlReaderSettings {
                    CloseInput = true, DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
                    MaxCharactersInDocument = 150000000
                });
            }
            catch { stream.Dispose(); throw; }
        }

        public XElement Xml(string part, bool required = false)
        {
            using (var reader = Reader(part, required))
                return reader == null ? null : XElement.Load(reader, LoadOptions.PreserveWhitespace);
        }

        public static string Val(XElement e, string key = "val")
        {
            return e == null ? "" : (string)e.Attribute(W + key) ?? "";
        }

        // The matcher and the full reader must agree about where the main story starts.
        internal static void MoveToBody(XmlReader reader)
        {
            if (reader.IsStartElement("document", W.NamespaceName))
            {
                while (reader.Read())
                    if (reader.Depth == 1 && reader.NodeType == XmlNodeType.Element &&
                        reader.LocalName == "body" && reader.NamespaceURI == W.NamespaceName) return;
            }
            throw new InvalidDataException("主文档缺少正文。");
        }

        // Keep only the current top-level block's XML alive. Paragraph joins and
        // comment ranges are maintained by ReviewReader across block boundaries.
        internal IEnumerable<XElement> BodyBlocks(CancellationToken token)
        {
            using (var reader = Reader(MainPart, true))
            {
                MoveToBody(reader);
                if (!reader.IsEmptyElement)
                {
                    reader.Read();
                    while (!reader.EOF && reader.Depth > 1)
                    {
                        token.ThrowIfCancellationRequested();
                        if (reader.NodeType == XmlNodeType.Element) yield return (XElement)XNode.ReadFrom(reader);
                        else reader.Read();
                    }
                }
                // Finish XML validation, but never treat trailing metadata as body text.
                while (reader.Read()) token.ThrowIfCancellationRequested();
            }
        }

        private sealed class Relationship
        {
            internal string Target, Type;
        }

        private Dictionary<string, Relationship> Relationships(string part)
        {
            Dictionary<string, Relationship> map;
            if (relationships.TryGetValue(part, out map)) return map;
            map = new Dictionary<string, Relationship>(StringComparer.Ordinal);
            relationships.Add(part, map);
            int name = part.LastIndexOf('/') + 1;
            var xml = Xml(part.Substring(0, name) + "_rels/" + part.Substring(name) + ".rels");
            if (xml == null) return map;
            var origin = new Uri("https://package.invalid/" + part);
            foreach (var rel in xml.Elements())
            {
                string id = (string)rel.Attribute("Id"), target = (string)rel.Attribute("Target");
                Uri resolved;
                if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(target) ||
                    ((string)rel.Attribute("TargetMode") ?? "Internal") != "Internal" ||
                    !Uri.TryCreate(origin, target, out resolved) || resolved.Scheme != origin.Scheme ||
                    resolved.Authority != origin.Authority) continue;
                map[id] = new Relationship { Type = (string)rel.Attribute("Type"),
                    Target = Uri.UnescapeDataString(resolved.AbsolutePath.TrimStart('/')) };
            }
            return map;
        }

        internal ZipArchiveEntry RelatedEntry(string part, string id)
        {
            Relationship rel;
            return Relationships(part).TryGetValue(id, out rel) ? zip.GetEntry(rel.Target) : null;
        }

        // Only visit headers and footers referenced by a current section.
        internal IEnumerable<string> RelatedStories(HashSet<string> references)
        {
            foreach (string part in new[] { "word/footnotes.xml", "word/endnotes.xml" })
                if (zip.GetEntry(part) != null) yield return part;

            if (references.Count == 0) yield break;
            var emitted = new HashSet<string>(StringComparer.Ordinal) { MainPart, "word/footnotes.xml", "word/endnotes.xml" };
            foreach (var pair in Relationships(MainPart))
            {
                if (!references.Contains(pair.Key)) continue;
                var rel = pair.Value;
                if (rel.Type != R.NamespaceName + "/header" && rel.Type != R.NamespaceName + "/footer") continue;
                if (emitted.Add(rel.Target) && zip.GetEntry(rel.Target) != null) yield return rel.Target;
            }
        }

        public void Dispose() { zip.Dispose(); }
    }
}
