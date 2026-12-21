using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class Package : IDisposable
    {
        public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        public static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        internal const string MainPart = "word/document.xml";

        private readonly ZipArchive zip;
        private readonly object ioLock = new object();
        private bool disposed;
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
                if (header[0] == 0xd0 && header[1] == 0xcf && header[2] == 0x11 && header[3] == 0xe0 &&
                    header[4] == 0xa1 && header[5] == 0xb1 && header[6] == 0x1a && header[7] == 0xe1)
                    throw new InvalidDataException("该文档可能是加密文档或旧版复合格式（.doc），请在 Word 中查看。", ex);
                throw new InvalidDataException("无法读取 DOCX 压缩包，文件可能已损坏或格式不符。", ex);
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
                    CloseInput = true,
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null,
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

        internal IEnumerable<XElement> BodyBlocks(CancellationToken token)
        {
            using (var reader = Reader(MainPart, true))
            {
                if (!MoveToBody(reader)) throw new InvalidDataException("主文档缺少正文。");
                if (reader.IsEmptyElement) yield break;
                reader.Read();
                while (!reader.EOF && reader.Depth > 1)
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType == XmlNodeType.Element) yield return (XElement)XNode.ReadFrom(reader);
                    else reader.Read();
                }
            }
        }

        private static bool MoveToBody(XmlReader reader)
        {
            if (!reader.IsStartElement("document", W.NamespaceName)) return false;
            while (reader.Read())
                if (reader.Depth == 1 && reader.NodeType == XmlNodeType.Element &&
                    reader.LocalName == "body" && reader.NamespaceURI == W.NamespaceName) return true;
            return false;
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
            int slash = part.LastIndexOf('/') + 1;
            string dir = part.Substring(0, slash);
            var xml = Xml(dir + "_rels/" + part.Substring(slash) + ".rels");
            if (xml == null) return map;
            foreach (var rel in xml.Elements())
            {
                string id = (string)rel.Attribute("Id");
                string target = (string)rel.Attribute("Target");
                if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(target)) continue;
                if (string.Equals((string)rel.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                string normalized = NormalizePath(dir, target);
                if (normalized != null)
                    map[id] = new Relationship { Type = (string)rel.Attribute("Type"), Target = normalized };
            }
            return map;
        }

        private static string NormalizePath(string baseDir, string target)
        {
            string clean = Uri.UnescapeDataString(target.Replace('\\', '/'));
            int hash = clean.IndexOf('#');
            if (hash >= 0) clean = clean.Substring(0, hash);
            string combined = clean.StartsWith("/", StringComparison.Ordinal) ? clean.Substring(1) : baseDir + clean;
            var segments = new List<string>();
            foreach (string segment in combined.Split('/'))
            {
                if (segment.Length == 0 || segment == ".") continue;
                if (segment == "..")
                {
                    if (segments.Count == 0) return null;
                    segments.RemoveAt(segments.Count - 1);
                }
                else segments.Add(segment);
            }
            return segments.Count == 0 ? null : string.Join("/", segments);
        }

        internal ZipArchiveEntry RelatedEntry(string part, string id)
        {
            Relationship rel;
            return Relationships(part).TryGetValue(id, out rel) ? zip.GetEntry(rel.Target) : null;
        }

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

        internal byte[] ReadEntry(ZipArchiveEntry entry)
        {
            lock (ioLock)
            {
                if (disposed || entry == null || entry.Length <= 0 || entry.Length > int.MaxValue) return null;
                try
                {
                    var bytes = new byte[(int)entry.Length];
                    using (var stream = entry.Open())
                    {
                        int offset = 0;
                        while (offset < bytes.Length)
                        {
                            int n = stream.Read(bytes, offset, bytes.Length - offset);
                            if (n == 0) return null;
                            offset += n;
                        }
                    }
                    return bytes;
                }
                catch (IOException) { return null; }
                catch (InvalidDataException) { return null; }
            }
        }

        public void Dispose()
        {
            lock (ioLock)
            {
                if (disposed) return;
                disposed = true;
                zip.Dispose();
            }
        }
    }
}
