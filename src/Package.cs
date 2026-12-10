using System;
using System.IO;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using System.Linq;
using System.Collections.Generic;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class Package : IDisposable
    {
        public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        public static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        internal static readonly HashSet<string> Changes = new HashSet<string>(StringComparer.Ordinal) {
            "ins","del","moveFrom","moveTo","pPrChange","rPrChange","sectPrChange",
            "tblPrChange","tblPrExChange","tblGridChange","trPrChange","tcPrChange",
            "cellIns","cellDel","cellMerge","numberingChange"
        };
        internal readonly ZipArchive Zip;
        public Package(string path)
        {
            var f = new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
            try { Zip = new ZipArchive(f,ZipArchiveMode.Read,false); }
            catch(InvalidDataException ex) {
                f.Position=0;
                var header=new byte[8];f.Read(header,0,header.Length);
                f.Dispose();
                if(BitConverter.ToString(header)=="D0-CF-11-E0-A1-B1-1A-E1")
                    throw new InvalidDataException(StorageInfo.Encrypted(path)?"该文档已加密，请在 Word 中输入密码。":"文件为旧版复合文档，扩展名与 DOCX 不符。",ex);
                throw new InvalidDataException(header[0]==0x50 && header[1]==0x4b?"DOCX 压缩包已损坏，请在 Word 中检查。":"文件格式与 DOCX 不符。",ex);
            }
            catch { f.Dispose(); throw; }
        }
        public XmlReader Reader(ZipArchiveEntry e) {
            return XmlReader.Create(e.Open(), new XmlReaderSettings { CloseInput=true,DtdProcessing=DtdProcessing.Prohibit, XmlResolver=null,MaxCharactersInDocument=150000000 });
        }
        public XElement Xml(string part,bool required=false)
        {
            var e=Zip.GetEntry(part);
            if(e==null) { if(required) throw new InvalidDataException("缺少 "+part); return null; }
            using(var r=Reader(e)) return XElement.Load(r,LoadOptions.PreserveWhitespace);
        }
        public static string Val(XElement e,string key="val") { return e==null ? "" : (string)e.Attribute(W+key)??""; }
        // Resolve only internal header/footer relationships. Stale relationships can remain
        // after a section was removed, so consult the active section references as well.
        internal IEnumerable<string> StoryParts(HashSet<string> headerReferences)
        {
            const string mainPart = "word/document.xml";
            yield return mainPart;
            foreach (string part in new[] {"word/footnotes.xml","word/endnotes.xml"})
                if (Zip.GetEntry(part)!=null) yield return part;

            if (headerReferences.Count==0) yield break;
            var relationships=Xml("word/_rels/document.xml.rels");
            if (relationships==null) yield break;
            var headers=relationships.Elements().Where(rel=>
                (string)rel.Attribute("TargetMode")!="External" &&
                ((string)rel.Attribute("Type")==R.NamespaceName+"/header" ||
                 (string)rel.Attribute("Type")==R.NamespaceName+"/footer"));

            var emitted=new HashSet<string>(StringComparer.Ordinal);
            var main=new Uri("https://package.invalid/"+mainPart);
            foreach (var rel in headers) {
                string target=(string)rel.Attribute("Target");
                Uri resolved;
                if (string.IsNullOrEmpty(target) || !headerReferences.Contains((string)rel.Attribute("Id")) ||
                    !Uri.TryCreate(main,target,out resolved) || resolved.Scheme!=main.Scheme ||
                    resolved.Authority!=main.Authority) continue;
                string part=Uri.UnescapeDataString(resolved.AbsolutePath.TrimStart('/'));
                if (Zip.GetEntry(part)!=null && emitted.Add(part)) yield return part;
            }
        }

        private static void RememberHeaderReference(XmlReader reader,HashSet<string> references)
        {
            if (reader.LocalName!="headerReference" && reader.LocalName!="footerReference") return;
            string id=reader.GetAttribute("id",R.NamespaceName);
            if (!string.IsNullOrEmpty(id)) references.Add(id);
        }

        private HashSet<string> CommentIds()
        {
            var result=new HashSet<string>(StringComparer.Ordinal);
            var entry=Zip.GetEntry("word/comments.xml");
            if (entry==null) return result;
            using (var reader=Reader(entry)) {
                while (reader.Read()) {
                    if (reader.NodeType!=XmlNodeType.Element || reader.Depth!=1 ||
                        reader.NamespaceURI!=W.NamespaceName || reader.LocalName!="comment") continue;
                    string id=reader.GetAttribute("id",W.NamespaceName);
                    if (!string.IsNullOrEmpty(id)) result.Add(id);
                }
            }
            return result;
        }

        public static bool HasReviews(string path)
        {
            using (var pkg=new Package(path)) {
                var commentIds=pkg.CommentIds();
                var headers=new HashSet<string>(StringComparer.Ordinal);
                foreach (string part in pkg.StoryParts(headers)) {
                    var entry=pkg.Zip.GetEntry(part);
                    if (entry==null) return false;
                    using (var reader=pkg.Reader(entry)) {
                        int skippedDepth=-1;
                        while (reader.Read()) {
                            if (skippedDepth>=0) {
                                if (reader.Depth==skippedDepth) skippedDepth=-1;
                                continue;
                            }
                            if (reader.NodeType!=XmlNodeType.Element || reader.NamespaceURI!=W.NamespaceName) continue;
                            string name=reader.LocalName;
                            if (name=="footnote" || name=="endnote") {
                                string kind=reader.GetAttribute("type",W.NamespaceName);
                                if (!string.IsNullOrEmpty(kind) && kind!="normal" && !reader.IsEmptyElement) skippedDepth=reader.Depth;
                                continue;
                            }
                            if (Changes.Contains(name) || ((name=="commentReference" || name=="commentRangeStart" || name=="commentRangeEnd") &&
                                commentIds.Contains(reader.GetAttribute("id",W.NamespaceName)))) return true;
                            if (part=="word/document.xml") RememberHeaderReference(reader,headers);
                        }
                    }
                }
            }
            return false;
        }
        public void Dispose() { Zip.Dispose(); }
    }
}
