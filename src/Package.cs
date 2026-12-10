using System;
using System.IO;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using System.Linq;
using System.Collections.Generic;
using System.Text;
using System.Threading;
using System.Text.RegularExpressions;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class Package : IDisposable
    {
        public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        public static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        internal static readonly HashSet<string> Changes = new HashSet<string>{"ins","del","moveFrom","moveTo","pPrChange","rPrChange"};
        internal static readonly Regex FirstClaim = new Regex(@"^\s*(?:[（(]?1[）).．、]\s*)?一种.+?其特征在于");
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
        public static string Text(XElement e) { return e==null ? "" : string.Concat(e.Descendants().Where(x=>x.Name==W+"t"||x.Name==W+"delText"||x.Name==M+"t").Select(x=>x.Value)); }
        public static bool Perspective(string path,CancellationToken token)
        {
            using(var pkg=new Package(path)) {
                var text=new StringBuilder();
                foreach(var part in new[]{"comments","document","footnotes","endnotes"}) {
                    var entry=pkg.Zip.GetEntry("word/"+part+".xml");
                    if(entry==null) { if(part=="document") throw new InvalidDataException("缺少 Word 主文档。"); continue; }
                    using(var r=pkg.Reader(entry)) {
                        bool readText=false, numbered=false,seenParagraph=false; string styleId="";var paragraph=new StringBuilder();
                        while(r.Read()) {
                            token.ThrowIfCancellationRequested();
                            if(r.NodeType==XmlNodeType.Text && readText && paragraph.Length<8000) paragraph.Append(r.Value.Substring(0,Math.Min(r.Value.Length,8000-paragraph.Length)));
                            if(r.NamespaceURI!=W.NamespaceName) continue;
                            if(r.NodeType==XmlNodeType.Element) {
                                if(r.LocalName=="comment"||Changes.Contains(r.LocalName)) return true;
                                if(r.LocalName=="p") { paragraph.Clear(); numbered=false;styleId=""; }
                                if(r.LocalName=="pStyle")styleId=r.GetAttribute("val",W.NamespaceName)??"";
                                if(r.LocalName=="numPr") numbered=true;
                                readText=r.LocalName=="t" && !r.IsEmptyElement;
                            } else if(r.NodeType==XmlNodeType.EndElement) {
                                if(part=="document" && r.LocalName=="p" && text.Length<8000) {
                                    string p=paragraph.ToString();
                                    if(!seenParagraph && FirstClaim.IsMatch(p)){
                                        if(numbered || Regex.IsMatch(p,@"^\s*[（(]?1[）).．、]"))return true;
                                        if(styleId!=""){
                                            var probe=new XElement(W+"p",new XElement(W+"pPr",new XElement(W+"pStyle",new XAttribute(W+"val",styleId))));
                                            var num=new Numbering(pkg.Xml("word/numbering.xml"),pkg.Xml("word/styles.xml"));
                                            if(Regex.IsMatch(num.Next(probe,"final"),@"^\s*[（(]?1[）).．、]"))return true;
                                        }
                                    }
                                    if(!string.IsNullOrWhiteSpace(p))seenParagraph=true;
                                    text.Append(p.Substring(0,Math.Min(8000-text.Length,p.Length)));
                                }
                                readText=false;
                            }
                        }
                    }
                }
                string s=Path.GetFileNameWithoutExtension(path)+"\n"+text;
                return "权利要求书 具体实施方式 发明内容 附图说明 技术交底书 专利交底书 意见陈述书 审查意见通知书 第一次审查意见 第二次审查意见 检索报告 实用新型 独立权利要求 从属权利要求 根据权利要求 如权利要求".Split(' ').Any(s.Contains)
                    || "技术领域 背景技术 有益效果 实施例 本发明 本申请 现有技术 对比文件 创造性 新颖性 附图标记".Split(' ').Count(s.Contains)>=2;
            }
        }
        public void Dispose() { Zip.Dispose(); }
    }
}
