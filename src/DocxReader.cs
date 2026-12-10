using System;
using System.IO;
using System.IO.Compression;
using System.Drawing;
using System.Drawing.Imaging;
using System.Xml.Linq;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Collections.Generic;
using System.Threading;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class DocxReader
    {
        private static readonly XNamespace W=Package.W,M=Package.M;
        private readonly Package pkg;
        private readonly string folder;
        private readonly CancellationToken token;
        private readonly DocumentModel doc=new DocumentModel();
        private readonly XElement body,styles,nums;
        private readonly List<XElement> notes=new List<XElement>();
        private readonly Dictionary<XElement,int> ids=new Dictionary<XElement,int>();
        private readonly Dictionary<XElement,string> anchors=new Dictionary<XElement,string>();
        private readonly Dictionary<XElement,MathContent> maths=new Dictionary<XElement,MathContent>();
        private readonly Dictionary<string,string> media=new Dictionary<string,string>();
        private readonly Dictionary<string,Review> byId=new Dictionary<string,Review>();
        private readonly Dictionary<XElement,Dictionary<string,string>> rels=new Dictionary<XElement,Dictionary<string,string>>();
        private readonly Dictionary<string,XElement> noteById=new Dictionary<string,XElement>();
        private readonly HashSet<string> active=new HashSet<string>();
        private readonly Dictionary<string,StringBuilder> quotes=new Dictionary<string,StringBuilder>();
        private readonly Dictionary<string,Tuple<int,int>> points=new Dictionary<string,Tuple<int,int>>();
        private readonly Dictionary<int,string> localText=new Dictionary<int,string>();
        private Numbering numbering;
        private string mode;
        private int current;
        private DocxReader(Package package,string path,string folder,CancellationToken token)
        {
            pkg=package;this.folder=folder;this.token=token;doc.fileName=Path.GetFileName(path);
            var main=pkg.Xml("word/document.xml",true);
            body=main.Element(W+"body");if(body==null)throw new InvalidDataException("主文档格式不符，缺少 Word 正文。");
            LoadRelationships(main,"document");
            styles=pkg.Xml("word/styles.xml");nums=pkg.Xml("word/numbering.xml");
            foreach(string part in new[]{"footnote","endnote"}) {
                var root=pkg.Xml("word/"+part+"s.xml");if(root==null)continue;
                LoadRelationships(root,part+"s");
                foreach(var n in root.Elements(W+part).Where(x=>Package.Val(x,"type")=="")) {notes.Add(n);noteById[part+Package.Val(n,"id")]=n;}
            }
            ReadComments();
            foreach(var root in new[]{body}.Concat(notes)) {
                foreach(var p in root.Descendants(W+"p")) ids[p]=ids.Count+1;
                IndexChanges(root);
            }
        }
        public static DocumentModel Read(string path,string folder,CancellationToken token) {
            using(var pkg=new Package(path)) return new DocxReader(pkg,path,folder,token).Render();
        }
        private static string Enc(string s){return WebUtility.HtmlEncode(s??"");}
        private static string Date(string raw) {
            DateTimeOffset dt;return DateTimeOffset.TryParse(raw,out dt)?dt.ToLocalTime().ToString("yyyy-MM-dd HH:mm"):raw;
        }
        private void LoadRelationships(XElement root,string part)
        {
            var r=pkg.Xml("word/_rels/"+part+".xml.rels");
            var map=new Dictionary<string,string>();
            if(r!=null)foreach(var x in r.Elements()) {
                string id=(string)x.Attribute("Id"), target=(string)x.Attribute("Target");
                if(id==null || target==null || (string)x.Attribute("TargetMode")=="External")continue;
                Uri u;if(Uri.TryCreate(new Uri("https://package.invalid/word/"+part+".xml"),target,out u) && u.Host=="package.invalid")
                    map[id]=Uri.UnescapeDataString(u.AbsolutePath.TrimStart('/'));
            }
            rels[root]=map;
        }
        private void ReadComments()
        {
            var root=pkg.Xml("word/comments.xml");if(root==null)return;
            XNamespace w14="http://schemas.microsoft.com/office/word/2010/wordml",w15="http://schemas.microsoft.com/office/word/2012/wordml";
            var paraToId=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            foreach(var el in root.Elements(W+"comment")) {
                var c=new Review{id=Package.Val(el,"id"),author=Package.Val(el,"author"),date=Date(Package.Val(el,"date")),text=string.Join("\n",el.Descendants(W+"p").Select(CommentText))};
                byId[c.id]=c;doc.comments.Add(c);
                foreach(var p in el.Descendants(W+"p")) {string id=(string)p.Attribute(w14+"paraId"); if(id!=null)paraToId[id]=c.id;}
            }
            var ext=pkg.Xml("word/commentsExtended.xml");
            if(ext!=null)foreach(var e in ext.Elements()) {
                string id,parent;
                if(!paraToId.TryGetValue((string)e.Attribute(w15+"paraId")??"",out id))continue;
                var c=byId[id];c.done=new[]{"1","true"}.Contains((string)e.Attribute(w15+"done"));
                if(paraToId.TryGetValue((string)e.Attribute(w15+"paraIdParent")??"",out parent) && parent!=id)c.parent=parent;
            }
        }
        private static string CommentText(XElement p) {
            return string.Concat(p.Descendants().Select(x=>x.Name==W+"br"?"\n":x.Name==W+"tab"?"\t":x.Name==W+"t"||x.Name==W+"delText"?x.Value:""));
        }
        private static bool Old(string k){return k=="del"||k=="moveFrom";}
        private static bool Hidden(string name,string mode){return mode=="final" && Old(name) || mode=="original" && (name=="ins"||name=="moveTo");}
        private static XElement Mark(XElement props){return props==null?null:props.Elements().FirstOrDefault(x=>x.Name.Namespace==W && new[]{"ins","del","moveFrom","moveTo"}.Contains(x.Name.LocalName));}
        private void IndexChanges(XElement root)
        {
            foreach(var e in root.Descendants().Where(x=>x.Name.Namespace==W && Package.Changes.Contains(x.Name.LocalName))) {
                token.ThrowIfCancellationRequested();
                var p=e.Ancestors(W+"p").FirstOrDefault()??e.Ancestors(W+"tr").SelectMany(r=>r.Descendants(W+"p")).FirstOrDefault();
                int id=p==null?0:ids[p];
                string k=e.Name.LocalName,a="r"+(anchors.Count+1),author=Package.Val(e,"author"),text=Package.Text(e);
                anchors[e]=a;
                if(e.Parent.Name==W+"trPr")text=string.Join(" | ",e.Parent.Parent.Elements(W+"tc").Select(Package.Text));
                else if(text=="")text=k.EndsWith("Change")?"格式修改":"段落标记";
                var prev=e.ElementsBeforeSelf().LastOrDefault();
                var last=doc.revisions.LastOrDefault();
                if(k=="ins" && prev!=null && prev.Name==W+"del" && last!=null && last.kind=="删除" && last.author==author && last.oldAnchor==anchors[prev]) {
                    last.kind="替换";last.newAnchor=a;last.newText=text;continue;
                }
                var c=new Change{id=a,paragraph=id,author=author,date=Date(Package.Val(e,"date")),kind=k=="ins"?"新增":k=="del"?"删除":k=="moveFrom"?"移出":k=="moveTo"?"移入":"格式修改"};
                if(Old(k)){c.oldAnchor=a;c.oldText=text;}else{c.newAnchor=a;c.newText=text;}
                doc.revisions.Add(c);
            }
        }
        private DocumentModel Render()
        {
            foreach(string state in new[]{"markup","original","final"}) {
                mode=state;numbering=new Numbering(nums,styles);
                active.Clear();quotes.Clear();points.Clear();localText.Clear();
                var plain=new StringBuilder();
                var html=new StringBuilder(Blocks(body,plain));
                if(notes.Count>0) {
                    html.Append("<section class='notes'><h3>注释</h3>");plain.AppendLine().AppendLine("注释");
                    foreach(var n in notes){active.Clear();string label="[注"+Package.Val(n,"id")+"] ";html.Append(Enc(label));plain.Append(label);html.Append(Blocks(n,plain));} html.Append("</section>");
                }
                doc.views[state]=html.ToString();
                if(state=="final")doc.fullText=plain.ToString().TrimEnd('\r','\n');
                if(state!="markup")foreach(var c in doc.comments) {
                    StringBuilder quote;string value=quotes.TryGetValue(c.id,out quote)?quote.ToString():"";
                    Tuple<int,int> point;string paragraph;
                    if(value=="" && points.TryGetValue(c.id,out point) && localText.TryGetValue(point.Item1,out paragraph)){
                        int pos=Math.Min(paragraph.Length,point.Item2);int start=Math.Max(0,pos-30);
                        value=paragraph.Substring(start,Math.Min(paragraph.Length,pos+30)-start);
                    }
                    if(state=="final")c.quoteFinal=value;else c.quoteOriginal=value;
                }
            }
            return doc;
        }
        private IEnumerable<XElement> Children(XElement container) {
            foreach(var x in container.Elements()) {
                if(x.Name==W+"p"||x.Name==W+"tbl"||x.Name==W+"tr"||x.Name==W+"tc"){yield return x;continue;}
                if(x.Name==W+"sdt" || x.Name==W+"sdtContent" || x.Name==W+"customXml" || x.Name.Namespace==W && Package.Changes.Contains(x.Name.LocalName) && !Hidden(x.Name.LocalName,mode))
                    foreach(var child in Children(x))yield return child;
            }
        }
        private string Blocks(XElement container,StringBuilder plain)
        {
            var output=new StringBuilder(); bool merged=false;
            Paragraph group=null; var groupText=new StringBuilder();
            foreach(var el in Children(container)) {
                token.ThrowIfCancellationRequested();
                if(el.Name==W+"tbl") {
                    if(merged){output.Append("</p>");plain.AppendLine();merged=false;}
                    output.Append(Table(el,plain));continue;
                }
                if(el.Name!=W+"p")continue;
                current=ids[el];var pr=el.Element(W+"pPr");var marker=Mark(pr==null?null:pr.Element(W+"rPr"));
                bool join=marker!=null && Hidden(marker.Name.LocalName,mode);
                var text=new StringBuilder();string content=Inline(el,text);
                localText[current]=text.ToString();
                // An entirely removed item contributes neither a number nor an empty paragraph.
                if(join && text.Length==0 && !content.Contains("<img") && !content.Contains("<math"))continue;
                if(!merged) {
                    string prefix=numbering.Next(el,mode);
                    group=new Paragraph{id=current,level=numbering.Heading(el),inTable=el.Ancestors(W+"tc").Any()};
                    groupText.Clear();groupText.Append(prefix);
                    if(mode=="final")doc.paragraphs.Add(group);
                    output.Append("<p id='p").Append(current).Append("' style='").Append(ParagraphStyle(pr)).Append("'>").Append(Enc(prefix));
                    plain.Append(prefix);
                } else output.Append("<span id='p").Append(current).Append("'></span>");
                group.revised|=el.Descendants().Any(x=>anchors.ContainsKey(x));
                groupText.Append(text);group.text=groupText.ToString();
                output.Append(content);plain.Append(text);
                merged=join;
                if(!join){output.Append("</p>");plain.AppendLine();}
            }
            if(merged){output.Append("</p>");plain.AppendLine();}
            return output.ToString();
        }
        private static string ParagraphStyle(XElement pr) {
            if(pr==null)return "";
            string align=Package.Val(pr.Element(W+"jc"));var ind=pr.Element(W+"ind");
            return "text-align:"+(align=="center"?"center":align=="right"?"right":align=="both"?"justify":"left")+";text-indent:"+(Numbering.Integer(Package.Val(ind,"firstLine"),0)/20.0).ToString(System.Globalization.CultureInfo.InvariantCulture)+"pt";
        }
        private string Table(XElement tbl,StringBuilder plain)
        {
            var table=new XElement("table");var prev=new Dictionary<int,XElement>();
            foreach(var row in Children(tbl).Where(x=>x.Name==W+"tr")) {
                var change=Mark(row.Element(W+"trPr"));
                if(change!=null && Hidden(change.Name.LocalName,mode))continue;
                var tr=new XElement("tr");table.Add(tr);
                if(change!=null){tr.SetAttributeValue("id",anchors[change]);tr.SetAttributeValue("class",mode=="markup"?change.Name.LocalName:"");}
                int col=0;bool first=true;var next=new Dictionary<int,XElement>();
                foreach(var cell in Children(row).Where(x=>x.Name==W+"tc")) {
                    var pr=cell.Element(W+"tcPr")??new XElement("empty");
                    int span=Math.Max(1,Math.Min(256,Numbering.Integer(Package.Val(pr.Element(W+"gridSpan")),1)));
                    var merge=pr.Element(W+"vMerge");XElement td;
                    if(!first)plain.Append('\t');first=false;
                    if(merge!=null && Package.Val(merge)!="restart" && prev.TryGetValue(col,out td)) {
                        td.SetAttributeValue("rowspan",((int?)td.Attribute("rowspan")??1)+1);next[col]=td;
                    } else {
                        td=new XElement("td"); tr.Add(td);if(merge!=null)next[col]=td;
                        var cellText=new StringBuilder();string h=Blocks(cell,cellText);plain.Append(cellText.ToString().TrimEnd('\r','\n'));
                        td.Value=h; if(span>1)td.SetAttributeValue("colspan",span);
                        string color=Package.Val(pr.Element(W+"shd"),"fill"),v=Package.Val(pr.Element(W+"vAlign"));
                        td.SetAttributeValue("style",(Regex.IsMatch(color,"^[A-Fa-f0-9]{6}$")?"background:#"+color+";":"")+"vertical-align:"+(v=="center"?"middle":v=="bottom"?"bottom":"top")+CellBorders(pr,tbl));
                    }
                    col+=span;
                }
                prev=next;plain.AppendLine();
            }
            var html=new StringBuilder("<div class='table-wrap'><table>");
            foreach(var tr in table.Elements()){html.Append("<tr"+Attrs(tr)+">");foreach(var td in tr.Elements())html.Append("<td"+Attrs(td)+">"+td.Value+"</td>");html.Append("</tr>");}
            return html.Append("</table></div>").ToString();
        }
        private static string CellBorders(XElement pr,XElement table) {
            string css="";var cb=pr.Element(W+"tcBorders");var tb=table.Elements(W+"tblPr").Elements(W+"tblBorders").FirstOrDefault();
            foreach(string side in new[]{"top","left","bottom","right"}) {
                var b=(cb==null?null:cb.Element(W+side))??(tb==null?null:tb.Element(W+side));if(b==null)continue;
                string line=Package.Val(b),color=Package.Val(b,"color");css+=";border-"+side+":"+(line=="none"||line=="nil"?"none":Math.Max(1,Numbering.Integer(Package.Val(b,"sz"),4)/6)+"px "+(line=="dashed"?"dashed":line=="dotted"?"dotted":line=="double"?"double":"solid")+" "+(Regex.IsMatch(color,"^[0-9a-fA-F]{6}$")?"#"+color:"#a8afb8"));
            }return css;
        }
        private static string Attrs(XElement el){return string.Concat(el.Attributes().Select(a=>" "+a.Name+"=\""+Enc(a.Value)+"\""));}
        private string Inline(XElement el,StringBuilder text)
        {
            token.ThrowIfCancellationRequested();
            string n=el.Name.LocalName;
            if(el.Name==M+"oMath") {
                MathContent math;if(!maths.TryGetValue(el,out math))maths[el]=math=new MathContent(el);
                return Fragment(math.Linear,"<span class='math' data-linear=\""+Enc(math.Linear)+"\">"+math.Html+"</span>",text);
            }
            if(n=="oMathPara")return "<span class='equation'>"+Inner(el,text)+"</span>";
            if(el.Name.Namespace==W && Package.Changes.Contains(n)) {
                if(Hidden(n,mode))return "";
                string content=Inner(el,text);
                return "<span id='"+anchors[el]+"' class='"+(mode=="markup"?n:"")+"' title=\""+Enc(Package.Val(el,"author")+" · "+Date(Package.Val(el,"date")))+"\">"+content+"</span>";
            }
            if(n=="pPr"||n=="rPr") {
                if(mode!="markup")return "";
                return string.Concat(el.Descendants().Where(x=>anchors.ContainsKey(x)).Select(x=>"<span class='mark-change' id='"+anchors[x]+"' title=\""+Enc(Package.Val(x,"author"))+"\">"+(x.Name.LocalName.EndsWith("Change")?"格式":"¶")+"</span>"));
            }
            if(n=="commentRangeStart"||n=="commentRangeEnd"||n=="commentReference"){
                string id=Package.Val(el,"id");Review c;
                if(!byId.TryGetValue(id,out c))return "";
                if(n=="commentRangeEnd"){active.Remove(id);return "";}
                if(n=="commentRangeStart")active.Add(id);
                if(!points.ContainsKey(id)){points[id]=Tuple.Create(current,text.Length);c.paragraph=current;}
                return "<span data-point=\""+Enc(id)+"\"></span>";
            }
            if(n=="t"||n=="delText"||n=="tab"||n=="br"||n=="cr"||n=="noBreakHyphen"){
                string v=n=="tab"?"\t":n=="br"||n=="cr"?"\n":n=="noBreakHyphen"?"‑":el.Value;
                return Fragment(v,Enc(v),text);
            }
            if(n=="footnoteReference"||n=="endnoteReference"){
                string id=Package.Val(el,"id");XElement note;string key=n.Replace("Reference","")+id;
                return Fragment("[注"+id+"]","<sup title=\""+Enc(noteById.TryGetValue(key,out note)?Package.Text(note):"")+"\">[注"+Enc(id)+"]</sup>",text);
            }
            if(n=="blip"||n=="imagedata"){
                string id=(string)el.Attribute(Package.R+(n=="blip"?"embed":"id"));return Fragment("[图片]",ImageHtml(el,id),text);
            }
            if(n=="AlternateContent"){var branch=el.Elements().FirstOrDefault(x=>x.Name.LocalName=="Choice" && x.Descendants().Any(y=>y.Name.LocalName=="blip"))??el.Elements().LastOrDefault();return branch==null?"":Inner(branch,text);}
            if(n=="r"){
                var pr=el.Element(W+"rPr");if(mode=="original" && pr!=null)pr=pr.Elements(W+"rPrChange").Elements(W+"rPr").FirstOrDefault()??pr;
                int start=text.Length;
                string content=Inner(el,text);
                string vert=Package.Val(pr==null?null:pr.Element(W+"vertAlign"));
                if((vert=="subscript"||vert=="superscript") && text.Length>start){
                    string raw=text.ToString(start,text.Length-start);
                    const string digits="0123456789+-=()";
                    string glyphs=vert=="subscript"?"₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎":"⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾";
                    string linear=raw.All(ch=>digits.Contains(ch))?new string(raw.Select(ch=>glyphs[digits.IndexOf(ch)]).ToArray()):(vert=="subscript"?"_(":"^(")+raw+")";
                    text.Length=start;text.Append(linear);
                }
                return pr==null?content:"<span style='"+RunStyle(pr)+"'>"+content+"</span>";
            }
            if(n=="instrText"||n=="delInstrText"||n=="objectEmbed")return "";
            return Inner(el,text);
        }
        private string Inner(XElement e,StringBuilder t){return string.Concat(e.Elements().Select(x=>Inline(x,t)));}
        private string Fragment(string plain,string html,StringBuilder text) {
            text.Append(plain);if(active.Count==0)return html;
            foreach(string id in active){StringBuilder b;if(!quotes.TryGetValue(id,out b))quotes[id]=b=new StringBuilder();b.Append(plain);}
            return "<span class='commented' data-cids=\""+Enc(string.Join(",",active))+"\">"+html+"</span>";
        }
        private static bool On(XElement p,string name) {var e=p.Element(W+name);return e!=null && !new[]{"0","false","off","none"}.Contains(Package.Val(e));}
        private static string RunStyle(XElement p) {
            var s=new StringBuilder();if(On(p,"b"))s.Append("font-weight:700;");if(On(p,"i"))s.Append("font-style:italic;");if(On(p,"u"))s.Append("text-decoration:underline;");
            string vert=Package.Val(p.Element(W+"vertAlign"));if(vert=="superscript"||vert=="subscript")s.Append("font-size:.78em;vertical-align:"+ (vert=="subscript"?"sub":"super")+";");
            string color=Package.Val(p.Element(W+"color"));if(Regex.IsMatch(color,"^[0-9a-fA-F]{6}$"))s.Append("color:#"+color+";");
            string bg=Package.Val(p.Element(W+"highlight"));if(Regex.IsMatch(bg,"^(yellow|cyan|green|magenta|red|blue|lightGray|darkGray|black|white)$"))s.Append("background:"+bg+";");
            return s.ToString();
        }
        private string ImageHtml(XElement el,string id)
        {
            string part=null; Dictionary<string,string> map;
            if(id==null || !rels.TryGetValue(el.Ancestors().Last(),out map) || !map.TryGetValue(id,out part))return "[图片缺少媒体关系]";
            string result;if(media.TryGetValue(part,out result))return result;
            try {
                var entry=pkg.Zip.GetEntry(part);if(entry==null)throw new InvalidDataException();
                string ext=Path.GetExtension(part).ToLowerInvariant();
                bool convert=new[]{".emf",".wmf",".tif",".tiff"}.Contains(ext);
                if(!convert && !new[]{".png",".jpg",".jpeg",".gif",".bmp",".webp"}.Contains(ext))throw new InvalidDataException();
                string name=Path.GetFileName(folder)+"-"+(media.Count+1)+(convert?".png":ext);
                Directory.CreateDirectory(Path.Combine(folder,"media"));
                string dest=Path.Combine(folder,"media",name);
                using(var src=entry.Open()) {
                    if(convert){
                        using(var memory=new MemoryStream()){src.CopyTo(memory);memory.Position=0;using(var img=Image.FromStream(memory)){
                            double scale=Math.Min(2,Math.Min(8192.0/Math.Max(1,img.Width),8192.0/Math.Max(1,img.Height)));
                            using(var bmp=new Bitmap(Math.Max(1,(int)(img.Width*scale)),Math.Max(1,(int)(img.Height*scale))))
                            {using(var g=Graphics.FromImage(bmp)){g.Clear(Color.White);g.DrawImage(img,0,0,bmp.Width,bmp.Height);}bmp.Save(dest,ImageFormat.Png);}
                        }}
                    }else using(var target=File.Create(dest))src.CopyTo(target);
                }
                result="<img loading='lazy' src='media/"+name+"' alt='文档插图'>";
            }catch(Exception){result="[图片无法渲染："+Enc(Path.GetFileName(part))+"]";}
            return media[part]=result;
        }
    }
}
