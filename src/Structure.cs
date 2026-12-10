using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal class Claim
    {
        public int number,paragraph,count;
        public string text="",kind="";
        public List<int> refs=new List<int>();
        public List<int> paragraphs=new List<int>();
        public bool revised;
    }
    internal class Issue { public int paragraph; public string level,text; }
    internal class Occurrence { public string name,zone; public int paragraph,offset; }
    internal class Sign { public string sign;public List<Occurrence> hits=new List<Occurrence>(); }
    internal class Section {public int paragraph,level;public string title;}
    internal sealed partial class DocumentModel
    {
        public List<Claim> claims=new List<Claim>();
        public List<Issue> warnings=new List<Issue>();
        public List<Sign> signs=new List<Sign>();
        public List<Section> outline=new List<Section>();
        private static readonly Regex Heading=new Regex(@"^(?:权利要求书|说明书|说明书摘要|摘要附图|技术领域|背景技术|发明内容|实用新型内容|附图说明|具体实施方式|技术交底书|专利交底书|有益效果|实施例[一二三四五六七八九十百\d]+(?:[：:].{0,45})?)$");
        private static readonly Regex ClaimStart=new Regex(@"^\s*[（(]?([0-9]{1,5})\s*[）).．、]\s*(.*)$",RegexOptions.Singleline);
        private static readonly Regex RefList=new Regex(@"(?:权利要求|权项|权)\s*([0-9]+(?:\s*(?:至|到|[-~～—–、,，]|或|和|及|与)\s*(?:(?:权利要求|权项|权)\s*)?[0-9]+)*)");
        private static string ShortTitle(string text){return Regex.Replace(text.Trim(),@"[\s：:]+$","").Replace(" ","").Replace("　","");}
        public void Analyze()
        {
            bool inClaims=false,seenContent=false; Claim current=null;
            foreach(var p in paragraphs){
                string text=p.text.Trim(); if(text=="")continue;
                string title=ShortTitle(text);var heading=Heading.IsMatch(title);
                if(p.level>0||heading)outline.Add(new Section{paragraph=p.id,level=p.level>0?p.level:title.StartsWith("实施例")?2:1,title=text});
                if(title=="权利要求书"){inClaims=true;current=null;seenContent=true;continue;}
                if(heading){inClaims=false;current=null;}
                var m=ClaimStart.Match(text);
                if(!seenContent && m.Success && m.Groups[1].Value=="1" && Package.FirstClaim.IsMatch(text))inClaims=true;
                seenContent=true;
                if(!inClaims)continue;
                if(m.Success && !p.inTable){
                    current=new Claim{paragraph=p.id,number=int.Parse(m.Groups[1].Value)};
                    claims.Add(current);
                }
                if(current!=null){current.text+=(current.paragraphs.Count==0?"":"\n")+p.text;current.paragraphs.Add(p.id);current.revised|=p.revised;}
            }
            foreach(var c in claims)AnalyzeClaim(c);
            for(int i=0;i<claims.Count;i++){
                var c=claims[i];if(c.number!=i+1)Warn(c,"error","编号应为权"+(i+1)+"，此处为权"+c.number+"。");
                if(claims.Count(x=>x.number==c.number)>1)Warn(c,"error","权"+c.number+" 重复编号。");
                foreach(int r in c.refs){
                    var other=claims.FirstOrDefault(x=>x.number==r);
                    if(other==null||r>=c.number)Warn(c,"error","权"+c.number+" 引用权"+r+(other==null?"，该权项不存在。":r==c.number?"，属于自引用。":"，引用了后项。"));
                    if(c.refs.Count>1 && other!=null && other.refs.Count>1)Warn(c,"error","多项从权"+c.number+" 引用了多项从权"+r+"。");
                }
            }
            AnalyzeSigns();defaultTab=comments.Count+revisions.Count>0?"reviews":claims.Count>0?"claims":outline.Count>0?"outline":"none";
        }
        private void Warn(Claim c,string level,string text){warnings.Add(new Issue{paragraph=c.paragraph,level=level,text=text});}
        private void AnalyzeClaim(Claim c)
        {
            string stripped=ClaimStart.Replace(c.text,"$2",1);
            string lead=Regex.Split(stripped,@"其特征在于|[；;。]")[0];
            var refs=new SortedSet<int>();
            foreach(Match m in RefList.Matches(lead)){
                string list=m.Groups[1].Value;
                foreach(Match digit in Regex.Matches(list,@"\d+")){int v;if(int.TryParse(digit.Value,out v))refs.Add(v);}
                foreach(Match range in Regex.Matches(list,@"(\d+)\s*(?:至|到|[-~～—–])\s*(?:权利要求|权项|权)?\s*(\d+)")){
                    int a,b;if(int.TryParse(range.Groups[1].Value,out a)&&int.TryParse(range.Groups[2].Value,out b)&&b>=a&&(long)b-a<2048 && b<int.MaxValue)for(int n=a;n<=b;n++)refs.Add(n);
                    else Warn(c,"warn","权"+c.number+" 的引用区间需核查。");
                }
            }
            c.refs=refs.ToList();bool unclear=refs.Count==0 && Regex.IsMatch(lead,"权利要求|根据前述|如前述");
            c.kind=unclear?"待核查":refs.Count==0?"独权":refs.Count==1?"从权":"多项从权";
            c.count=Regex.Replace(stripped,@"\s","").Length;
            if(unclear)Warn(c,"warn","权"+c.number+" 的引用句式需核查。");
            if(refs.Count>1 && !Regex.IsMatch(lead,"任[一意]|任何一|之一|或者|或"))Warn(c,"warn","核查权"+c.number+" 是否择一引用在前权项。");
            if(c.count<15)Warn(c,"warn","权"+c.number+" 不足 15 字，请核对断行与内容。");
            if(c.kind=="独权" && c.count>600)Warn(c,"warn","独权"+c.number+" 超过 600 字，可核对表述。");
        }
        private static readonly Regex AfterName=new Regex(@"(?<name>[\u3400-\u9fff]{1,32})\s*[（(]?\s*(?<sign>\d{1,6}[a-zA-Z]?)\s*[）)]?(?![A-Za-z0-9])");
        private static readonly Regex BeforeName=new Regex(@"(?:^|[；;，,：:\s])(?<sign>\d{1,6}[a-zA-Z]?)\s*(?:[-—、：:，,]|为|指)\s*(?<name>[\u3400-\u9fff]{1,24})");
        private static string Name(string source)
        {
            var cuts=Regex.Split(source,@"其特征在于|还包括|包括|设有|具有|装有|安装有|连接有|连接至|与所述|所述|上述|该|设置于|固定于|连接|分别为|以及|及|和|与|或|的");
            return cuts.Last().Trim();
        }
        private void AnalyzeSigns()
        {
            var bySign=new Dictionary<string,Sign>();var zone=new Dictionary<int,string>();
            foreach(var c in claims)foreach(var p in c.paragraphs)zone[p]=c.kind=="独权"?"独":"从";
            string section="";bool scoped=outline.Any(x=>new[]{"附图说明","具体实施方式","权利要求书"}.Contains(ShortTitle(x.title)));
            foreach(var p in paragraphs) {
                string z;if(!zone.TryGetValue(p.id,out z))z="说";
                string title=ShortTitle(p.text);
                if(Heading.IsMatch(title) && !title.StartsWith("实施例"))section=title;
                if(scoped && z=="说" && section!="附图说明" && section!="具体实施方式")continue;
                var used=new HashSet<int>();
                foreach(var regex in new[]{BeforeName,AfterName})foreach(Match match in regex.Matches(p.text)) {
                    Group sg=match.Groups["sign"];string sign=sg.Value,n=Name(match.Groups["name"].Value);
                    if(n.Length<1 || n.Length>16 || Regex.IsMatch(n,@"(?:图|实施例|步骤|权利要求|权项|权|表|年|第|温度|长度|直径|电压|压力|频率)$") || used.Contains(sg.Index))continue;
                    if(Regex.IsMatch(sign,@"^20(?:2\d|3[0-5])$"))continue;
                    string around=p.text.Substring(sg.Index);
                    if(Regex.IsMatch(around,@"^\d+(?:\.\d|(?:mm|cm|km|m|MPa|Pa|kHz|Hz|kV|V|mA|A|kg|g|℃|°|%|年|秒|毫米|厘米)(?![A-Za-z]))",RegexOptions.IgnoreCase))continue;
                    if(sg.Index>0 && (char.IsDigit(p.text[sg.Index-1]) || p.text[sg.Index-1]=='.'))continue;
                    used.Add(sg.Index);Sign item;if(!bySign.TryGetValue(sign,out item))bySign[sign]=item=new Sign{sign=sign};
                    item.hits.Add(new Occurrence{name=n,paragraph=p.id,offset=sg.Index,zone=z});
                }
            }
            signs=bySign.Values.OrderBy(x=>int.Parse(Regex.Match(x.sign,@"^\d+").Value)).ThenBy(x=>x.sign).ToList();
        }
    }
}
