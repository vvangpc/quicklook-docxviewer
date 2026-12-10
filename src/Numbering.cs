using System;
using System.Linq;
using System.Collections.Generic;
using System.Xml.Linq;
using System.Text.RegularExpressions;
namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class Numbering
    {
        private readonly XElement definitions,styles;
        private readonly Dictionary<string,int?[]> counts=new Dictionary<string,int?[]>();
        private static readonly XNamespace W=Package.W;
        public Numbering(XElement defs,XElement styles) {definitions=defs;this.styles=styles;}
        internal static int Integer(string s,int fallback) {int v;return int.TryParse(s,out v)?v:fallback;}
        public IEnumerable<XElement> StyleChain(XElement paragraph)
        {
            string id=Package.Val(paragraph.Element(W+"pPr")==null?null:paragraph.Element(W+"pPr").Element(W+"pStyle"));
            var visited=new HashSet<string>();
            while(styles!=null && id!="" && visited.Add(id)) {
                var style=styles.Elements(W+"style").FirstOrDefault(s=>Package.Val(s,"styleId")==id);
                if(style==null) yield break; yield return style; id=Package.Val(style.Element(W+"basedOn"));
            }
        }
        public int Heading(XElement p) {
            var props=p.Elements(W+"pPr").Concat(StyleChain(p).Elements(W+"pPr"));
            foreach(var pr in props) {int i=Integer(Package.Val(pr.Element(W+"outlineLvl")),9);if(i<4 && i>=0)return i+1;}
            foreach(var style in StyleChain(p)){var m=Regex.Match(Package.Val(style.Element(W+"name")),@"(?:heading|标题)\s*([1-4])",RegexOptions.IgnoreCase);if(m.Success)return int.Parse(m.Groups[1].Value);}
            var styleId=Package.Val(p.Elements(W+"pPr").Elements(W+"pStyle").FirstOrDefault());
            var standard=Regex.Match(styleId,@"^(?:heading|标题)\s*([1-4])$",RegexOptions.IgnoreCase);
            if(standard.Success)return int.Parse(standard.Groups[1].Value);
            return 0;
        }
        private static XElement Level(XElement instance,XElement abs,int i) {
            var ov=instance.Elements(W+"lvlOverride").FirstOrDefault(x=>Package.Val(x,"ilvl")==i.ToString());
            return (ov==null?null:ov.Element(W+"lvl"))??abs.Elements(W+"lvl").FirstOrDefault(x=>Package.Val(x,"ilvl")==i.ToString());
        }
        private static int Start(XElement instance,XElement abs,int i) {
            var ov=instance.Elements(W+"lvlOverride").FirstOrDefault(x=>Package.Val(x,"ilvl")==i.ToString());
            return Integer(Package.Val(ov==null?null:ov.Element(W+"startOverride")),Integer(Package.Val(Level(instance,abs,i)==null?null:Level(instance,abs,i).Element(W+"start")),1));
        }
        private static string Format(int val,string fmt) {
            if(fmt=="lowerLetter" || fmt=="upperLetter"){string s="";for(int n=val;n>0;n=(n-1)/26)s=(char)((fmt=="upperLetter"?'A':'a')+(n-1)%26)+s;return s;}
            if((fmt=="upperRoman"||fmt=="lowerRoman") && val>0 && val<4000) {
                string s="";string[] symbols={"M","CM","D","CD","C","XC","L","XL","X","IX","V","IV","I"};int[] values={1000,900,500,400,100,90,50,40,10,9,5,4,1};
                for(int i=0;i<values.Length;i++)while(val>=values[i]){val-=values[i];s+=symbols[i];}return fmt=="lowerRoman"?s.ToLowerInvariant():s;
            }
            return fmt=="decimalZero"?val.ToString("00"):val.ToString();
        }
        public string Next(XElement p,string mode)
        {
            if(definitions==null)return "";
            var pr=p.Element(W+"pPr");
            if(mode=="original" && pr!=null && pr.Element(W+"pPrChange")!=null)pr=pr.Element(W+"pPrChange").Element(W+"pPr")??pr;
            var props=new[]{pr}.Concat(StyleChain(p).Select(s=>s.Element(W+"pPr"))).Where(x=>x!=null).Elements(W+"numPr").ToList();
            string id=Package.Val(props.Elements(W+"numId").FirstOrDefault());
            int i=Integer(Package.Val(props.Elements(W+"ilvl").FirstOrDefault()),0);
            if(id==""||id=="0"||i<0||i>8)return "";
            var instance=definitions.Elements(W+"num").FirstOrDefault(x=>Package.Val(x,"numId")==id);if(instance==null)return "";
            string aid=Package.Val(instance.Element(W+"abstractNumId"));
            var abs=definitions.Elements(W+"abstractNum").FirstOrDefault(x=>Package.Val(x,"abstractNumId")==aid);if(abs==null)return "";
            var lvl=Level(instance,abs,i);if(lvl==null)return "";
            int?[] state;if(!counts.TryGetValue(id,out state))counts[id]=state=new int?[9];
            state[i]=state[i].HasValue?state[i]+1:Start(instance,abs,i);
            for(int j=i+1;j<9;j++){var l=Level(instance,abs,j);if(l!=null && Integer(Package.Val(l.Element(W+"lvlRestart")),j)>i)state[j]=null;}
            string pattern=Package.Val(lvl.Element(W+"lvlText"));
            return Regex.Replace(pattern,@"%([1-9])",m=>{int n=int.Parse(m.Groups[1].Value)-1;var l=Level(instance,abs,n);return Format(state[n]??Start(instance,abs,n),Package.Val(l==null?null:l.Element(W+"numFmt")));})+" ";
        }
    }
}
