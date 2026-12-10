using System;
using System.IO;
using System.Linq;
using System.Xml;
using System.Xml.Linq;
using System.Xml.Xsl;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class MathContent
    {
        private static readonly XNamespace M=Package.M, Ml="http://www.w3.org/1998/Math/MathML";
        private static readonly Lazy<XslCompiledTransform> Office=new Lazy<XslCompiledTransform>(LoadOffice);
        public string Html,Linear;
        private static XslCompiledTransform LoadOffice()
        {
            string install=Registry.GetValue(@"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Office\16.0\Common\InstallRoot","Path","") as string;
            foreach(string root in new[]{install,Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),@"Microsoft Office\root\Office16")}) {
                if(string.IsNullOrEmpty(root)) continue;
                string file=Path.Combine(root,"OMML2MML.XSL");
                if(File.Exists(file)) { try { var t=new XslCompiledTransform(); t.Load(file,XsltSettings.Default,null); return t; } catch(XsltException) {} }
            }
            return null;
        }
        private static string Prop(XElement e,string pr,string name,string fallback) {
            var el=e.Element(M+pr); if(el!=null) el=el.Element(M+name);
            return el==null ? fallback : (string)el.Attribute(M+"val")??fallback;
        }
        private static XElement Row(params object[] nodes) {return new XElement(Ml+"mrow",nodes);}
        private static XElement Operator(string s) {return new XElement(Ml+"mo",s);}
        private static XElement ConvertNode(XElement e,out string plain,ref bool known)
        {
            if(e==null){plain="";return Row();}
            string n=e.Name.LocalName;
            if(n=="t") { plain=e.Value;return new XElement(Ml+(Regex.IsMatch(plain,@"^\d+(\.\d+)?$")?"mn":Regex.IsMatch(plain,@"^[+\-=/<>∫∑×÷]+$")?"mo":plain.Length>1?"mtext":"mi"),plain); }
            if(n=="f" || n=="sSup" || n=="sSub" || n=="sSubSup" || n=="rad" || n=="nary" || n=="acc" || n=="bar") {
                string a,b,c; XElement x,y,z;
                if(n=="f"){x=ConvertNode(e.Element(M+"num"),out a,ref known);y=ConvertNode(e.Element(M+"den"),out b,ref known);plain="("+a+")/("+b+")";return new XElement(Ml+"mfrac",x,y);}
                x=ConvertNode(e.Element(M+"e"),out a,ref known);
                if(n=="acc"||n=="bar"){b=Prop(e,n+"Pr","chr",n=="acc"?"̂":"¯");plain=b+"("+a+")";return new XElement(Ml+"mover",x,Operator(b));}
                if(n=="rad"){y=ConvertNode(e.Element(M+"deg"),out b,ref known);plain=b==""?"sqrt("+a+")":"root("+b+","+a+")";return b==""?new XElement(Ml+"msqrt",x):new XElement(Ml+"mroot",x,y);}
                y=ConvertNode(e.Element(M+"sub"),out b,ref known); z=ConvertNode(e.Element(M+"sup"),out c,ref known);
                string scripts=(b==""?"":"_("+b+")")+(c==""?"":"^("+c+")");
                if(n=="nary"){string op=Prop(e,"naryPr","chr","∫");plain=op+scripts+"("+a+")";return Row(new XElement(Ml+"munderover",Operator(op),y,z),x);}
                plain=(a.Length>1?"("+a+")":a)+scripts;
                if(n=="sSup")return new XElement(Ml+"msup",x,z);
                if(n=="sSub")return new XElement(Ml+"msub",x,y);
                return new XElement(Ml+"msubsup",x,y,z);
            }
            var group=Row(); var lines=new System.Collections.Generic.List<string>();
            foreach(var child in e.Elements().Where(c=>c.Name.Namespace==M && !c.Name.LocalName.EndsWith("Pr") && c.Name.LocalName!="ctrlPr")) {
                string v;var node=ConvertNode(child,out v,ref known);group.Add(n=="mr"?new XElement(Ml+"mtd",node):node);lines.Add(v);
            }
            if(n=="d"){string left=Prop(e,"dPr","begChr","("),right=Prop(e,"dPr","endChr",")"),sep=Prop(e,"dPr","sepChr","|");plain=left+string.Join(sep,lines)+right;
                var d=Row(Operator(left)); int i=0;foreach(var item in group.Elements()){if(i++>0)d.Add(Operator(sep));d.Add(new XElement(item));}d.Add(Operator(right));return d;}
            if(n=="mr"){plain=string.Join(", ",lines);return new XElement(Ml+"mtr",group.Elements());}
            if(n=="m"){plain="["+string.Join("; ",lines)+"]";return new XElement(Ml+"mtable",group.Elements());}
            plain=string.Concat(lines);
            if(!new[]{"e","r","oMath","oMathPara","num","den","sub","sup","deg"}.Contains(n)) known=false;
            return group;
        }
        public MathContent(XElement e)
        {
            bool known=true;string linear;
            var tree=ConvertNode(e,out linear,ref known);
            Linear=known?linear:"[公式待核对]";
            try {
                if(Office.Value!=null) {
                    var result=new XDocument(); using(var writer=result.CreateWriter()) using(var reader=e.CreateReader()) Office.Value.Transform(reader,writer);
                    if(result.Root!=null && result.Root.Name.Namespace==Ml){
                        // HTML enters the MathML namespace at an unprefixed <math> tag.
                        foreach(var decl in result.Root.DescendantsAndSelf().Attributes().Where(a=>a.IsNamespaceDeclaration).ToList())decl.Remove();
                        Html=result.Root.ToString(SaveOptions.DisableFormatting);return;
                    }
                }
            } catch(Exception ex){System.Diagnostics.Trace.WriteLine(ex.Message);}
            Html=(known?"":"[公式待核对]")+new XElement(Ml+"math",tree).ToString(SaveOptions.DisableFormatting);
        }
    }
}
