using System;
using System.Linq;
using System.Collections.Generic;
using System.Xml.Linq;
using System.Web.Script.Serialization;
namespace QuickLook.Plugin.PatentDocxViewer
{
    internal class Review {
        public string id="",parent="",author="",date="",text="",quoteOriginal="",quoteFinal="";
        public bool done;
        public int paragraph;
    }
    internal class Change {
        public string id="",kind="",author="",date="",oldText="",newText="",oldAnchor="",newAnchor="";
        public int paragraph;
    }
    internal class Paragraph {
        public int id,level; public string text=""; public bool revised,inTable;
    }
    internal sealed partial class DocumentModel {
        public string fileName,defaultTab="reviews",fullText="";
        public Dictionary<string,string> views=new Dictionary<string,string>();
        public List<Review> comments=new List<Review>();
        public List<Change> revisions=new List<Change>();
        [ScriptIgnore] public List<Paragraph> paragraphs=new List<Paragraph>();
        public object prefs;
        public static JavaScriptSerializer Json() { return new JavaScriptSerializer{MaxJsonLength=int.MaxValue,RecursionLimit=100}; }
    }
}
