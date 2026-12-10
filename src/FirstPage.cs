using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Xml.Linq;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal static class FirstPage
    {
        // Use exactly the markup-state paragraphs and list numbers produced by the renderer.
        // Stop before the first block that requires the browser's layout engine.
        internal static List<XElement> Read(string html)
        {
            var result=new List<XElement>();
            int offset=0;
            while(result.Count<16 && html.IndexOf("<p ",offset,StringComparison.Ordinal)==offset){
                int end=html.IndexOf("</p>",offset,StringComparison.Ordinal);
                if(end<0 || end-offset>8000)break;
                XElement p;
                try{p=XElement.Parse(html.Substring(offset,end+4-offset),LoadOptions.PreserveWhitespace);}
                catch(System.Xml.XmlException){break;}
                if(p.Descendants().Any(e=>e.Name.LocalName!="span" || !string.IsNullOrEmpty((string)e.Attribute("style"))))break;
                result.Add(p);offset=end+4;
            }
            return result;
        }
        internal static void AddText(XElement node,InlineCollection parent)
        {
            foreach(var n in node.Nodes()){
                var t=n as XText;
                if(t!=null){parent.Add(new Run(t.Value));continue;}
                var el=n as XElement;if(el==null)continue;
                var span=new Span();
                switch((string)el.Attribute("class")){
                    case "del":case "moveFrom":span.Foreground=Brushes.Firebrick;span.TextDecorations=TextDecorations.Strikethrough;break;
                    case "ins":case "moveTo":span.Foreground=Brushes.RoyalBlue;span.TextDecorations=TextDecorations.Underline;break;
                    case "commented":span.Background=Brushes.LemonChiffon;break;
                }
                AddText(el,span.Inlines);parent.Add(span);
            }
        }
    }
    internal sealed partial class Host
    {
        private RichTextBox firstPage;
        private bool pageReady;
        private void ShowFirstPage(List<XElement> paragraphs,int fontSize,int sidebar)
        {
            if(disposed || pageReady || web==null)return;
            var flow=new FlowDocument{FontSize=fontSize,FontFamily=new FontFamily("Microsoft YaHei UI"),LineHeight=fontSize*1.75};
            foreach(var el in paragraphs){
                var p=new System.Windows.Documents.Paragraph{Margin=new Thickness(0,0,0,10)};
                FirstPage.AddText(el,p.Inlines);flow.Blocks.Add(p);
            }
            double width=Math.Max(200,ActualWidth),side=Math.Min(width*.65,sidebar);
            double gutter=Math.Max(10,Math.Min(48,width*.03));
            perspective.Background=new SolidColorBrush(Color.FromRgb(242,243,245));
            firstPage=new RichTextBox(flow){IsReadOnly=true,IsDocumentEnabled=false,Background=Brushes.White,Foreground=Brushes.Black,
                Margin=new Thickness(gutter,72,side+gutter,24),Padding=new Thickness(Math.Max(20,Math.Min(64,width*.04))),
                MaxWidth=840,BorderThickness=new Thickness(0),VerticalScrollBarVisibility=ScrollBarVisibility.Hidden};
            firstPage.SelectionChanged+=(s,e)=>{if(pageReady && firstPage!=null && firstPage.Selection.IsEmpty)Dispatcher.BeginInvoke(new Action(()=>RevealPage()));};
            firstPage.PreviewMouseLeftButtonUp+=(s,e)=>Dispatcher.BeginInvoke(new Action(()=>RevealPage()));
            perspective.Children.Add(firstPage);context.IsBusy=false;
            PreviewTiming.Observe(firstPage,false);
        }
        private void RevealPage(bool copied=false)
        {
            if(disposed || !pageReady || web==null)return;
            if(firstPage!=null){
                if(!copied && (firstPage.IsMouseCaptureWithin||!firstPage.Selection.IsEmpty))return;
                perspective.Children.Remove(firstPage);firstPage=null;
            }
            web.Visibility=Visibility.Visible;
            PreviewTiming.Observe(web,true);
            if(showingPatent && Window.GetWindow(this)!=null && Window.GetWindow(this).IsActive)web.Focus();
        }
    }
}
