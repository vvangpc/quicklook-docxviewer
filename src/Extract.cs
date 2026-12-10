using System;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Collections.Generic;
namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed partial class DocumentModel
    {
        private IEnumerable<Review> ThreadItems(Review root,ILookup<string,Review> children,bool hide)
        {
            var visited=new HashSet<string>();var stack=new Stack<Review>();stack.Push(root);
            while(stack.Count>0){var c=stack.Pop();if(!visited.Add(c.id)||hide&&c.done)continue;
                yield return c;foreach(var reply in children[c.id].Reverse())stack.Push(reply);}
        }
        public string Extract(string kind,string filter,string author,bool hide,out string status)
        {
            return ExtractForView(kind,filter,author,hide,"final",out status);
        }
        public string ExtractForView(string kind,string filter,string author,bool hide,string view,out string status)
        {
            string text;
            if(kind=="claims"||kind=="full"){
                text=kind=="claims"?string.Join(Environment.NewLine,claims.Select(c=>c.text)):fullText;
                int formulas=Regex.Matches(text,Regex.Escape("[公式待核对]")).Count;
                status=text.Length==0?(kind=="claims"?"未识别到权利要求书":"正文为空"):(kind=="claims"?"已复制终稿权利要求 "+claims.Count+" 项":"已复制终稿全文 "+text.Length+" 字符")+(formulas>0?"，待核对公式 "+formulas+" 处":"");
                return text;
            }
            if(kind!="reviews"&&kind!="comments"&&kind!="revisions")throw new ArgumentException("未知复制操作");
            int main=0,replies=0,thread=0;
            var cc=new StringBuilder();var changes=new StringBuilder();
            var roots=comments.Where(c=>c.parent==""||!comments.Any(p=>p.id==c.parent));
            if(kind!="revisions"&&filter!="revisions"){
                var children=comments.ToLookup(c=>c.parent);
                foreach(var root in roots){
                    thread++;var items=ThreadItems(root,children,hide).Where(c=>string.IsNullOrEmpty(author)||c.author==author).ToList();
                    if(items.Count==0)continue;
                    cc.AppendLine("**[批注 #"+thread+"]**");
                    string quote=view=="original"?root.quoteOriginal:root.quoteFinal;
                    cc.AppendLine("- 关联原文：「"+(quote!=""?quote:root.quoteOriginal!=""?root.quoteOriginal:root.quoteFinal)+"」");
                    foreach(var c in items){bool first=c==root;if(first)main++;else replies++;
                        cc.AppendLine("- "+(first?"批注":"回复")+"（"+c.author+"，"+c.date+"）："+c.text);}
                    cc.AppendLine();
                }
            }
            var selected=revisions.Where(r=>kind!="comments"&&filter!="comments"&&(string.IsNullOrEmpty(author)||r.author==author)).ToList();
            foreach(var r in selected)changes.AppendLine("- **["+r.kind+"]**（"+r.author+"，第 "+r.paragraph+" 段）："+string.Join(" → ",new[]{r.oldText,r.newText}.Where(s=>s!="")));
            if(main+replies+selected.Count==0){status="当前筛选下没有可复制的意见";return "";}
            string counts="主批注 "+main+" 条，回复 "+replies+" 条，修订 "+selected.Count+" 处";
            if(selected.Count>0)counts+="（"+string.Join(" / ",selected.GroupBy(r=>r.kind).Select(g=>g.Key+" "+g.Count()))+"）";
            status="已复制"+counts;
            var output=new StringBuilder();
            if(kind=="reviews")output.AppendLine("# 文档审阅意见汇总：《"+fileName+"》").AppendLine("> 统计："+counts).AppendLine();
            if(cc.Length>0)output.AppendLine("## 批注清单（主批注 "+main+" 条，回复 "+replies+" 条）").Append(cc);
            if(changes.Length>0)output.AppendLine("## 正文修订变更清单（"+selected.Count+" 处）").Append(changes);
            return output.ToString().TrimEnd();
        }
    }
}
