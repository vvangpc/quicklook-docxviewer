"""Generate supplemental QuickLook acceptance documents in an existing sample directory."""
from pathlib import Path
import sys
from zipfile import ZipFile
from lxml import etree as ET
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn

folder = Path(sys.argv[1])
w14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
w15 = "{http://schemas.microsoft.com/office/word/2012/wordml}"
math = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
def field(tag, **attrs):
    element = OxmlElement("w:" + tag)
    for name,value in attrs.items():
        element.set(qn("w:"+name),str(value))
    return element
def numbered(doc, text):
    p = doc.add_paragraph(text)
    num = field("numPr")
    num.extend([field("ilvl",val=0),field("numId",val=5)])
    p._p.get_or_add_pPr().append(num)
    return p
def change(kind, text, id, author="张工"):
    node=field(kind,id=id,author=author,date="2026-12-09T03:00:00Z")
    run=field("r");value=field("delText" if kind=="del" else "t")
    value.text=text;run.append(value);node.append(run);return node
def save(doc,name):
    dest=folder/name
    if dest.exists():raise FileExistsError(dest)
    doc.save(dest);return dest

doc=Document()
p=doc.add_paragraph("合同约定，")
a=p.add_run("验收时间");b=p.add_run("需双方确认");c=p.add_run("后登记。")
doc.add_comment([a,b],"请核对签字日期。",author="张工",initials="Z")
doc.add_comment([b,c],"该处已解决。",author="李工",initials="L")
p=doc.add_paragraph("第二段：")
p._p.append(change("del","旧日期",4));p._p.append(change("ins","新日期",5))
p=doc.add_paragraph("第三段：");p._p.append(change("ins","补充附件",6,"李工"))
reply=doc.comments.add_comment("已经核对回复。",author="李工",initials="L")
reply2=doc.comments.add_comment("留档回复。",author="张工",initials="Z")
root=doc.comments._comments_elm
ids=[]
for i,comment in enumerate(root):
    paragraph=comment.findall(qn("w:p"))[-1];pid="%08X"%(i+1);paragraph.set(w14+"paraId",pid);ids.append(pid)
name=save(doc,"11-多作者返稿.docx")
with ZipFile(name) as src:
    parts={k:src.read(k) for k in src.namelist()}
ex=ET.Element(w15+"commentsEx",nsmap={"w15":w15[1:-1]})
for i,pid in enumerate(ids):
    e=ET.SubElement(ex,w15+"commentEx");e.set(w15+"paraId",pid);e.set(w15+"done","1" if i==1 else "0")
    if i>=2:e.set(w15+"paraIdParent",ids[i-2])
parts["word/commentsExtended.xml"]=ET.tostring(ex)
ct=ET.fromstring(parts["[Content_Types].xml"]);ET.SubElement(ct,ct.tag.replace("Types","Override"),PartName="/word/commentsExtended.xml",ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml")
parts["[Content_Types].xml"]=ET.tostring(ct)
rels=ET.fromstring(parts["word/_rels/document.xml.rels"]);ET.SubElement(rels,rels.tag[:-1],Id="rIdExt",Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended",Target="commentsExtended.xml");parts["word/_rels/document.xml.rels"]=ET.tostring(rels)
with ZipFile(name,"w",8) as dest:
    for key,value in parts.items():dest.writestr(key,value)

doc=Document();numbered(doc,"一种装置，其特征在于，包括基座。");save(doc,"12-A.docx")
doc=Document();p=doc.add_paragraph();r=p.add_run("合同约定条款。");doc.add_comment(r,"请确认。",author="张工");save(doc,"13-B.docx")
doc=Document()
for i in range(3300):doc.add_paragraph("合同第%d段，约定双方签字后生效。"%i)
doc.add_paragraph()._p.append(change("ins","文末唯一修订",7));save(doc,"14-C.docx")

doc=Document();doc.add_paragraph("权利要求书");p=numbered(doc,"一种装置，其特征在于包括");p._p.append(change("del","灰色",1));p._p.append(change("ins","蓝色",2));p.add_run("密封圈。")
p=numbered(doc,"");p._p.get_or_add_pPr().append(field("rPr"));p._p.pPr[-1].append(field("del",id=3,author="张工"));p._p.append(change("del","根据权利要求1所述的旧结构。",4))
numbered(doc,"根据权利要求1所述的装置，其特征在于还包括连杆。")
doc.add_paragraph("具体实施方式")
p=doc.add_paragraph("合并前半");pr=p._p.get_or_add_pPr();r=field("rPr");r.append(field("del",id=5,author="张工"));pr.append(r);doc.add_paragraph("与后半。")
p=doc.add_paragraph("位置一");p._p.append(field("moveFromRangeStart",id=10,name="M1",author="张工"));p._p.append(change("moveFrom","移动内容",11));p._p.append(field("moveFromRangeEnd",id=10))
p=doc.add_paragraph("位置二");p._p.append(field("moveToRangeStart",id=12,name="M1",author="张工"));p._p.append(change("moveTo","移动内容",13));p._p.append(field("moveToRangeEnd",id=12))
t=doc.add_table(rows=3,cols=2)
for i,(l,r) in enumerate([("表头","值"),("已删除行","旧"),("插入行","新")]):
    t.cell(i,0).text=l;t.cell(i,1).text=r
    if i:t.rows[i]._tr.get_or_add_trPr().append(field("del" if i==1 else "ins",id=14+i,author="张工"))
save(doc,"15-三态返稿.docx")

doc=Document();doc.add_paragraph("具体实施方式")
def eq(markup):
    doc.add_paragraph()._p.append(parse_xml("<m:oMath "+math+">"+markup+"</m:oMath>"))
def term(s):return "<m:r><m:t>"+s+"</m:t></m:r>"
def wrap(tag,s):return "<m:"+tag+">"+s+"</m:"+tag+">"
eq(wrap("f",wrap("num",term("a+b"))+wrap("den",term("c+d"))))
eq(wrap("nary",'<m:naryPr><m:chr m:val="∫"/></m:naryPr>'+wrap("sub",term("0"))+wrap("sup",term("1"))+wrap("e",term("x"))))
eq(wrap("m","".join(wrap("mr","".join(wrap("e",term(str(n))) for n in row)) for row in [(1,2),(3,4)])))
p=doc.add_paragraph("H");p.add_run("2").font.subscript=True;p.add_run("O，m");p.add_run("2").font.superscript=True
t=doc.add_table(rows=2,cols=3);t.style="Table Grid";t.cell(0,0).merge(t.cell(1,0)).text="跨行";t.cell(0,1).merge(t.cell(0,2)).text="跨列";t.cell(1,1).text="A";t.cell(1,2).text="B"
save(doc,"16-图文公式.docx")

