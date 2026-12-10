"use strict";
let signView="conflicts", signIndex=0, chosenSign="";
function locatedCard(title,details,id,cls=""){
    const c=elem("section","card "+cls);c.append(elem("b","",title));
    if(details)c.append(elem("div","content",details));clickOnly(c,()=>pulse(paragraph(id)));$("cards").append(c);return c;
}
function renderStructure(){
    const cards=$("cards");
    if(ui.tab==="claims"){
        for(const issue of doc.warnings)locatedCard(issue.text,"",issue.paragraph,issue.level);
        for(const c of doc.claims)locatedCard("权"+c.number+" · "+c.kind+" · "+c.count+" 字"+(c.revised?" · 含修订":""),(c.refs.length?"引用 "+c.refs.map(n=>"权"+n).join("、")+"\n":"")+c.text.slice(0,45),c.paragraph);
        if(!doc.claims.length)cards.append(elem("p","empty","未识别到权利要求书"));
    }else if(ui.tab==="outline"){
        const entries=new Map();
        for(const s of doc.outline){const c=locatedCard(s.title,"",s.paragraph);c.style.paddingLeft=(s.level-1)*12+"px";entries.set(s.paragraph,c);}
        const visible=new Map();
        sectionObserver=new IntersectionObserver(items=>{for(const i of items){const id=+i.target.id.slice(1);if(i.isIntersecting)visible.set(id,i.target);else visible.delete(id);}
            let index=visible.size?Math.min(...visible.keys()):0;
            if(!index){const top=$("reader").getBoundingClientRect().top+30;for(const id of entries.keys()){const p=$("p"+id);if(p&&p.getBoundingClientRect().top<=top)index=id;}}
            for(const [id,c] of entries)c.classList.toggle("active-outline",id===index);
        },{root:$("reader")});
        for(const id of entries.keys()){const p=$("p"+id);if(p)sectionObserver.observe(p);}
        if(!entries.size)cards.append(elem("p","empty","未识别到章节标题"));
    }else{
        const f=$("filters");
        for(const [k,v] of [["conflicts","冲突"],["all","全部标号"],["missing","跨节漏标"]])f.append(button(v,()=>{signView=k;renderSidebar();},signView===k));
        const byName=new Map();
        for(const s of doc.signs)for(const h of s.hits){if(!byName.has(h.name))byName.set(h.name,new Set());byName.get(h.name).add(s.sign);}
        for(const s of doc.signs){
            const names=[...new Set(s.hits.map(h=>h.name))],same=names.filter(n=>byName.get(n).size>1);
            if(signView==="conflicts"&&names.length<2&&!same.length)continue;
            if(signView==="missing"&&s.hits.some(h=>h.zone==="说"))continue;
            const c=elem("section","card");
            c.append(elem("b","",s.sign+"　"+names.join(" / ")),elem("small","",s.hits.length+" 处 · "+["独","从","说"].map(z=>z+" "+s.hits.filter(h=>h.zone===z).length).join(" / ")));
            if(names.length>1)c.append(elem("div","error","同号异名："+names.join("、")));
            for(const n of same)c.append(elem("div","warn","同名异号："+n+"（"+[...byName.get(n)].join("、")+"）"));
            clickOnly(c,()=>locateSign(s));cards.append(c);
        }
        if(!cards.childElementCount)cards.append(elem("p","empty",signView==="all"?"未识别到附图标记":"未发现相应用例"));
    }
}
function locateSign(sign){
    if(ui.mode!=="final")setView("final");
    const ranges=[],paragraphs=new Map();
    for(const hit of sign.hits){const p=$("p"+hit.paragraph);if(!p)continue;
        if(!paragraphs.has(p)){
            const nodes=[],offsets=[],walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);let text="",node;
            while(node=walker.nextNode()){if(node.length){nodes.push(node);offsets.push(text.length);text+=node.data;}}
            const candidates=[];let pos=0;
            while((pos=text.indexOf(sign.sign,pos))>=0){const end=pos+sign.sign.length;
                if(!/[\da-z]/i.test(text.charAt(pos-1))&&!/[\da-z]/i.test(text.charAt(end)))candidates.push(pos);
                pos=end;
            }paragraphs.set(p,{nodes,offsets,candidates});
        }
        const {nodes,offsets,candidates}=paragraphs.get(p);if(!candidates.length)continue;
        const nearest=candidates.reduce((best,i)=>Math.abs(i-hit.offset)<Math.abs(best-hit.offset)?i:best);
        candidates.splice(candidates.indexOf(nearest),1);let a=0,b=0;
        while(a+1<offsets.length&&offsets[a+1]<=nearest)a++;b=a;
        while(b+1<offsets.length&&offsets[b+1]<nearest+sign.sign.length)b++;
        const r=new Range();r.setStart(nodes[a],nearest-offsets[a]);r.setEnd(nodes[b],nearest+sign.sign.length-offsets[b]);ranges.push(r);
    }
    if(!ranges.length){pulse(paragraph(sign.hits[0].paragraph));return;}
    signIndex=chosenSign===sign.sign?(signIndex+1)%ranges.length:0;chosenSign=sign.sign;
    CSS.highlights.set("signs",new Highlight(...ranges));CSS.highlights.set("currentSign",new Highlight(ranges[signIndex]));
    ranges[signIndex].startContainer.parentElement.scrollIntoView({block:"center",behavior:"smooth"});toast(sign.sign+" · "+(signIndex+1)+" / "+ranges.length+"（再次点击查看下一处）");
}
