"use strict";
const $=id=>document.getElementById(id);
const ui={mode:"markup",tab:"reviews",filter:{author:null,type:"all",hideResolved:false},collapsed:false,width:340,font:15};
let doc, noticeTimer, sectionObserver;
const send=(action,payload={})=>chrome.webview.postMessage(JSON.stringify({action,payload}));
const elem=(tag,cls,text)=>{const e=document.createElement(tag);if(cls)e.className=cls;if(text!==undefined)e.textContent=text;return e;};
const button=(label,fn,selected)=>{const b=elem("button","",label);b.onclick=fn;if(selected!==undefined)b.setAttribute("aria-pressed",selected);return b;};
function toast(text){$("notice").textContent=text;$("notice").hidden=false;clearTimeout(noticeTimer);noticeTimer=setTimeout(()=>$("notice").hidden=true,2600);}
function persist(){send("savePrefs",{sidebarCollapsed:!!doc.prefs.sidebarCollapsed,sidebarWidth:ui.width,fontSize:ui.font});}
function layout(){document.body.classList.toggle("collapsed",ui.collapsed);document.body.style.setProperty("--side",ui.width+"px");$("paper").style.fontSize=ui.font+"px";$("toggle").setAttribute("aria-expanded",!ui.collapsed);}
function collapse(manual=true){ui.collapsed=!ui.collapsed;layout();if(manual){doc.prefs.sidebarCollapsed=ui.collapsed;persist();}}
function setFont(delta){ui.font=Math.max(12,Math.min(22,ui.font+delta));layout();persist();}
function pulse(node){if(!node)return;node.scrollIntoView({behavior:"smooth",block:"center"});node.animate([{backgroundColor:"#f8cd73"},{backgroundColor:"transparent"}],1500);}
function paragraph(id){let p=$("p"+id);while(!p&&id>1)p=$("p"+(--id));return p||$("paper").firstElementChild;}
function selected(){return !getSelection().isCollapsed && getSelection().toString().length>0;}
function clickOnly(node,fn){node.addEventListener("click",e=>{if(!selected())fn(e);});node.tabIndex=0;node.addEventListener("keydown",e=>{if(e.key==="Enter"){e.preventDefault();fn(e);}});}
function setView(mode,keep=true){
    const top=keep&&document.elementFromPoint($("reader").getBoundingClientRect().left+Math.min(100,$("reader").clientWidth/2),$("reader").getBoundingClientRect().top+30);
    const anchor=top&&top.closest("[id^=p]"), pos=$("reader").scrollTop;
    ui.mode=mode;$("paper").innerHTML=doc.views[mode];
    $("states").querySelectorAll("button").forEach(b=>b.setAttribute("aria-pressed",b.dataset.mode===mode));
    if(anchor&&/^p\d+$/.test(anchor.id))paragraph(+anchor.id.slice(1)).scrollIntoView();else $("reader").scrollTop=pos;
    renderSidebar(); if(typeof refreshSearch==="function")refreshSearch(false);
}
const tabs={reviews:"批注与修订",claims:"权利要求",signs:"附图标记",outline:"大纲"};
function setTab(tab){ui.tab=tab;ui.collapsed=false;layout();renderSidebar();}
function renderSidebar(){
    if(sectionObserver)sectionObserver.disconnect();
    $("tabs").replaceChildren(...Object.entries(tabs).map(([k,v])=>button(v,()=>setTab(k),ui.tab===k)));
    $("cards").replaceChildren();$("filters").replaceChildren();
    if(ui.tab==="reviews")renderReviews();else if(typeof renderStructure==="function")renderStructure();
}
function visibleReviews(){
    const f=ui.filter, authors=c=>!f.author||c.author===f.author;
    const roots=[],byParent=new Map(),byId=new Map(doc.comments.map(c=>[c.id,c]));
    for(const c of doc.comments){if(!c.parent||!byId.has(c.parent))roots.push(c);else{if(!byParent.has(c.parent))byParent.set(c.parent,[]);byParent.get(c.parent).push(c);}}
    const threads=[];
    function visit(c,list,seen){if(seen.has(c.id)||(f.hideResolved&&c.done))return;seen.add(c.id);if(authors(c))list.push(c);for(const r of byParent.get(c.id)||[])visit(r,list,seen);}
    if(f.type!=="revisions")for(const root of roots){const items=[];visit(root,items,new Set());if(items.length)threads.push({root,items});}
    return {threads,changes:f.type==="comments"?[]:doc.revisions.filter(authors)};
}
function quote(c){return (ui.mode==="original"?c.quoteOriginal:c.quoteFinal)||c.quoteOriginal||c.quoteFinal;}
function findComment(id){return [...$("paper").querySelectorAll("[data-cids]")].find(n=>n.dataset.cids.split(",").includes(id))||[...$("paper").querySelectorAll("[data-point]")].find(n=>n.dataset.point===id);}
function renderReviews(){
    const f=ui.filter,filters=$("filters"),cards=$("cards");const types=elem("div","chips");filters.append(types);
    for(const [k,v] of [["all","全部"],["comments","仅批注 ("+doc.comments.length+")"],["revisions","仅修订 ("+doc.revisions.length+")"]])types.append(button(v,()=>{f.type=k;renderSidebar();},f.type===k));
    const authors=[...new Set([...doc.comments,...doc.revisions].map(c=>c.author))];
    if(authors.length>1){const group=elem("div","chips");filters.append(group);for(const a of [null,...authors])group.append(button(a||"全部作者",()=>{f.author=a;renderSidebar();},a===f.author));}
    if(doc.comments.some(c=>c.done)){const label=elem("label");const check=elem("input");check.type="checkbox";check.checked=f.hideResolved;check.onchange=()=>{f.hideResolved=check.checked;renderSidebar();};label.append(check,"隐藏已解决批注");filters.append(label);}
    const {threads,changes}=visibleReviews();let roots=0,replies=0;
    for(const {root,items} of threads){const card=elem("section","card"+(root.done?" resolved":""));card.dataset.thread=root.id;
        card.append(elem("b","","#"+(doc.comments.filter(c=>!c.parent).indexOf(root)+1)+(root.done?" · 已解决":"")));
        if(quote(root))card.append(elem("blockquote","",quote(root)));
        for(const c of items){const row=elem("div",c.id===root.id?"":"reply");row.append(elem("small","",c.author+"  "+c.date),elem("div","content",c.text));card.append(row);if(c.id===root.id)roots++;else replies++;}
        clickOnly(card,()=>pulse(findComment(root.id)||paragraph(root.paragraph)));cards.append(card);
    }
    const kinds={};
    for(const r of changes){kinds[r.kind]=(kinds[r.kind]||0)+1;const card=elem("section","card");card.dataset.rev=r.id;
        card.append(elem("b","",r.kind+" · 第 "+r.paragraph+" 段"),elem("small","",r.author+"  "+r.date),elem("div","content",[r.oldText,r.newText].filter(Boolean).join(" → ")));
        clickOnly(card,()=>pulse($(ui.mode==="original"?r.oldAnchor:r.newAnchor)||$(r.oldAnchor)||$(r.newAnchor)||paragraph(r.paragraph)));cards.append(card);
    }
    filters.append(elem("small","counts","主批注 "+roots+" · 回复 "+replies+" · 修订 "+changes.length+(changes.length?"（"+Object.entries(kinds).map(([k,v])=>k+" "+v).join(" / ")+"）":"")));
    if(!cards.childElementCount)cards.append(elem("p","empty","当前没有符合筛选的意见"));
}
$("paper").onclick=e=>{
    if(selected())return;
    const img=e.target.closest("img");if(img){openImage(img);return;}
    const a=e.target.closest("[data-cids],[data-point],[id^=r]");
    if(!a)return;const ids=(a.dataset.cids||a.dataset.point||"").split(",");
    setTab("reviews");let matches=[...$("cards").children].filter(n=>ids.includes(n.dataset.thread)||doc.revisions.some(r=>r.id===n.dataset.rev&&(r.oldAnchor===a.id||r.newAnchor===a.id)));
    if(!matches.length){ui.filter={author:null,type:"all",hideResolved:false};renderSidebar();matches=[...$("cards").children].filter(n=>ids.includes(n.dataset.thread)||doc.revisions.some(r=>r.id===n.dataset.rev&&(r.oldAnchor===a.id||r.newAnchor===a.id)));}
    if(matches.length){pulse(matches[0]);matches.slice(1).forEach(n=>n.animate([{background:"#f8cd73"},{background:"white"}],1500));}
};
let scale=1,dx=0,dy=0,drag;
function imageTransform(){ $("zoomImage").style.transform="translate(-50%,-50%) translate("+dx+"px,"+dy+"px) scale("+scale+")"; }
function fitImage(){const i=$("zoomImage");scale=Math.min(1,($("lightbox").clientWidth-48)/Math.max(1,i.naturalWidth),($("lightbox").clientHeight-100)/Math.max(1,i.naturalHeight));dx=dy=0;imageTransform();}
function openImage(img){$("lightbox").hidden=false;$("zoomImage").onload=fitImage;$("zoomImage").src=img.src;fitImage();overlayState();}
function closeImage(){$("lightbox").hidden=true;overlayState();}
$("fit").onclick=fitImage;$("actual").onclick=()=>{scale=1;dx=dy=0;imageTransform();};$("dismiss").onclick=closeImage;
$("zoomImage").ondblclick=fitImage;$("zoomImage").draggable=false;
$("lightbox").onwheel=e=>{e.preventDefault();scale=Math.max(.05,Math.min(12,scale*(e.deltaY<0?1.15:1/1.15)));imageTransform();};
$("zoomImage").onpointerdown=e=>{drag=[e.clientX-dx,e.clientY-dy];e.target.setPointerCapture(e.pointerId);};
$("zoomImage").onpointermove=e=>{if(drag){dx=e.clientX-drag[0];dy=e.clientY-drag[1];imageTransform();}};
$("zoomImage").onpointerup=$("zoomImage").onpointercancel=()=>drag=null;
$("states").onclick=e=>{if(e.target.dataset.mode)setView(e.target.dataset.mode);};
$("legacy").onclick=()=>send("switchMode",{mode:"legacy"});$("word").onclick=()=>send("openInWord");
$("toggle").onclick=()=>collapse();
$("grip").onpointerdown=e=>e.target.setPointerCapture(e.pointerId);
$("grip").onpointermove=e=>{if(e.target.hasPointerCapture(e.pointerId)){ui.width=Math.max(260,Math.min(560,innerWidth-e.clientX));layout();}};
$("grip").onpointerup=persist;
$("grip").onkeydown=e=>{if(["ArrowLeft","ArrowRight"].includes(e.key)){ui.width=Math.max(260,Math.min(560,ui.width+(e.key==="ArrowLeft"?10:-10)));layout();persist();}};
function overlayState(){send("overlay",{active:!$("lightbox").hidden||!!document.querySelector(".popup:not([hidden])"),search:document.activeElement?.id==="query"});}
async function start(){
 doc=await (await fetch("data.json"+location.search,{cache:"no-store"})).json();const p=doc.prefs||{};ui.width=p.sidebarWidth||340;ui.font=p.fontSize||15;ui.collapsed=doc.defaultTab==="none"||p.sidebarCollapsed;ui.tab=doc.defaultTab==="none"?"outline":doc.defaultTab;
 layout();setView("markup",false);send("rendered",{});
}
start().catch(e=>{toast("文档加载失败："+e.message);send("rendered",{});});
