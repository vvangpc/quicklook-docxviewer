"use strict";
const copyLabels={reviews:"复制批注与修订",comments:"仅复制批注清单",revisions:"仅复制修订变更",claims:"复制终稿权利要求书",full:"复制终稿全文"};
const copyMenu=elem("div","popup copy-menu");copyMenu.hidden=true;copyMenu.setAttribute("role","menu");
const copyTrigger=button("复制 ▾",()=>{copyMenu.hidden=!copyMenu.hidden;copyTrigger.setAttribute("aria-expanded",!copyMenu.hidden);overlayState();});
copyTrigger.setAttribute("aria-haspopup","menu");$("copyTools").append(copyTrigger,copyMenu);
function structured(kind){send("copyText",["claims","full"].includes(kind)?{kind}:{kind,filter:ui.filter,view:ui.mode});copyMenu.hidden=true;copyTrigger.setAttribute("aria-expanded","false");overlayState();}
for(const [kind,name] of Object.entries(copyLabels)){const b=button(name,()=>structured(kind));b.setAttribute("role","menuitem");copyMenu.append(b);}
document.addEventListener("pointerdown",e=>{if(!copyMenu.hidden&&!$("copyTools").contains(e.target)){copyMenu.hidden=true;copyTrigger.setAttribute("aria-expanded","false");overlayState();}});
const search=elem("div","popup search");search.hidden=true;
const query=elem("input");query.id="query";query.type="search";query.placeholder="搜索当前正文";query.setAttribute("aria-label",query.placeholder);
const count=elem("small","","0 / 0");search.append(query,count,button("上一处",()=>step(-1)),button("下一处",()=>step(1)),button("关闭",closeSearch));$("reader").before(search);
let matches=[],matchIndex=-1,debounce;
function openSearch(){search.hidden=false;query.focus();query.select();overlayState();refreshSearch(false);}
function closeSearch(){search.hidden=true;query.blur();query.value="";clearTimeout(debounce);refreshSearch(false);overlayState();}
function step(by){if(!matches.length)return;matchIndex=(matchIndex+by+matches.length)%matches.length;focusMatch(true);}
function focusMatch(scroll){
    count.textContent=(matches.length?matchIndex+1:0)+" / "+matches.length+(matches.length===3000?"+":"");
    CSS.highlights.delete("currentHit");if(!matches.length)return;
    const r=matches[matchIndex];CSS.highlights.set("currentHit",new Highlight(r));
    if(scroll){const view=$("reader"),rect=r.getBoundingClientRect();view.scrollBy({top:rect.top-view.getBoundingClientRect().top-view.clientHeight/2,behavior:"smooth"});}
}
function refreshSearch(scroll=true){
    clearTimeout(debounce);matches=[];matchIndex=0;CSS.highlights.delete("hits");CSS.highlights.delete("currentHit");
    if(search.hidden||!query.value){count.textContent="0 / 0";return;}
    const term=query.value.toLocaleLowerCase();
    for(const p of $("paper").querySelectorAll("p")){
        const nodes=[];let content="",node;const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
        while(node=walker.nextNode()){nodes.push({node,at:content.length});content+=node.data;}
        const hay=content.toLocaleLowerCase();let at=0,ni=0;
        while((at=hay.indexOf(term,at))>=0&&matches.length<3000){
            while(ni+1<nodes.length&&nodes[ni+1].at<=at)ni++;let end=ni;
            while(end+1<nodes.length&&nodes[end+1].at<at+term.length)end++;
            const r=new Range();r.setStart(nodes[ni].node,at-nodes[ni].at);r.setEnd(nodes[end].node,Math.min(nodes[end].node.length,at+term.length-nodes[end].at));matches.push(r);at+=term.length;
        }if(matches.length>=3000)break;
    }CSS.highlights.set("hits",new Highlight(...matches));focusMatch(scroll);
}
query.oninput=()=>{clearTimeout(debounce);debounce=setTimeout(refreshSearch,150);};query.onfocus=query.onblur=overlayState;
$("searchToggle").onclick=openSearch;
function keyCommand(k){
    if(/^(Arrow|Extend)(37|38|39|40)$/.test(k)){
        const code=Number(k.slice(-2)),back=code===37||code===38;
        if(document.activeElement===query){
            if(code===38||code===40){step(back?-1:1);return;}
            const extend=k.startsWith("Extend"),head=query.selectionDirection==="backward"?query.selectionStart:query.selectionEnd;
            const anchor=query.selectionDirection==="backward"?query.selectionEnd:query.selectionStart;
            const next=Math.max(0,Math.min(query.value.length,head+(back?-1:1)));
            if(extend)query.setSelectionRange(Math.min(next,anchor),Math.max(next,anchor),next<anchor?"backward":"forward");
            else query.setSelectionRange(next,next);
        }else if(!copyMenu.hidden){
            const items=[...copyMenu.querySelectorAll("button")];items[(items.indexOf(document.activeElement)+(back?-1:1)+items.length)%items.length].focus();
        }return;
    }
    switch(k){
        case "Selection":{
            const value=selectedText();if(value)send("copyText",{kind:"selection",text:value});
            break;
        }
        case "Escape":if(!$("lightbox").hidden)closeImage();else if(!copyMenu.hidden){copyMenu.hidden=true;copyTrigger.focus();overlayState();}else if(!search.hidden)closeSearch();else send("closeWindow");break;
        case "Space":if(document.activeElement===query){query.setRangeText(" ",query.selectionStart,query.selectionEnd,"end");query.oninput();}else send("closeWindow");break;
        case "Enter":case "Back":if(!search.hidden&&query===document.activeElement)step(k==="Enter"?1:-1);else if(document.activeElement instanceof HTMLButtonElement)document.activeElement.click();break;
        case "Find":openSearch();break;case "Copy":structured("reviews");break;case "Sidebar":collapse();break;
        case "Larger":setFont(1);break;case "Smaller":setFont(-1);break;
        case "Mode1":case "Mode2":case "Mode3":setView(["markup","final","original"][+k.slice(-1)-1]);break;
    }
}
chrome.webview.addEventListener("message",e=>{if(e.data.action==="toast")toast(e.data.value);if(e.data.action==="key")keyCommand(e.data.value);});
document.addEventListener("keydown",e=>{
    if(e.isComposing)return;let command;
    if(e.ctrlKey){command=({f:"Find",b:"Sidebar","1":"Mode1","2":"Mode2","3":"Mode3","+":"Larger","=":"Larger","-":"Smaller"})[e.key.toLowerCase()];if(e.shiftKey&&e.key.toLowerCase()==="c")command="Copy";}
    if(e.altKey&&e.key==="2"){e.preventDefault();send("switchMode",{mode:"legacy"});return;}
    if(e.key==="Escape")command="Escape";if(e.key==="Enter"&&e.target===query)command=e.shiftKey?"Back":"Enter";
    if(command){e.preventDefault();keyCommand(command);}
});
document.addEventListener("wheel",e=>{if(e.ctrlKey&&$("lightbox").hidden){e.preventDefault();setFont(e.deltaY<0?1:-1);}},{passive:false});
function selectedText(){
    if(document.activeElement===query)return query.value.slice(query.selectionStart,query.selectionEnd);
    const sel=getSelection();if(sel.isCollapsed||sel.rangeCount!==1)return "";
    const range=sel.getRangeAt(0),formulas=[...$("paper").querySelectorAll(".math")].filter(n=>range.intersectsNode(n));
    if(!formulas.length && (!$("paper").contains(range.commonAncestorContainer)||range.commonAncestorContainer.parentElement?.closest("p")))return sel.toString();
    const complete=orig=>{const walker=document.createTreeWalker(orig,NodeFilter.SHOW_TEXT);let first=walker.nextNode(),last=first,next;
        if(!first)return false;while(next=walker.nextNode())last=next;
        return range.comparePoint(first,0)===0&&range.comparePoint(last,last.length)===0;};
    if(formulas.length===1&&complete(formulas[0])&&range.toString()===formulas[0].textContent){
        return formulas[0].dataset.linear;
    }
    const clone=range.cloneContents();let changed=false;const fragments=clone.querySelectorAll(".math");
    fragments.forEach((n,i)=>{const orig=formulas[i];if(orig&&complete(orig)){n.replaceWith(n.dataset.linear);changed=true;}});
    if(!changed&&!clone.querySelector("p"))return sel.toString();
    // Chromium inserts a blank line for every <p>. The document boundary is one paragraph mark.
    for(const p of clone.querySelectorAll("p")){const line=elem("div");line.append(...p.childNodes);if(!line.hasChildNodes())line.append(elem("br"));p.replaceWith(line);}
    const text=elem("div");text.style.cssText="position:fixed;left:-200vw;white-space:pre-wrap";text.append(clone);document.body.append(text);
    const value=text.innerText;text.remove();return value;
}
document.addEventListener("copy",e=>{
    const value=selectedText();if(value){e.clipboardData.setData("text/plain",value);e.preventDefault();}
});
