const child = (parent,tag)=>Array.from(parent?.children||[]).find(n=>n.localName===tag);
const attr = (node,name)=>node?.getAttribute(name) ?? undefined;
const wordVal = (node,key)=>attr(child(node,key),'w:val');
const onFlag = val=>!['0','false','off','none'].includes(val);
function ensure(parent,tag,prepend=false) {
  let node=child(parent,tag);
  if (!node) {
    node=parent.ownerDocument.createElementNS(parent.namespaceURI,parent.prefix+':'+tag);
    if (prepend) parent.prepend(node);
    else parent.append(node);
  }
  return node;
}
function setWord(node,key,value) {
  node.setAttributeNS(node.namespaceURI,'w:'+key,value);
}
function styleRun(run,key,value,word) {
  const props=ensure(run,'rPr',true);
  if (word) {
    if (key==='font') {
      const fonts=ensure(props,'rFonts',true);
      for (const name of ['ascii','eastAsia','hAnsi','cs']) {
        fonts.removeAttribute('w:'+name+'Theme');
        setWord(fonts,name,value);
      }
    } else {
      const node=ensure(props,key);
      if (key==='color') node.removeAttribute('w:themeColor');
      setWord(node,'val',key==='sz'?Math.round(value*2):value);
    }
  } else if (key==='font') {
    for (const name of ['latin','ea','cs']) ensure(props,name).setAttribute('typeface',value);
  } else if (key==='color') {
    for (const tag of ['solidFill','gradFill','noFill','pattFill']) child(props,tag)?.remove();
    const fill=ensure(props,'solidFill',true);
    ensure(fill,'srgbClr').setAttribute('val',value);
  } else props.setAttribute(key,key==='sz'?Math.round(value*100):value);
}

function setupEditing(session,content,tools,word) {
  session.parts=new Map();
  session.mime='application/vnd.openxmlformats-officedocument.'+(word?'wordprocessingml.document':'presentationml.presentation');
  const status=session.status=element('small',tools,'点击文字编辑 · 选中后设置格式');
  function changed() {
    session.dirty=true;
    status.textContent='未保存';
    clearTimeout(session.timer);
    session.timer=setTimeout(()=>saveOffice().catch(()=>{}),650);
  }
  let selected;
  const fonts=element('select',tools);
  fonts.title='字体';
  for (const name of ['字体','宋体','微软雅黑','黑体','楷体','仿宋','等线','Arial','Calibri','Times New Roman']) fonts.add(new Option(name));
  const size=element('input',tools);
  Object.assign(size,{type:'number',title:'字号 (pt)',min:6,max:200,placeholder:'字号'});
  const color=element('input',tools);
  Object.assign(color,{type:'color',title:'文字颜色'});
  fonts.onchange=()=>{if(fonts.selectedIndex) apply('font',fonts.value);};
  size.onchange=()=>{if(+size.value>=6 && +size.value<=200) apply('sz',size.value);};
  color.onchange=()=>apply('color',color.value.slice(1).toUpperCase());
  for (const [key,label] of [['b','加粗'],['i','斜体'],['u','下划线']]) {
    tool(tools,label,()=>apply(key)).onmousedown=e=>e.preventDefault();
  }
  const align=element('select',tools);
  align.title='段落对齐';
  for(const [v,label] of [['','对齐'],['left','左对齐'],['center','居中'],['right','右对齐']]) align.add(new Option(label,v));
  align.onchange=()=>{
    const value=align.value;
    align.selectedIndex=0;
    if (!value) return;
    if (!selected?.line.isConnected) return showToast('请先点击要编辑的段落');
    const {p,line}=selected;
    const pr=ensure(p,'pPr',true);
    if (word) setWord(ensure(pr,'jc'),'val',value);
    else pr.setAttribute('algn',({left:'l',center:'ctr',right:'r'})[value]);
    line.style.textAlign=value;
    changed();
  };
  tool(tools,'保存',async()=>{await saveOffice();showToast('已保存到浏览器');});
  content.onkeydown=e=>{
    if ((e.ctrlKey||e.metaKey) && !e.isComposing) {
      const key=e.key.toLowerCase();
      if (['b','i','u','s'].includes(key)) {
        e.preventDefault();
        if (key==='s') saveOffice(); else apply(key);
      }
    }
  };
  function apply(key,value) {
    if (!selected?.line.isConnected) return showToast('请先点击要编辑的文字');
    const {line,p,paint,start,end}=selected;
    const active=getComputedStyle(selected.span?.isConnected?selected.span:line.firstElementChild||line);
    if (key==='b') value=+active.fontWeight>=600?'0':'1';
    if (key==='i') value=active.fontStyle==='italic'?'0':'1';
    if (key==='u') value=active.textDecorationLine.includes('underline')?'none':word?'single':'sng';
    let pos=0;
    for (const run of descendants(p,'r').filter(n=>n.namespaceURI===p.namespaceURI)) {
      const texts=descendants(run,'t');
      const raw=texts.map(t=>t.textContent).join('');
      const from=Math.max(0,start-pos), to=Math.min(raw.length,end-pos);
      pos+=raw.length;
      if (start!==end && to<=from) continue;
      if (start!==end && (from||to<raw.length) && texts.length===1 && [...run.children].every(n=>['t','rPr'].includes(n.localName))) {
        const pieces=[];
        for (const [part,format] of [[raw.slice(0,from),false],[raw.slice(from,to),true],[raw.slice(to),false]]) {
          if (!part) continue;
          const copy=run.cloneNode(true);
          const t=first(copy,'t');
          t.textContent=part;
          if (word) t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
          if (format) styleRun(copy,key,value,word);
          pieces.push(copy);
        }
        run.replaceWith(...pieces);
      } else styleRun(run,key,value,word);
    }
    paint();
    let posForSpan=0;
    selected.span=[...line.children].find(n=>{
      posForSpan+=n.textContent.length;
      return posForSpan>start;
    });
    changed();
  }
  function bind(line,p,paint,add) {
    line.contentEditable='plaintext-only';
    function remember() {
      const sel=getSelection();
      if (!sel.rangeCount || !line.contains(sel.anchorNode)||!line.contains(sel.focusNode)) return;
      const range=sel.getRangeAt(0), before=range.cloneRange();
      before.selectNodeContents(line);
      before.setEnd(range.startContainer,range.startOffset);
      const start=before.toString().length;
      const span=range.startContainer.parentElement.closest('span')||line.firstElementChild||line;
      selected={line,p,paint,start,end:start+range.toString().length,span};
      const css=getComputedStyle(span);
      size.value=Math.round(parseFloat(css.fontSize)*.75*10)/10;
      const rgb=css.color.match(/\d+/g);
      if (rgb) color.value='#'+rgb.slice(0,3).map(x=>Number(x).toString(16).padStart(2,'0')).join('');
      fonts.value=css.fontFamily.split(',')[0].replace(/["']/g,'');
      if (fonts.selectedIndex<0) fonts.selectedIndex=0;
    }
    line.onfocus=line.onmouseup=line.onkeyup=remember;
    line.addEventListener('blur',()=>{
      if (line.dataset.edited) { paint(); delete line.dataset.edited; }
    });
    line.oninput=()=>{ editParagraph(p,line.textContent); line.dataset.edited='1'; remember(); changed(); };
    line.onkeydown=e=>{
      if(e.key==='Enter' && !e.isComposing) {
        e.preventDefault();
        if(add) {add();changed();}
      }
    };
  }
  return {bind,changed};
}

function numbering(xml) {
  const sequences=new Map();
  if (xml) for (const num of descendants(xml,'num')) {
    const def=descendants(xml,'abstractNum').find(n=>attr(n,'w:abstractNumId')===wordVal(num,'abstractNumId'));
    if (def) sequences.set(attr(num,'w:numId'),{levels:descendants(def,'lvl'),counts:[]});
  }
  function number(n,fmt) {
    if (fmt?.includes('EnclosedCircle') && n<=20) return String.fromCodePoint(0x245f+n);
    if (fmt==='chineseCounting' && n<100) {
      const digits='〇一二三四五六七八九';
      return (n>=10?(n>=20?digits[Math.floor(n/10)]:'')+'十':'')+(n%10?digits[n%10]:'');
    }
    if (fmt==='lowerLetter'||fmt==='upperLetter') return String.fromCharCode((fmt==='lowerLetter'?96:64)+n);
    return n;
  }
  return pr=>{
    const seq=sequences.get(wordVal(pr,'numId'));
    if (!seq) return '';
    const i=Number(wordVal(pr,'ilvl')||0), {levels,counts}=seq;
    const lvl=levels[i];
    counts.length=i+1;
    counts[i]=counts[i]?counts[i]+1:Number(wordVal(lvl,'start')||1);
    if (wordVal(lvl,'numFmt')==='bullet') return '• ';
    return (wordVal(lvl,'lvlText')||'').replace(/%(\d)/g,(_,x)=>number(counts[x-1]||1,wordVal(levels[x-1],'numFmt')));
  };
}
function wordStyle(node,props) {
  if (!props) return;
  const css=node.style;
  for(const [tag,key,value] of [['b','fontWeight','bold'],['i','fontStyle','italic'],['u','textDecoration','underline']]) {
    if (child(props,tag)) css[key]=onFlag(wordVal(props,tag))?value:tag==='u'?'none':'normal';
  }
  if (wordVal(props,'sz')) css.fontSize=Number(wordVal(props,'sz'))/2+'pt';
  const color=wordVal(props,'color');
  if (/^[a-f0-9]{6}$/i.test(color)) css.color='#'+color;
  const fonts=child(props,'rFonts');
  const font=attr(fonts,'w:eastAsia')||attr(fonts,'w:ascii');
  if (font) css.fontFamily=font+', SimSun, serif';
}
async function readWord(session,content,tools) {
  const path='word/document.xml';
  const optional=n=>session.zip.file(n)?xmlPart(session.zip,n):null;
  const [xml,rels,nums,styles]=await Promise.all([xmlPart(session.zip,path),relationships(session.zip,path),optional('word/numbering.xml'),optional('word/styles.xml')]);
  if (session!==officeSession) return;
  const edit=setupEditing(session,content,tools,true);
  session.parts.set(path,xml);
  const number=numbering(nums);
  const body=first(xml,'body');
  const styleMap=new Map(styles?descendants(styles,'style').map(s=>[attr(s,'w:styleId'),s]):[]);
  content.classList.add('word');
  const sect=first(body,'sectPr'), margin=child(sect,'pgMar');
  const width=Number(attr(child(sect,'pgSz'),'w:w')||11906);
  content.style.maxWidth=width/20+'pt';
  for(const side of ['left','right','top','bottom']) {
    content.style.setProperty('padding-'+side,Math.min(width/4,Number(attr(margin,'w:'+side)||1150))/20+'pt');
  }
  function paragraph(p,parent) {
    const box=element('div',parent,null,'word-block');
    const line=element('p',box);
    const pr=child(p,'pPr');
    const style=styleMap.get(wordVal(pr,'pStyle'));
    const defaults=child(style,'pPr');
    const marker=number(child(pr,'numPr')||child(defaults,'numPr'));
    if(marker) line.dataset.marker=marker;
    const align=wordVal(pr,'jc')||wordVal(defaults,'jc');
    line.style.textAlign=align==='both'?'justify':align||'left';
    const space=child(pr,'spacing')||child(defaults,'spacing');
    const spacing=attr(space,'w:line');
    if (spacing) line.style.lineHeight=['exact','atLeast'].includes(attr(space,'w:lineRule'))?spacing/20+'pt':spacing/240;
    for (const [side,key] of [['Top','before'],['Bottom','after']]) {
      box.style['margin'+side]=Number(attr(space,'w:'+key)||0)/20+'pt';
    }
    const indent=child(pr,'ind');
    line.style.paddingLeft=Number(attr(indent,'w:left')||0)/20+'pt';
    line.style.textIndent=(Number(attr(indent,'w:firstLine')||0)-Number(attr(indent,'w:hanging')||0))/20+'pt';
    wordStyle(line,child(style,'rPr'));
    wordStyle(line,child(pr,'rPr'));
    function paint() {
      line.replaceChildren();
      for(const run of descendants(p,'r').filter(r=>r.namespaceURI===p.namespaceURI)) {
        const span=element('span',line);
        wordStyle(span,child(run,'rPr'));
        for(const part of run.children) {
          if(part.localName==='t') span.append(part.textContent);
          if(['br','cr','tab'].includes(part.localName)) span.append(part.localName==='tab'?'\t':'\n');
        }
      }
    }
    paint();
    if (!['br','cr','tab','fldChar','txbxContent'].some(n=>first(p,n))) {
      edit.bind(line,p,paint,()=>{
        const next=xml.createElementNS(p.namespaceURI,'w:p');
        p.after(next);
        const block=paragraph(next,parent);
        box.after(block);
        block.firstChild.focus();
      });
    } else line.title='特殊段落仅供阅读';
    for (const image of descendants(p,'blip')) picture(session,image,rels,box);
    return box;
  }
  function render(parent,container) {
    for (const node of parent.children) {
      if (node.localName==='p') paragraph(node,container);
      else if (['tbl','tr','tc'].includes(node.localName)) render(node,element({tbl:'table',tr:'tr',tc:'td'}[node.localName],container));
      else if (['sdt','sdtContent'].includes(node.localName)) render(node,container);
    }
  }
  render(body,content);
  tool(tools,'＋ 段落',()=>{
    const p=xml.createElementNS(body.namespaceURI,'w:p');
    body.insertBefore(p,child(body,'sectPr')||null);
    paragraph(p,content).firstChild.focus();
    edit.changed();
  });
}
