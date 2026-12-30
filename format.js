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
  const toggles={};
  for (const [key,label] of [['b','加粗'],['i','斜体'],['u','下划线'],...(word?[['strike','删除线']]:[])]) {
    const button=toggles[key]=tool(tools,label,()=>apply(key));
    button.dataset.format=key;
    button.title=key==='strike'?label:label+' (Ctrl+'+key.toUpperCase()+')';
    button.setAttribute('aria-pressed','false');
    button.onmousedown=e=>e.preventDefault();
  }
  function updateToggles(css) {
    const state={b:+css.fontWeight>=600,i:css.fontStyle==='italic',
      u:css.textDecorationLine.includes('underline'),strike:css.textDecorationLine.includes('line-through')};
    for(const [key,button] of Object.entries(toggles)) button.setAttribute('aria-pressed',String(state[key]));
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
    if (key==='strike') value=active.textDecorationLine.includes('line-through')?'0':'1';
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
    updateToggles(getComputedStyle(selected.span||line));
    if (document.activeElement===line) {
      const range=document.createRange();
      const walker=document.createTreeWalker(line,NodeFilter.SHOW_TEXT);
      let offset=0, started=false;
      while(walker.nextNode()) {
        const node=walker.currentNode, limit=offset+node.length;
        if(!started && start<=limit) {range.setStart(node,start-offset);started=true;}
        if(end<=limit) {
          range.setEnd(node,end-offset);
          getSelection().removeAllRanges();
          getSelection().addRange(range);
          break;
        }
        offset=limit;
      }
    }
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
      let offset=0;
      const span=[...line.children].find(n=>{
        offset+=n.textContent.length;
        return offset>start;
      })||line.lastElementChild||line;
      selected={line,p,paint,start,end:start+range.toString().length,span};
      const css=getComputedStyle(span);
      updateToggles(css);
      size.value=Math.round(parseFloat(css.fontSize)*.75*10)/10;
      const rgb=css.color.match(/\d+/g);
      if (rgb) color.value='#'+rgb.slice(0,3).map(x=>Number(x).toString(16).padStart(2,'0')).join('');
      fonts.value=css.fontFamily.split(',')[0].replace(/["']/g,'');
      if (fonts.selectedIndex<0) fonts.selectedIndex=0;
    }
    line.onfocus=line.onmouseup=remember;
    line.onkeyup=e=>{ if(!e.ctrlKey && !e.metaKey && !['Control','Meta'].includes(e.key)) remember(); };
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
  return {bind,changed,selection:()=>selected};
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
    if (!Number.isFinite(n)) return '';
    if (fmt==='lowerLetter'||fmt==='upperLetter') {
      let letters='';
      while(n>0) { n--; letters=String.fromCharCode(65+n%26)+letters; n=Math.floor(n/26); }
      return fmt==='lowerLetter'?letters.toLowerCase():letters;
    }
    if (fmt==='lowerRoman'||fmt==='upperRoman') {
      if(n>3999) return n;
      let roman='';
      for(const [value,symbol] of [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']]) {
        while(n>=value) {roman+=symbol; n-=value;}
      }
      return fmt==='lowerRoman'?roman.toLowerCase():roman;
    }
    return n;
  }
  return pr=>{
    const seq=sequences.get(wordVal(pr,'numId'));
    if (!seq || wordVal(pr,'numId')==='0') return '';
    const i=Number(wordVal(pr,'ilvl')||0), {levels,counts}=seq;
    if(!Number.isInteger(i) || i<0 || i>8) return '';
    const lvl=levels[i];
    counts.length=i+1;
    counts[i]=counts[i]?counts[i]+1:Number(wordVal(lvl,'start')||1);
    if (wordVal(lvl,'numFmt')==='bullet') return ['▪','—','•','○','■'].includes(wordVal(lvl,'lvlText'))?wordVal(lvl,'lvlText'):'•';
    return (wordVal(lvl,'lvlText')||'').replace(/%(\d)/g,(_,x)=>number(counts[x-1]||1,wordVal(levels[x-1],'numFmt')));
  };
}
function wordStyle(node,props) {
  if (!props) return;
  const css=node.style;
  for(const [tag,key,value] of [['b','fontWeight','bold'],['i','fontStyle','italic']]) {
    if (child(props,tag)) css[key]=onFlag(wordVal(props,tag))?value:tag==='u'?'none':'normal';
  }
  if(child(props,'u') || child(props,'strike')) {
    const lines=[];
    if(child(props,'u') && onFlag(wordVal(props,'u'))) lines.push('underline');
    if(child(props,'strike') && onFlag(wordVal(props,'strike'))) lines.push('line-through');
    css.textDecoration=lines.join(' ')||'none';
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
  const [relXml,types]=nums?[]:await Promise.all([optional('word/_rels/document.xml.rels'),optional('[Content_Types].xml')]);
  if(session!==officeSession) return;
  const lists=wordLists(session,content,tools,nums,relXml,types,edit);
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
    lists.register(line,p,child(defaults,'numPr'));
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
        if(!lists.continueList(p,next)) return;
        p.after(next);
        const block=paragraph(next,parent);
        box.after(block);
        lists.refresh();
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
  lists.refresh();
  tool(tools,'＋ 段落',()=>{
    const p=xml.createElementNS(body.namespaceURI,'w:p');
    body.insertBefore(p,child(body,'sectPr')||null);
    paragraph(p,content).firstChild.focus();
    edit.changed();
  });
}
const listFormats = {
  decimal:['decimal','%1.','1.  2.  3.'],
  bracket:['decimal','（%1）','（1）（2）'],
  chinese:['chineseCounting','%1、','一、二、三、'],
  chineseBracket:['chineseCounting','（%1）','（一）（二）'],
  circle:['decimalEnclosedCircleChinese','%1','①  ②  ③'],
  upper:['upperLetter','%1.','A.  B.  C.'],
  lower:['lowerLetter','%1)','a)  b)  c)'],
  roman:['upperRoman','%1.','I.  II.  III.'],
  dot:['bullet','•','•  项目符号'],
  square:['bullet','▪','▪  方块'],
  dash:['bullet','—','—  短横线']
};

function wordLists(session,content,tools,nums,rels,types,edit) {
  const defaultsByParagraph=new WeakMap();
  const spacing=element('select',tools);
  spacing.title='行距';
  spacing.add(new Option('行距',''));
  for(const height of [1,1.15,1.5,2,2.5,3]) spacing.add(new Option(height+' 倍',height));
  spacing.onchange=()=>{
    const multiple=Number(spacing.value);
    spacing.selectedIndex=0;
    const entry=edit.selection();
    if(!entry) return showToast('请先点击段落');
    if(!multiple) return;
    const node=ensure(ensure(entry.p,'pPr',true),'spacing');
    setWord(node,'line',Math.round(multiple*240));
    setWord(node,'lineRule','auto');
    entry.line.style.lineHeight=multiple;
    edit.changed();
  };
  const select=element('select',tools);
  select.title='段落编号';
  select.add(new Option('编号与项目符号',''));
  select.add(new Option('取消编号','none'));
  for (const [key,entry] of Object.entries(listFormats)) select.add(new Option(entry[2],key));
  const current=p=>child(child(p,'pPr'),'numPr')||defaultsByParagraph.get(p);
  function refresh() {
    const next=numbering(nums);
    for (const line of content.querySelectorAll('.word-block > p')) {
      const marker=next(current(line.wordParagraph));
      if(marker) line.dataset.marker=marker;
      else delete line.dataset.marker;
    }
  }
  function createPart(p) {
    const root=document.implementation.createDocument(p.namespaceURI,'w:numbering');
    rels??=document.implementation.createDocument('http://schemas.openxmlformats.org/package/2006/relationships','Relationships');
    const relationship=rels.createElementNS(rels.documentElement.namespaceURI,'Relationship');
    const ids=new Set(descendants(rels,'Relationship').map(r=>attr(r,'Id')));
    let id=1;
    while(ids.has('rId'+id)) id++;
    relationship.setAttribute('Id','rId'+id);
    relationship.setAttribute('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering');
    relationship.setAttribute('Target','numbering.xml');
    rels.documentElement.append(relationship);
    const override=types.createElementNS(types.documentElement.namespaceURI,'Override');
    override.setAttribute('PartName','/word/numbering.xml');
    override.setAttribute('ContentType','application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml');
    types.documentElement.append(override);
    session.parts.set('word/_rels/document.xml.rels',rels);
    session.parts.set('[Content_Types].xml',types);
    return root;
  }
  function makeList(p,key) {
    nums??=createPart(p);
    session.parts.set('word/numbering.xml',nums);
    const [format,pattern]=listFormats[key];
    const root=nums.documentElement;
    const make=tag=>nums.createElementNS(root.namespaceURI,'w:'+tag);
    const nextId=tag=>1+descendants(nums,tag).reduce((max,n)=>Math.max(max,Number(attr(n,'w:'+tag+'Id'))||0),0);
    const id=nextId('num'), abs=nextId('abstractNum');
    const def=make('abstractNum');
    setWord(def,'abstractNumId',abs);
    root.insertBefore(def,child(root,'num')||null);
    const level=ensure(def,'lvl');
    setWord(level,'ilvl',0);
    for(const [name,value] of [['start',1],['numFmt',format],['suff','space'],['lvlText',pattern],['lvlJc','left']]) setWord(ensure(level,name),'val',value);
    const num=make('num');
    setWord(num,'numId',id);
    setWord(ensure(num,'abstractNumId'),'val',abs);
    root.append(num);
    return id;
  }
  function setList(p,key) {
    const previous=current(p.previousElementSibling);
    const prevId=wordVal(previous,'numId');
    const pr=ensure(p,'pPr',true);
    child(pr,'numPr')?.remove();
    if(key==='none' && !defaultsByParagraph.get(p)) return;
    let id=0;
    if (key!=='none') {
      const prevNum=nums && descendants(nums,'num').find(n=>attr(n,'w:numId')===prevId);
      const def=prevNum && descendants(nums,'abstractNum').find(n=>attr(n,'w:abstractNumId')===wordVal(prevNum,'abstractNumId'));
      const level=def && child(def,'lvl');
      id=level && wordVal(level,'numFmt')===listFormats[key][0] && wordVal(level,'lvlText')===listFormats[key][1] ? prevId : makeList(p,key);
    }
    const num=ensure(pr,'numPr');
    pr.insertBefore(num,[...pr.children].find(n=>['spacing','ind','jc','rPr','sectPr'].includes(n.localName))||null);
    setWord(ensure(num,'ilvl'),'val',0);
    setWord(ensure(num,'numId'),'val',id);
  }
  select.onchange=()=>{
    const key=select.value;
    select.selectedIndex=0;
    const entry=edit.selection();
    if(!entry) return showToast('请先点击要编号的段落');
    if(!key) return;
    setList(entry.p,key);
    refresh();
    edit.changed();
    entry.line.focus();
    getSelection().selectAllChildren(entry.line);
    getSelection().collapseToEnd();
  };
  return {
    register(line,p,defaults) {
      line.wordParagraph=p;
      defaultsByParagraph.set(p,defaults);
    },
    refresh,
    continueList(p,next) {
      const num=current(p);
      if(!num || wordVal(num,'numId')==='0') return true;
      if(descendants(p,'t').some(t=>t.textContent.trim()) || first(p,'drawing')) {
        ensure(next,'pPr').append(num.cloneNode(true));
        return true;
      }
      setList(p,'none');
      refresh();
      return false;
    }
  };
}
