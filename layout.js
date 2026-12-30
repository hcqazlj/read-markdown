const emu=n=>Number(n||0)/9525;
function pptColor(fill,palette) {
  if (!fill) return '';
  const node=first(fill,'srgbClr')||first(fill,'schemeClr')||first(fill,'prstClr');
  const key=attr(node,'val');
  const rgb=palette[key]||key;
  if (!/^[0-9a-f]{6}$/i.test(rgb)) return '';
  const mod=Number(attr(child(node,'lumMod'),'val')??100000)/100000;
  const off=Number(attr(child(node,'lumOff'),'val')||0)/100000;
  const alpha=Number(attr(child(node,'alpha'),'val')??100000)/100000;
  return 'rgba('+rgb.match(/../g).map(v=>Math.round(parseInt(v,16)*mod+255*off)).join(',')+','+alpha+')';
}
function pptText(parent,shape,layout,palette,edit) {
  const body=child(shape,'txBody');
  if(!body) return;
  const fallback=child(layout,'txBody');
  const fontScale=Number(attr(first(body,'normAutofit'),'fontScale')||100000)/100000;
  const option=k=>attr(child(body,'bodyPr'),k)??attr(child(fallback,'bodyPr'),k);
  parent.style.padding=['tIns','rIns','bIns','lIns'].map((k,i)=>emu(option(k)??(i%2?91440:45720))+'px').join(' ');
  parent.style.justifyContent=({ctr:'center',b:'flex-end'})[option('anchor')]||'flex-start';
  for(const p of [...body.children].filter(n=>n.localName==='p')) {
    const line=element('p',parent);
    const pp=child(p,'pPr'), lvl='lvl'+(1+Number(attr(pp,'lvl')||0))+'pPr';
    const levels=[pp,child(child(body,'lstStyle'),lvl),child(child(fallback,'lstStyle'),lvl)].filter(Boolean);
    const defs=levels.map(n=>child(n,'defRPr')).filter(Boolean);
    const lookup=(nodes,k)=>nodes.map(n=>attr(n,k)).find(v=>v!=null);
    const base=Number(lookup(defs,'sz')||1800)/100;
    line.style.fontSize=base*fontScale+'pt';
    line.style.lineHeight=Number(levels.map(n=>attr(child(child(n,'lnSpc'),'spcPct'),'val')).find(Boolean)||115000)/100000;
    line.style.textAlign=({ctr:'center',r:'right',just:'justify'})[lookup(levels,'algn')]||'left';
    line.style.marginLeft=emu(lookup(levels,'marL'))+'px';
    function paint() {
      line.replaceChildren();
      for(const run of p.children) {
        if(run.localName==='br') {element('br',line);continue;}
        if(!child(run,'t')) continue;
        const span=element('span',line,child(run,'t').textContent);
        const props=[child(run,'rPr'),...defs].filter(Boolean);
        const value=k=>lookup(props,k);
        if(value('sz')) span.style.fontSize=Number(value('sz'))*fontScale/100+'pt';
        const font=props.flatMap(n=>['ea','latin'].map(k=>attr(child(n,k),'typeface'))).find(f=>f&&!f.startsWith('+'));
        if(font) span.style.fontFamily=font+', Microsoft YaHei, sans-serif';
        span.style.color=props.map(n=>pptColor(child(n,'solidFill'),palette)).find(Boolean)||'';
        if(onFlag(value('b')??'0')) span.style.fontWeight='bold';
        if(onFlag(value('i')??'0')) span.style.fontStyle='italic';
        if(onFlag(value('u')??'none')) span.style.textDecoration='underline';
      }
    }
    paint();
    if(edit && !first(p,'fld') && !first(p,'br')) edit.bind(line,p,paint);
  }
}

async function readSlides(session,content,tools) {
  const path='ppt/presentation.xml';
  const presentation=await xmlPart(session.zip,path);
  const paths=await relationships(session.zip,path);
  if(session!==officeSession) return;
  const size=first(presentation,'sldSz');
  const width=emu(attr(size,'cx'))||1280, height=emu(attr(size,'cy'))||720;
  const pick=element('select',tools);
  pick.title='跳到幻灯片';
  const edit=setupEditing(session,content,tools,false);
  const pages=[], cache=new Map();
  content.classList.add('slides');
  pick.onchange=()=>pages[pick.selectedIndex]?.scrollIntoView({block:'start'});
  const scroll=$('officeScroll');
  scroll.onscroll=()=>{
    if (session!==officeSession || !pages.length) return;
    const top=scroll.getBoundingClientRect().top+scroll.clientHeight*.4;
    const page=pages.findIndex(el=>el.getBoundingClientRect().bottom>=top);
    pick.selectedIndex=page<0?pages.length-1:page;
  };
  const fit=()=>content.style.setProperty('--scale',String(content.clientWidth/width));
  session.resize=new ResizeObserver(fit);
  session.resize.observe(content);
  fit();
  async function part(file) {
    if(!file || !session.zip.file(file)) return {rels:new Map()};
    if(!cache.has(file)) cache.set(file,{xml:await xmlPart(session.zip,file),rels:await relationships(session.zip,file)});
    return cache.get(file);
  }
  const linked=(part,dir)=>[...part.rels.values()].find(v=>v.startsWith('ppt/'+dir+'/'));
  const ids=descendants(presentation,'sldId');
  for(const id of ids) {
    const file=paths.get(attr(id,'r:id'));
    const slide=await part(file);
    const layout=await part(linked(slide,'slideLayouts'));
    const master=await part(linked(layout,'slideMasters'));
    const theme=await part(linked(master,'theme'));
    if(session!==officeSession) return;
    session.parts.set(file,slide.xml);
    const palette={dk1:'000000',lt1:'FFFFFF',black:'000000',white:'FFFFFF'};
    if(theme.xml) for(const n of first(theme.xml,'clrScheme')?.children||[]) {
      palette[n.localName]=attr(n.firstElementChild,'lastClr')||attr(n.firstElementChild,'val');
    }
    palette.tx1=palette.dk1;
    palette.bg1=palette.lt1;
    const page=element('section',content);
    pages.push(page);
    const title=descendants(slide.xml,'t').find(t=>t.textContent.trim())?.textContent||'';
    const label='第 '+pages.length+' 页';
    pick.add(new Option(label+'  '+title.slice(0,22)));
    element('small',page,label+' / '+ids.length);
    const canvas=element('div',page,null,'slide-canvas');
    Object.assign(canvas.style,{width:width+'px',height:height+'px'});
    const placeholders=new Map();
    const jobs=[];
    function draw(tree,parent,rels,live,group) {
      for(const shape of tree.children) {
        if(!['sp','pic','grpSp','cxnSp','graphicFrame'].includes(shape.localName)) continue;
        if (attr(first(shape,'cNvPr'),'hidden')==='1') continue;
        const ph=shape.localName==='grpSp'?null:first(shape,'ph');
        const idx=attr(ph,'idx')||'0';
        const inherited=ph?placeholders.get(idx):null;
        if(!live && ph) {placeholders.set(idx,shape);continue;}
        const pr=child(shape,'spPr')||child(shape,'grpSpPr');
        const base=child(inherited,'spPr');
        const transform=child(pr,'xfrm')||child(base,'xfrm')||child(shape,'xfrm');
        if(!transform) continue;
        const off=child(transform,'off'), ext=child(transform,'ext');
        const x=emu(attr(off,'x')), y=emu(attr(off,'y')), w=emu(attr(ext,'cx')), h=emu(attr(ext,'cy'));
        const box=element('div',parent,null,'ppt-object');
        const style=box.style;
        Object.assign(style,{left:(x-group.x)*group.sx+'px',top:(y-group.y)*group.sy+'px',
          width:w*group.sx+'px',height:h*group.sy+'px'});
        if(attr(transform,'rot')) style.transform='rotate('+attr(transform,'rot')/60000+'deg)';
        if(shape.localName==='grpSp') {
          const origin=child(transform,'chOff'), scale=child(transform,'chExt');
          draw(shape,box,rels,live,{x:emu(attr(origin,'x')),y:emu(attr(origin,'y')),sx:group.sx*w/(emu(attr(scale,'cx'))||w||1),sy:group.sy*h/(emu(attr(scale,'cy'))||h||1)});
          continue;
        }
        const prop=k=>child(pr,k)||child(base,k);
        if (!child(pr,'noFill')) style.background=pptColor(prop('solidFill')||prop('gradFill'),palette);
        const geometry=attr(prop('prstGeom'),'prst');
        if(geometry==='ellipse') style.borderRadius='50%';
        else if(geometry==='roundRect'||(prop('custGeom') && first(prop('custGeom'),'arcTo'))) style.borderRadius=Math.min(w,h)*.09+'px';
        const stroke=prop('ln');
        const color=pptColor(child(stroke,'solidFill'),palette);
        const blip=first(shape,'blip');
        if(prop('custGeom') && drawGeometry(box,prop('custGeom'),style.backgroundColor,color,transform,!!blip)) {
          style.background='none';
        } else if(color) style.border=Math.max(1,emu(attr(stroke,'w')))+'px solid '+color;
        if(blip) {
          style.overflow='hidden';
          style.background='none';
          const crop=child(blip.parentElement,'srcRect');
          const [l,t,r,b]=['l','t','r','b'].map(k=>Number(attr(crop,k)||0)/100000);
          const frame=element('div',box,null,'ppt-crop');
          frame.style.position='absolute';
          for (const [size,side,start,end] of [['width','left',l,r],['height','top',t,b]]) {
            const visible=1-start-end;
            if (visible<=0) continue;
            frame.style[size]=100/visible+'%';
            frame.style[side]=-100*start/visible+'%';
          }
          jobs.push(picture(session,blip,rels,frame,palette));
        }
        if(first(shape,'tbl')) {
          const table=element('table',box);
          for(const row of descendants(shape,'tr')) {
            const tr=element('tr',table);
            for(const cell of descendants(row,'tc')) {
              const td=element('td',tr);
              pptText(td,cell,null,palette,live?edit:null);
            }
          }
        }
        if (descendants(shape,'t').some(t=>t.textContent.trim())) pptText(box,shape,inherited,palette,live?edit:null);
      }
    }
    for(const layer of [master,layout,slide]) {
      if(!layer.xml) continue;
      const bg=first(layer.xml,'bgPr');
      if(bg) canvas.style.backgroundColor=pptColor(bg,palette)||'white';
      const tree=first(layer.xml,'spTree');
      if(tree) draw(tree,canvas,layer.rels,layer===slide,{x:0,y:0,sx:1,sy:1});
    }
    if (!first(slide.xml,'spTree')) for(const para of descendants(slide.xml,'p')) element('h2',canvas,descendants(para,'t').map(t=>t.textContent).join(''));
    await Promise.all(jobs);
  }
}

let clipSerial=0;
function drawGeometry(box,geometry,fill,stroke,transform,clipImage) {
  const paths=descendants(geometry,'path');
  if(!paths.length) return false;
  const ns='http://www.w3.org/2000/svg';
  const fragment=document.createDocumentFragment();
  const clip=document.createElementNS(ns,'clipPath');
  clip.setAttribute('clipPathUnits','objectBoundingBox');
  for(const path of paths) {
    const w=Number(attr(path,'w')),h=Number(attr(path,'h'));
    if(!w||!h) return false;
    const commands=[];
    for(const command of path.children) {
      const code={moveTo:'M',lnTo:'L',cubicBezTo:'C',quadBezTo:'Q',close:'Z'}[command.localName];
      const points=descendants(command,'pt').flatMap(pt=>[Number(attr(pt,'x')),Number(attr(pt,'y'))]);
      if(!code||!points.every(Number.isFinite)) return false;
      commands.push(code+points.join(' '));
    }
    const svg=document.createElementNS(ns,'svg');
    svg.setAttribute('viewBox','0 0 '+w+' '+h);
    svg.setAttribute('preserveAspectRatio','none');
    svg.style.cssText='position:absolute;inset:0;width:100%;height:100%;overflow:visible';
    svg.style.transform='scale('+(attr(transform,'flipH')==='1'?-1:1)+','+(attr(transform,'flipV')==='1'?-1:1)+')';
    const curve=document.createElementNS(ns,'path');
    curve.setAttribute('d',commands.join(' '));
    if(clipImage) {
      const flipX=attr(transform,'flipH')==='1', flipY=attr(transform,'flipV')==='1';
      curve.setAttribute('transform',`translate(${+flipX} ${+flipY}) scale(${(flipX?-1:1)/w} ${(flipY?-1:1)/h})`);
      clip.append(curve);
      continue;
    }
    curve.setAttribute('fill',attr(path,'fill')==='none'?'none':fill||'none');
    curve.setAttribute('stroke',stroke||'none');
    curve.setAttribute('vector-effect','non-scaling-stroke');
    svg.append(curve);
    fragment.append(svg);
  }
  if(clipImage) {
    const svg=document.createElementNS(ns,'svg');
    svg.style.cssText='position:absolute;width:0;height:0';
    clip.id='ppt-mask-'+ ++clipSerial;
    svg.append(clip);
    fragment.append(svg);
    box.style.clipPath='url(#'+clip.id+')';
  }
  box.append(fragment);
  return true;
}
