// Keep previews and presentations on the editable canvas so unsaved changes
// appear immediately. Only the navigation thumbnails use read-only copies.
function setupDeck(session,pages,pick,width,height) {
  const stage=$('deckStage'), scroll=$('officeScroll'), office=$('office');
  const content=pages[0].parentElement;
  const events=new AbortController();
  const listen=(el,type,handler)=>el.addEventListener(type,handler,{signal:events.signal});
  const nav=element('nav',$('officeWork'),null,'deck-nav');
  stage.before(nav);
  nav.setAttribute('aria-label','幻灯片列表');
  const heading=element('div',nav,'幻灯片 · '+pages.length,'deck-title');
  const list=element('div',nav,null,'deck-list');
  const toolbar=element('div',$('officeBar'),null,'deck-tools');
  $('officeName').after(toolbar);
  const toggle=tool(toolbar,'幻灯片',()=>showList(nav.hidden));
  const preview=tool(toolbar,'预览',()=>changeMode(mode==='edit'?'preview':'edit'));
  const start=tool(toolbar,'▶ 放映',play);
  start.title='从当前页全屏放映';
  tool(heading,'‹',()=>showList(false)).title='收起幻灯片列表';
  const controls=element('div',stage,null,'deck-controls');
  const prev=tool(controls,'‹ 上一页',()=>go(index-1));
  const counter=element('span',controls);
  const next=tool(controls,'下一页 ›',()=>go(index+1));
  const exit=tool(controls,'退出放映',stop);
  let index=0, mode='edit', previous='edit', hideTimer;
  const mobile=matchMedia('(max-width:768px)');
  function showList(open) {
    nav.hidden=!open;
    toggle.setAttribute('aria-expanded',String(open));
  }
  showList(!mobile.matches);
  listen(mobile,'change',()=>showList(!mobile.matches));
  const thumbs=pages.map((page,i)=>{
    const button=element('button',list,null,'deck-thumb');
    button.title=pick.options[i].text;
    button.setAttribute('aria-label',button.title);
    element('span',button,i+1);
    const frame=element('div',button,null,'deck-mini');
    frame.style.aspectRatio=width+'/'+height;
    function update() {
      const copy=page.querySelector('.slide-canvas').cloneNode(true);
      copy.inert=true;
      copy.querySelectorAll('[contenteditable]').forEach(n=>n.removeAttribute('contenteditable'));
      for(const clip of copy.querySelectorAll('clipPath[id]')) {
        clip.id+='-mini';
        clip.closest('.ppt-object').style.clipPath='url(#'+clip.id+')';
      }
      frame.replaceChildren(copy);
    }
    update();
    const observer=new MutationObserver(update);
    observer.observe(page,{subtree:true,childList:true,characterData:true,attributes:true});
    events.signal.addEventListener('abort',()=>observer.disconnect());
    button.onclick=()=>{go(i);if(mobile.matches) showList(false);};
    return button;
  });

  function fit() {
    if(!nav.hidden) list.style.setProperty('--scale',thumbs[0].lastElementChild.clientWidth/width);
    const available=mode==='edit'?content.clientWidth:scroll.clientWidth;
    const scale=mode==='edit'?available/width:Math.min(available/width,scroll.clientHeight/height);
    content.style.setProperty('--scale',scale);
  }
  session.resize=new ResizeObserver(fit);
  for (const node of [list,scroll,content]) session.resize.observe(node);
  function mark(i) {
    pages[index].classList.remove('current-slide');
    pages[i].classList.add('current-slide');
    thumbs[index].removeAttribute('aria-current');
    index=pick.selectedIndex=i;
    counter.textContent=(i+1)+' / '+pages.length;
    prev.disabled=i===0;
    next.disabled=i===pages.length-1;
    thumbs[i].setAttribute('aria-current','page');
    if(!nav.hidden && mode!=='play') {
      const rect=thumbs[i].getBoundingClientRect(), bounds=list.getBoundingClientRect();
      if(rect.top<bounds.top) list.scrollTop+=rect.top-bounds.top;
      else if(rect.bottom>bounds.bottom) list.scrollTop+=rect.bottom-bounds.bottom;
    }
  }
  function go(i) {
    if(i<0 || i>=pages.length) return;
    mark(i);
    if(mode==='edit') pages[i].scrollIntoView({block:'start'});
  }
  pick.onchange=()=>go(pick.selectedIndex);
  scroll.onscroll=()=>{
    if(mode!=='edit') return;
    const top=scroll.getBoundingClientRect().top+scroll.clientHeight*.4;
    const current=pages.findIndex(el=>el.getBoundingClientRect().bottom>=top);
    if(current!==index) mark(current<0?pages.length-1:current);
  };
  function changeMode(value) {
    mode=value;
    office.dataset.deck=value;
    content.inert=mode!=='edit';
    preview.textContent=mode==='edit'?'预览':'返回编辑';
    exit.hidden=mode!=='play';
    controls.hidden=mode==='edit';
    scroll.scrollTop=0;
    fit();
    go(index);
  }
  function reveal() {
    clearTimeout(hideTimer);
    stage.classList.remove('quiet');
    if(mode==='play') hideTimer=setTimeout(()=>stage.classList.add('quiet'),2400);
  }
  async function play() {
    previous=mode;
    changeMode('play');
    reveal();
    try { await stage.requestFullscreen(); }
    catch { /* Fixed-position presentation is available without the fullscreen API. */ }
  }
  function stop() {
    if(mode!=='play') return;
    changeMode(previous);
    reveal();
    if(document.fullscreenElement===stage) document.exitFullscreen().catch(()=>{});
  }
  listen(document,'fullscreenchange',()=>{
    if(mode==='play' && document.fullscreenElement!==stage) stop();
    fit();
  });
  listen(document,'keydown',e=>{
    if(mode==='edit'||e.ctrlKey||e.metaKey||e.altKey) return;
    if(e.key==='Escape') {
      e.preventDefault();
      if(mode==='play') stop(); else changeMode('edit');
      return;
    }
    if(mode!=='play' && e.target.matches('select,input')) return;
    const offsets={ArrowRight:1,ArrowDown:1,PageDown:1,' ':1,ArrowLeft:-1,ArrowUp:-1,PageUp:-1};
    if(!Object.hasOwn(offsets,e.key) && !['Home','End'].includes(e.key)) return;
    e.preventDefault();
    go(e.key==='Home'?0:e.key==='End'?pages.length-1:index+offsets[e.key]);
  });
  listen(stage,'pointermove',reveal);
  listen(scroll,'click',e=>{
    if(mode==='play') go(index+(e.clientX<stage.clientWidth*.25?-1:1));
  });
  session.closeDeck=()=>{
    events.abort();
    clearTimeout(hideTimer);
    if(document.fullscreenElement===stage) document.exitFullscreen().catch(()=>{});
    stage.classList.remove('quiet');
    delete office.dataset.deck;
    nav.remove(); toolbar.remove(); controls.remove();
  };
  controls.hidden=true;
  office.dataset.deck='edit';
  fit();
  mark(0);
}
