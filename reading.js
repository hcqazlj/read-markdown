// Use one player per video in a table, preferring the linked thumbnail over the title.
function embedVideos(fragment) {
  const groups = new Map();
  for (const link of fragment.querySelectorAll('a[href]')) {
    if (!/^(https?:|\/\/)/i.test(link.getAttribute('href')) || !/\.(mp4|webm|mov|m4v|ogv)$/i.test(link.pathname)) continue;
    const scope = link.closest('table') || link;
    if (!groups.has(scope)) groups.set(scope,new Map());
    const urls = groups.get(scope);
    if (!urls.has(link.href)) urls.set(link.href,[]);
    urls.get(link.href).push(link);
  }
  for (const urls of groups.values()) {
    for (const [url,links] of urls) {
      const host = links.find(a => a.querySelector('img')) || links[0];
      const video = document.createElement('video');
      video.dataset.inline = url;
      video.setAttribute('aria-label',host.querySelector('img')?.alt || host.textContent.trim() || '视频');
      if (host.querySelector('img') || host.textContent.trim() === url) host.replaceWith(video);
      else host.after(video);
      for (const link of links) {
        link.onclick = e => {
          if (e.ctrlKey || e.metaKey || e.shiftKey || video.error) return;
          e.preventDefault();
          e.stopPropagation();
          video.scrollIntoView({block:'nearest'});
          video.controls = true;
          video.play().catch(()=>{});
        };
      }
    }
  }
}

function preparePlayers(fragment) {
  for (const player of fragment.querySelectorAll('video,iframe[data-youtube]')) {
    const box = document.createElement('span');
    const status = document.createElement('span');
    box.className = 'media-box';
    status.className = 'media-status busy';
    status.setAttribute('role','status');
    player.replaceWith(box);
    box.append(player,status);
    function loading(text) {
      status.hidden = false;
      status.classList.add('busy');
      status.textContent = text;
    }
    function ready() { status.hidden = true; }
    loading('正在加载视频…');
    if (player.tagName === 'IFRAME') {
      player.onload = () => { if (player.getAttribute('src')) ready(); };
      continue;
    }
    player.onloadstart = ()=>loading('正在加载视频…');
    player.onwaiting = ()=>{ if (!player.paused) loading(player.currentTime ? '正在缓冲…' : '正在加载视频…'); };
    player.onloadeddata = player.oncanplay = player.onplaying = ready;
    player.addEventListener('pause',()=>{ if (player.readyState >= 2 && !player.error) ready(); });
    player.onerror = ()=>{
      status.hidden = false;
      status.classList.remove('busy');
      status.textContent = '视频加载失败';
      const url = player.dataset.inline || player.currentSrc;
      if (!/^https?:/i.test(url)) return;
      const link = document.createElement('a');
      link.href = url;
      link.textContent = '打开原视频 ↗';
      status.append(link);
    };
  }
}

let videoObserver;
function observeVideos() {
  videoObserver?.disconnect();
  videoObserver = new IntersectionObserver(entries => {
    for (const {target:video,isIntersecting} of entries) {
      if (!video.isConnected) continue;
      const visible = isIntersecting && !document.hidden;
      if (video.tagName === 'IFRAME') {
        if (!video.src && visible) video.src = video.dataset.youtube;
        else if (video.src) {
          const command = {event:'command',func:visible ? 'playVideo' : 'pauseVideo',args:[]};
          video.contentWindow?.postMessage(JSON.stringify(command),new URL(video.src).origin);
        }
        continue;
      }
      video.hiddenByScroll = !visible;
      if (!visible) {
        if (!video.paused) video.pause();
        continue;
      }
      if (!video.src && video.dataset.inline) video.src = video.dataset.inline;
      if (!video.hasAttribute('data-paused')) video.play().catch(()=>{});
    }
  },{root:previewScroll});
  previewEl.querySelectorAll('iframe[data-youtube]').forEach(frame=>videoObserver.observe(frame));
  for (const video of previewEl.querySelectorAll('video')) {
    video.controls = video.playsInline = video.defaultMuted = video.muted = true;
    video.preload = 'none';
    video.removeAttribute('autoplay');
    video.onpause = () => {
      if (!document.hidden && !video.hiddenByScroll && !video.ended) video.setAttribute('data-paused','');
    };
    video.onplay = () => video.removeAttribute('data-paused');
    videoObserver.observe(video);
  }
}
document.addEventListener('visibilitychange',()=>{
  for (const video of document.querySelectorAll('#preview video, #preview iframe[data-youtube]')) {
    videoObserver.unobserve(video); videoObserver.observe(video);
  }
});

// Marked retains the source consumed by each block. Temporary markers survive
// sanitizing without adding wrapper elements that would break heading folding.
function renderBlocks(text) {
  let cursor = 0, line = 0;
  return marked.lexer(text).map(token => {
    const start = text.indexOf(token.raw,cursor);
    const end = start < 0 ? cursor : start + token.raw.length;
    line += text.slice(cursor,start < 0 ? cursor : start).split('\n').length - 1;
    const marker = '<span data-md-line="' + line + '"></span>';
    line += text.slice(Math.max(cursor,start),end).split('\n').length - 1;
    cursor = end;
    return token.type === 'space' ? '' : marker + marked.parser([token]);
  }).join('');
}

let blocks = [];
function mapBlocks() {
  blocks = [];
  for (const marker of previewEl.querySelectorAll(':scope > span[data-md-line]')) {
    const el = marker.nextElementSibling;
    const line = Number(marker.dataset.mdLine);
    marker.remove();
    if (!el || !Number.isInteger(line)) continue;
    blocks.push({line,el});
    if (el.matches('table')) {
      el.querySelectorAll('tbody > tr').forEach((row,i)=>blocks.push({line:line+i+2,el:row}));
    } else if (el.matches('p')) {
      el.querySelectorAll('br').forEach((br,i)=>{
        let next = br.nextSibling;
        if (next?.nodeType === Node.TEXT_NODE && !next.textContent.trim()) next = next.nextSibling;
        if (next) blocks.push({line:line+i+1,el:next});
      });
    }
  }
}

// Measure soft wraps using the textarea's actual content width and font.
function createScrollSync() {
  const mirror = document.createElement('div');
  mirror.id = 'sourceMirror';
  mirror.setAttribute('aria-hidden','true');
  document.body.append(mirror);
  let lines = [], points = [], driver = previewScroll, pending = 0, caret = false;
  const ignore = new WeakMap();
  let anchor = null, animation = 0, animateClick = false;
  const panes = [sourceEl,previewScroll];
  const limit = pane => Math.max(0,pane.scrollHeight-pane.clientHeight);
  const clamp = (value,max)=>Math.max(0,Math.min(max,value));
  function measureSource() {
    const css = getComputedStyle(sourceEl);
    for (const key of ['fontFamily','fontSize','fontWeight','lineHeight','letterSpacing','padding','tabSize','wordBreak','overflowWrap'])
      mirror.style[key] = css[key];
    mirror.style.width = sourceEl.clientWidth + 'px';
    const frag = document.createDocumentFragment();
    lines = sourceEl.value.split('\n').map(text=>{
      const row = document.createElement('div');
      row.textContent = text || '\u200b';
      frag.append(row);
      return row;
    });
    mirror.replaceChildren(frag);
  }
  function measure() {
    if (currentView !== 'both' || !sourceEl.clientWidth || !previewScroll.clientWidth) return;
    if (!lines.length || mirror.offsetWidth !== sourceEl.clientWidth) measureSource();
    const origin = previewScroll.getBoundingClientRect().top - previewScroll.scrollTop;
    points = [[0,0]];
    for (const {line,el} of blocks) {
      if (!lines[line]) continue;
      const x = lines[line].offsetTop;
      let rect;
      if (el.nodeType === Node.TEXT_NODE) {
        const range = document.createRange();
        range.selectNodeContents(el);
        rect = range.getBoundingClientRect();
      } else rect = el.getBoundingClientRect();
      const y = rect.top - origin;
      const last = points.at(-1);
      if (rect.height && x > last[0] && y > last[1]) points.push([x,y]);
    }
    points.push([sourceEl.scrollHeight,previewScroll.scrollHeight]);
  }
  function translate(value,axis) {
    for (let i=1;i<points.length;i++) {
      const a=points[i-1], b=points[i];
      if (b[axis] < value) continue;
      const fraction = (value-a[axis]) / Math.max(1,b[axis]-a[axis]);
      return a[1-axis] + fraction*(b[1-axis]-a[1-axis]);
    }
    return 0;
  }
  function move(pane,top) {
    const before = pane.scrollTop;
    pane.scrollTop = top;
    if (before !== pane.scrollTop) ignore.set(pane,pane.scrollTop);
  }

  // Use the current pair of scroll positions as a temporary two-way mapping.
  // Start 1:1 and rejoin the real block map beyond the visible content.
  function anchoredTop(top,axis) {
    const other = 1-axis;
    const start = anchor[axis], dest = anchor[other];
    const delta = top-start;
    if (!delta) return dest;
    const sign = Math.sign(delta);
    const end = sign>0 ? panes.map(limit) : [0,0];
    let distance = Math.abs(end[axis]-start);
    let travel = Math.abs(end[other]-dest);
    const span = Math.max(sourceEl.clientHeight,previewScroll.clientHeight);
    for (const pair of points) {
      const dx = (pair[axis]-start)*sign, dy = (pair[other]-dest)*sign;
      if (dx>=span && dy>=span && dx<distance && dy<travel) {
        distance=dx;
        travel=dy;
      }
    }
    const step = Math.abs(delta);
    if (step>=distance) {
      anchor = null;
      return translate(top,axis);
    }
    const lead = Math.min(span*.25,distance/2,travel/2);
    if (step<=lead) return dest+delta;
    return dest+sign*(lead+(step-lead)*(travel-lead)/(distance-lead));
  }

  function locateCaret() {
    const index = sourceEl.value.slice(0,sourceEl.selectionStart).split('\n').length-1;
    const y = lines[index]?.offsetTop;
    if (y == null) return;
    const h = previewScroll.clientHeight;
    const from = previewScroll.scrollTop;
    const position = translate(y,0);
    const inset = Math.min(32,h*.1);
    const offset = Math.max(inset,Math.min(h*.6,y-sourceEl.scrollTop));
    const visible = position-from>=inset && position-from<=h-inset;
    const to = visible ? from : clamp(position-offset,limit(previewScroll));
    const smooth = animateClick && Math.abs(to-from)>8 &&
      !matchMedia('(prefers-reduced-motion: reduce)').matches;
    animateClick = false;
    const begin = performance.now();
    function frame(now) {
      const t = smooth ? clamp((now-begin)/180,1) : 1;
      move(previewScroll,from+(to-from)*(1-(1-t)**3));
      anchor = panes.map(pane=>pane.scrollTop);
      animation = t<1 ? requestAnimationFrame(frame) : 0;
    }
    frame(begin);
  }

  function sync() {
    if (currentView !== 'both' || !points.length) return;
    if (caret && driver===sourceEl) {
      if (!animation) locateCaret();
      return;
    }
    const axis = driver===sourceEl ? 0 : 1;
    const target = panes[1-axis];
    const top = driver.scrollTop;
    if (anchor && top===anchor[axis]) return move(target,anchor[1-axis]);
    if (top<=0 || top>=limit(driver)) {
      anchor = null;
      move(target,top<=0 ? 0 : limit(target));
      return;
    }
    move(target,anchor ? anchoredTop(top,axis) : translate(top,axis));
  }
  function stopAnimation() {
    cancelAnimationFrame(animation);
    animation = 0;
    animateClick = false;
  }
  function refresh() {
    cancelAnimationFrame(pending);
    pending = requestAnimationFrame(()=>{ measure(); sync(); });
  }
  function takeControl() {
    if (!animation && !animateClick) return;
    stopAnimation();
    caret = false;
  }
  for (const pane of panes) {
    pane.addEventListener('wheel',takeControl,{passive:true});
    pane.addEventListener('pointerdown',takeControl);
    pane.addEventListener('scroll',()=>{
      if (currentView !== 'both') return;
      if (ignore.get(pane) === pane.scrollTop) { ignore.delete(pane); return; }
      ignore.delete(pane);
      stopAnimation();
      driver = pane;
      caret = false;
      sync();
    });
  }
  function locate(event) {
    if (currentView !== 'both') return;
    stopAnimation();
    animateClick = event?.type==='click';
    driver = sourceEl;
    caret = true;
    refresh();
  }
  sourceEl.addEventListener('click',locate);
  sourceEl.addEventListener('keyup',e=>{ if (/^(Arrow|Home|End)/.test(e.key)) locate(); });
  sourceEl.addEventListener('input',()=>{ stopAnimation(); driver = sourceEl; caret = true; });
  const resize = new ResizeObserver(()=>{
    if(currentView!=='both') {
      stopAnimation();
      caret = false;
      anchor = null;
    }
    refresh();
  });
  for (const el of [sourceEl,previewEl,previewScroll]) resize.observe(el);
  document.fonts.ready.then(()=>{ lines = []; refresh(); });
  return {
    refresh() { lines = []; refresh(); },
    reset() {
      stopAnimation();
      panes.forEach(pane=>ignore.delete(pane));
      anchor = null;
      points = [];
      driver = previewScroll;
      caret = false;
    }
  };
}
function youtubeSource(raw) {
  let url;
  try { url = new URL(raw,'https://localhost/'); } catch { return; }
  if (!/^https?:$/.test(url.protocol)) return;
  const host = url.hostname.replace(/^(www|m)\./,'');
  let id;
  if (host === 'youtu.be') id = url.pathname.slice(1);
  if (['youtube.com','youtube-nocookie.com'].includes(host)) {
    id = url.pathname === '/watch' ? url.searchParams.get('v')
      : url.pathname.match(/^\/(?:embed|shorts|live)\/([\w-]+)\/?$/)?.[1];
  }
  if (!id || !/^[\w-]{11}$/.test(id)) return;
  const src = new URL('https://www.'+(host === 'youtube-nocookie.com' ? host : 'youtube.com')+'/embed/'+id);
  src.search = 'autoplay=1&mute=1&playsinline=1&rel=0&enablejsapi=1';
  if (location.protocol === 'https:') src.searchParams.set('origin',location.origin);
  if (url.searchParams.get('loop') === '1') {
    src.searchParams.set('loop','1');
    src.searchParams.set('playlist',id);
  }
  for (const key of ['start','end']) {
    const seconds = url.searchParams.get(key);
    if (/^\d+$/.test(seconds)) src.searchParams.set(key,seconds);
  }
  return {id,src};
}

// Rebuild allowed players from an ID. No attributes from the input iframe
// other than the descriptive title are copied onto the live element.
function embedYouTube(fragment) {
  const seen = new Set();
  for (const node of [...fragment.querySelectorAll('iframe'),...fragment.querySelectorAll('a[href]')]) {
    const isFrame = node.tagName === 'IFRAME';
    const media = youtubeSource(node.getAttribute(isFrame ? 'src' : 'href'));
    if (!media || seen.has(media.id)) {
      if (isFrame) node.remove();
      continue;
    }
    seen.add(media.id);
    const frame = document.createElement('iframe');
    frame.dataset.youtube = media.src.href;
    frame.title = node.title || node.textContent.trim() || 'YouTube 视频';
    frame.allow = 'autoplay; encrypted-media; picture-in-picture; fullscreen';
    frame.allowFullscreen = true;
    frame.referrerPolicy = 'strict-origin-when-cross-origin';
    if (isFrame) node.replaceWith(frame);
    else node.before(frame);
  }
}
