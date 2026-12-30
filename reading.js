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
  function sync() {
    if (currentView !== 'both' || !points.length) return;
    const fromSource = driver === sourceEl;
    const target = fromSource ? previewScroll : sourceEl;
    const max = driver.scrollHeight - driver.clientHeight;
    let top = driver.scrollTop;
    if (caret && fromSource) {
      const index = sourceEl.value.slice(0,sourceEl.selectionStart).split('\n').length - 1;
      const y = lines[index]?.offsetTop;
      if (y == null) return;
      const offset = Math.min(driver.clientHeight*.55,Math.max(24,y-top));
      top = translate(y,0) - offset;
    } else if (max > 0 && top >= max-1) {
      top = target.scrollHeight;
    } else if (top > 1) {
      top = translate(top,fromSource ? 0 : 1);
    }
    target.scrollTop = Math.max(0,top);
    ignore.set(target,target.scrollTop);
  }
  function refresh() {
    cancelAnimationFrame(pending);
    pending = requestAnimationFrame(()=>{ measure(); sync(); });
  }
  for (const pane of [sourceEl,previewScroll]) {
    pane.addEventListener('scroll',()=>{
      if (currentView !== 'both') return;
      if (ignore.get(pane) === pane.scrollTop) { ignore.delete(pane); return; }
      ignore.delete(pane);
      driver = pane;
      caret = false;
      sync();
    });
  }
  function locate() {
    if (currentView !== 'both') return;
    driver = sourceEl;
    caret = true;
    refresh();
  }
  sourceEl.addEventListener('click',locate);
  sourceEl.addEventListener('keyup',e=>{ if (/^(Arrow|Home|End)/.test(e.key)) locate(); });
  sourceEl.addEventListener('input',()=>{ driver = sourceEl; caret = true; });
  const resize = new ResizeObserver(refresh);
  for (const el of [sourceEl,previewEl,previewScroll]) resize.observe(el);
  document.fonts.ready.then(()=>{ lines = []; refresh(); });
  return {
    refresh() { lines = []; refresh(); },
    reset() { points = []; driver = previewScroll; caret = false; }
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
