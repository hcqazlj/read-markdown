const parentOf = path => path.slice(0,path.lastIndexOf('/')) || '/';
const join = (dir,name) => (dir === '/' ? '' : dir) + '/' + name;
const within = (path,dir) => path === dir || path.startsWith(dir + '/');
const validName = name => name && !/[/\\]|^\.{1,2}$/.test(name);
let selectedDir = '/';
let dragged = null;
const backStack = [], forwardStack = [];

function expandRoot(open) {
  $('fileTree').hidden=!open;
  $('rootDir').setAttribute('aria-expanded',String(open));
  $('rootDir').querySelector('svg').classList.toggle('open',open);
}

function selectDir(dir) {
  selectedDir = dir;
  $('rootDir').classList.toggle('selected',dir === '/');
  expandRoot(true);
  while (dir !== '/') {
    expandedFolders.add(dir);
    dir = parentOf(dir);
  }
}

async function batch(additions, removals = []) {
  const files = await store._tx('readwrite');
  return new Promise((resolve,reject) => {
    files.transaction.oncomplete = resolve;
    files.transaction.onabort = () => reject(files.transaction.error);
    removals.forEach(path => files.delete(path));
    additions.forEach(item => files.add(item));
  });
}

async function relocate(path,to) {
  if (path === to) return;
  if (within(to,path)) return showToast('不能移入自身或子目录');
  await autoSave();
  const items = await store.getAll();
  if (items.some(i => i.path === to)) return showToast('目标位置已有同名项目');
  const moved = items.filter(i => within(i.path,path));
  const mapPath = p => within(p,path) ? to + p.slice(path.length) : p;
  const updated = moved.map(item => {
    const next = mapPath(item.path);
    return {...item,path:next,parentPath:parentOf(next),name:next.split('/').pop()};
  });
  try { await batch(updated,moved.map(i => i.path)); }
  catch { return showToast('移动失败，原文件已保留'); }
  expandedFolders = new Set([...expandedFolders].map(mapPath));
  for (const entry of [...backStack,...forwardStack]) entry.path = mapPath(entry.path);
  selectDir(parentOf(to));
  if (currentFilePath) {
    currentFilePath = mapPath(currentFilePath);
    displayPath();
    if (officeSession) {
      officeSession.path = currentFilePath;
      $('officeName').textContent = currentFilePath.slice(1);
    } else renderPreview();
  }
  await renderFileTree();
  showToast('已移至 ' + to);
}

function dropTarget(el,dir,expand) {
  el.dataset.destination=dir;
  let timer;
  el.ondragenter = ()=>{
    clearTimeout(timer);
    if (expand && !(dragged && within(dir,dragged))) timer = setTimeout(()=>{
      if (el.classList.contains('drop-zone')) expand();
    },550);
  };
  el.ondragover = e => { e.preventDefault(); el.classList.add('drop-zone'); };
  el.ondragleave = e=>{
    if (el.contains(e.relatedTarget)) return;
    clearTimeout(timer);
    el.classList.remove('drop-zone');
  };
  el.ondrop = e => {
    clearTimeout(timer);
    e.preventDefault();
    e.stopPropagation();
    el.classList.remove('drop-zone');
    if (dragged) {
      const path = dragged;
      dragged = null;
      relocate(path,join(dir,path.split('/').pop()));
    }
    else importDrop(e.dataTransfer,dir);
  };
}

async function collect(entry,files) {
  if (entry.isFile) {
    const file = await new Promise((ok,fail) => entry.file(ok,fail));
    files.push([entry.fullPath.slice(1),file]);
    return;
  }
  files.push([entry.fullPath.slice(1),null]);
  const reader = entry.createReader();
  while (true) {
    const chunk = await new Promise((ok,fail) => reader.readEntries(ok,fail));
    if (!chunk.length) break;
    for (const child of chunk) await collect(child,files);
  }
}

async function importDrop(data,dir) {
  const entries = [...data.items].map(i => i.webkitGetAsEntry?.()).filter(Boolean);
  if (!entries.length) return importFiles([...data.files].map(f => [f.name,f]),dir);
  const files = [];
  try { for (const entry of entries) await collect(entry,files); }
  catch { return showToast('无法读取目录，请用文件夹按钮导入'); }
  return importFiles(files,dir);
}

async function importFiles(files,dir) {
  const pending = new Map(), docs = [];
  const existing = new Map((await store.getAll()).map(i => [i.path,i]));
  const now = Date.now();
  try {
    for (const [relative,file] of files) {
      const image = /\.(png|jpe?g|gif|webp|svg|avif|bmp)$/i.test(relative);
      const text = /\.(md|markdown|txt)$/i.test(relative);
      let path = dir;
      const parts = relative.split('/');
      if (!parts.every(validName)) return showToast('无效路径 ' + relative);
      for (const [index,name] of parts.entries()) {
        const parentPath = path;
        path = join(path,name);
        const isFolder = !file || index < parts.length - 1;
        const old = existing.get(path) || pending.get(path);
        if (old && isFolder && old.isFolder) continue;
        if (old) return showToast('已取消导入，存在同名项目 ' + path);
        const content = isFolder ? '' : text ? await file.text() : file;
        pending.set(path,{name,path,parentPath,isFolder,content,image:!isFolder && image,createdAt:now,updatedAt:now});
        if (!isFolder && !image) docs.push(path);
      }
    }
    if (!pending.size) return showToast('没有可导入的文件');
    await batch([...pending.values()]);
  } catch { return showToast('导入失败，请检查文件权限及浏览器存储空间'); }
  selectDir(dir);
  if (docs.length) await openFile(docs.find(p => /\/readme\.md$/i.test(p)) || docs[0]);
  else { await renderFileTree(); if (currentFilePath) renderPreview(); }
  showToast('已导入 ' + [...pending.values()].filter(i => !i.isFolder).length + ' 个文件');
}

function setupImports() {
  for (const input of [fileInput,$('folderInput')]) input.onchange = () => {
    importFiles([...input.files].map(f => [f.webkitRelativePath || f.name,f]),selectedDir);
    input.value = '';
  };
  selectDir('/');
  $('rootDir').onclick=()=>{
    const open=$('fileTree').hidden;
    selectDir('/');
    expandRoot(open);
    document.querySelectorAll('#fileTree .selected').forEach(el=>el.classList.remove('selected'));
  };
  dropTarget($('rootDir'),'/',()=>expandRoot(true));
  $('fileTree').addEventListener('drop',e=>{
    if (dragged && e.target === $('fileTree')) {
      e.preventDefault();
      const path = dragged;
      dragged = null;
      relocate(path,join('/',path.split('/').pop()));
    }
  });
  const hint=document.createElement('div');
  hint.id='dropHint';
  document.body.append(hint);
  const clear=()=>{
    hint.hidden=true;
    document.querySelectorAll('.drop-zone').forEach(row=>row.classList.remove('drop-zone'));
  };
  clear();
  document.addEventListener('dragover',e=>{
    e.preventDefault();
    if (!dragged && !e.dataTransfer.types.includes('Files')) return;
    const target=e.target.closest('[data-destination]');
    if (dragged && !target && e.target!==$('fileTree')) return clear();
    const dir=target?.dataset.destination||'/';
    $('rootDir').classList.toggle('drop-zone',dir==='/');
    hint.textContent=(dragged?'移动到 ':'导入到 ')+(dir==='/'?'根目录':dir);
    hint.hidden=false;
  });
  document.addEventListener('dragleave',e=>{if (!e.relatedTarget) clear();});
  document.addEventListener('drop',clear,true);
  document.addEventListener('dragend',clear);
  document.addEventListener('drop',e => {
    e.preventDefault();
    if (!dragged && e.dataTransfer.files.length) importDrop(e.dataTransfer,'/');
  });
}
function localPath(raw,base) {
  if (!raw) return base;
  const parts = raw.startsWith('/') ? [] : base.split('/').slice(1,-1);
  for (const part of raw.split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') parts.pop();
    else parts.push(part);
  }
  return '/' + parts.join('/');
}
function decode(value) {
  try { return decodeURIComponent(value); } catch { return value; }
}
function displayPath() {
  $('filenameBadge').textContent = $('readingPath').textContent = currentFilePath.slice(1);
  $('readingPath').title = currentFilePath;
  localStorage.setItem('md-last-file',currentFilePath);
}
function position() { return {path:currentFilePath,top:officeSession ? $('officeScroll').scrollTop : previewScroll.scrollTop}; }
function updateNav() {
  $('prevDoc').disabled = !backStack.length;
  $('nextDoc').disabled = !forwardStack.length;
}
async function travel(from,to) {
  while (from.length) {
    const state = from.pop();
    if (!await store.get(state.path)) continue;
    to.push(position());
    await openFile(state.path,'',false,state.top);
    break;
  }
  updateNav();
}
const slug = s => s.trim().toLowerCase().replace(/[^\p{L}\p{M}\p{N}_\s-]/gu,'').replace(/\s/g,'-');
const smallScreen = matchMedia('(max-width:768px)');
let tocEntries = [], activeEntry, tocFrame, tocPath, tocSelection;
function toggleToc(open = $('toc').hidden) {
  $('toc').hidden = !open;
  $('tocToggle').setAttribute('aria-expanded',String(open));
  scheduleTocUpdate();
}
smallScreen.addEventListener('change',()=>toggleToc(!smallScreen.matches && tocEntries.length > 0));

function scheduleTocUpdate() {
  if (tocFrame) return;
  tocFrame = requestAnimationFrame(()=>{
    tocFrame = null;
    if (currentView !== 'preview' || $('toc').hidden || !tocEntries.length) return;
    const top = previewScroll.getBoundingClientRect().top + 48;
    const atEnd = previewScroll.scrollTop > 0 &&
      previewScroll.scrollHeight - previewScroll.clientHeight - previewScroll.scrollTop < 2;
    let selected;
    for (const entry of tocEntries) {
      const rect = entry.heading.getBoundingClientRect();
      if (!rect.height) continue;
      if (!selected || atEnd || rect.top <= top) selected = entry.button;
      if (!atEnd && rect.top > top) break;
    }
    if (tocSelection?.top === previewScroll.scrollTop) selected = tocSelection.button;
    else tocSelection = null;
    if (!selected || selected === activeEntry) return;
    activeEntry?.removeAttribute('aria-current');
    selected.setAttribute('aria-current','location');
    activeEntry = selected;
    selected.scrollIntoView({block:'nearest'});
  });
}

function outline() {
  const list = $('outline');
  list.replaceChildren(new Option('章节目录',''));
  const ids = new Set();
  tocEntries = [];
  tocSelection = null;
  $('tocList').replaceChildren();
  for (const h of previewEl.querySelectorAll('h1,h2,h3,h4,h5,h6')) {
    const label = h.textContent.trim();
    const base = h.id || slug(label) || 'section';
    let id = base, n = 0;
    while (ids.has(id)) id = base + '-' + ++n;
    ids.add(id);
    h.id = id;
    const button = document.createElement('button');
    button.textContent = label || id;
    button.title = label;
    button.onclick = ()=>{
      if (smallScreen.matches) toggleToc(false);
      jump(id);
      tocSelection = {button,top:previewScroll.scrollTop};
      scheduleTocUpdate();
    };
    tocEntries.push({button,heading:h,level:+h.tagName[1]});
    list.add(new Option('　'.repeat(+h.tagName[1]-1)+label,id));
  }
  list.hidden = !ids.size;
  const rootLevel = tocEntries.reduce((min,e)=>Math.min(min,e.level),6);
  for (const entry of tocEntries) {
    entry.button.style.paddingLeft = (12 + 14*(entry.level-rootLevel))+'px';
    $('tocList').append(entry.button);
  }
  $('tocToggle').hidden = !ids.size;
  const changed = tocPath !== currentFilePath;
  tocPath = ids.size ? currentFilePath : null;
  toggleToc(!!ids.size && (changed ? !smallScreen.matches : !$('toc').hidden));
}
function jump(anchor,record=true) {
  const targets = [...previewEl.querySelectorAll('[id],a[name]')];
  const target = targets.find(h => h.id === anchor || h.name === anchor)
    || targets.find(h => h.id === slug(anchor) || h.textContent.trim() === anchor);
  if (!target) return showToast('未找到章节 ' + anchor);
  if (record) { backStack.push(position()); forwardStack.length = 0; updateNav(); }
  if (target.closest('.heading-collapsed')) {
    previewEl.querySelectorAll('.heading-collapsed,.heading-toggle.collapsed').forEach(el => el.classList.remove('heading-collapsed','collapsed'));
  }
  target.scrollIntoView({block:'start'});
  target.animate([{backgroundColor:'rgba(99,102,241,.23)'},{backgroundColor:'transparent'}],1100);
}

async function followLink(e) {
  const a = e.target.closest('a[href]');
  if (!a) return;
  const href = a.getAttribute('href');
  if (/^(https?:|\/\/|mailto:|tel:)/i.test(href)) { a.target='_blank'; a.rel='noopener noreferrer'; return; }
  e.preventDefault();
  const [raw,...hash] = href.split('#');
  const anchor = decode(hash.join('#'));
  const path = localPath(decode(raw.split('?')[0]).replaceAll('\\','/'),currentFilePath);
  if (path === currentFilePath && anchor) return jump(anchor);
  let item = await store.get(path);
  if (item?.isFolder || path === '/') {
    const children = await store.getChildren(path);
    item = children.find(i => /^(readme|index)\.md$/i.test(i.name));
  } else if (!item) item = await store.get(path+'.md');
  if (!item || item.isFolder) return showToast('未找到文件 ' + path);
  await openFile(item.path,anchor);
}

let previousView;
async function toggleReading() {
  if (document.body.classList.contains('reading')) {
    document.body.classList.remove('reading');
    $('fullBtn').textContent = '全屏';
    setView(previousView);
    if (document.fullscreenElement) await document.exitFullscreen();
  } else {
    previousView = currentView;
    setView('preview');
    document.body.classList.add('reading');
    $('fullBtn').textContent = '退出全屏';
    try { await document.documentElement.requestFullscreen(); } catch { /* Continue in page. */ }
  }
}
document.addEventListener('fullscreenchange',() => {
  if (!document.fullscreenElement && document.body.classList.contains('reading')) toggleReading();
});
document.addEventListener('keydown',e => {
  if (e.key === 'Escape' && !document.querySelector('dialog[open]') && document.body.classList.contains('reading')) toggleReading();
});
