let officeSession = null;
function element(tag,parent,text,cls) {
  const node = document.createElement(tag);
  if (text != null) node.textContent = text;
  if (cls) node.className = cls;
  parent.append(node);
  return node;
}
function tool(parent,label,action) {
  const button = element('button',parent,label,'btn btn-sm');
  button.onclick = action;
  return button;
}
async function chooseDestination(item) {
  const folders = (await store.getAll()).filter(f=>f.isFolder && !within(f.path,item.path));
  const dialog = element('dialog',document.body,null,'move-dialog');
  element('strong',dialog,'移动「'+item.name+'」到');
  const list = element('select',dialog);
  list.size = Math.min(10,Math.max(3,folders.length+1));
  for (const path of ['/',...folders.map(f=>f.path)]) {
    const option = new Option(path==='/' ? '根目录' : path,path);
    option.disabled = path === item.parentPath;
    list.add(option);
  }
  const actions = element('div',dialog,null,'modal-actions');
  tool(actions,'取消',()=>dialog.close());
  tool(actions,'移动',()=>{
    if (!list.value) return;
    dialog.close();
    relocate(item.path,join(list.value,item.name));
  }).classList.add('btn-primary');
  dialog.onclose = ()=>dialog.remove();
  dialog.showModal();
}
async function downloadItem(path) {
  await autoSave();
  const item = await store.get(path);
  if (item && !item.isFolder) downloadBlob(item.content,item.name,'text/plain',item.content instanceof Blob);
}
function closeOffice() {
  if (!officeSession) return;
  officeSession.closeDeck?.();
  officeSession.resize?.disconnect();
  $('officeScroll').onscroll=null;
  clearTimeout(officeSession.timer);
  for (const url of officeSession.urls) URL.revokeObjectURL(url);
  officeSession = null;
  $('office').hidden = true;
  $('officeScroll').replaceChildren();
  $('officeTools').replaceChildren();
  document.body.classList.remove('office-open');
}
function objectUrl(session,blob) {
  const url = URL.createObjectURL(blob);
  if (session !== officeSession) URL.revokeObjectURL(url);
  else session.urls.push(url);
  return url;
}
async function openOffice(item,top) {
  closeOffice();
  const session = officeSession = {path:item.path,urls:[],dirty:false};
  document.body.classList.add('office-open');
  for (const id of ['editorArea','toolbar','emptyState']) $(id).style.display='none';
  $('office').hidden = false;
  $('officeName').textContent = item.path.slice(1);
  const area = $('officeScroll');
  const content = element('div',area,'正在读取…','office-content');
  const tools = $('officeTools');
  const ext = item.name.split('.').pop().toLowerCase();
  try {
    content.replaceChildren();
    if (['docx','pptx'].includes(ext)) {
      session.zip = await JSZip.loadAsync(item.content);
      if (session !== officeSession) return;
      if (ext === 'docx') await readWord(session,content,tools);
      else await readSlides(session,content,tools);
    } else if (['xlsx','xls','csv','tsv','ods'].includes(ext)) {
      const bytes = await item.content.arrayBuffer();
      if (session !== officeSession) return;
      readSheets(bytes,content,tools);
    } else if (['pdf','mp4','webm','mp3','wav','ogg'].includes(ext)) {
      const tag = ext === 'pdf' ? 'iframe' : ['mp4','webm'].includes(ext) ? 'video' : 'audio';
      const media = element(tag,content);
      media.controls = true;
      media.src = objectUrl(session,tag==='iframe'?item.content.slice(0,item.content.size,'application/pdf'):item.content);
    } else if (/^(json|xml|html|css|js|ts|py|log|yaml|yml|sql|ini|rs|java|c|cpp|go|sh)$/.test(ext)) {
      element('pre',content,await item.content.text());
    } else {
      element('h2',content,item.name);
      element('p',content,item.content.size.toLocaleString()+' 字节 · 已保存在此浏览器中，可下载后用本地应用打开。');
      if (ext === 'doc') element('p',content,'旧版 Word 文件请另存为 .docx 后导入编辑。');
    }
    if (session===officeSession) area.scrollTop = top;
  } catch (err) {
    console.warn(err);
    if (session !== officeSession) return;
    session.closeDeck?.();
    tools.replaceChildren();
    content.textContent='无法读取此文件，可能已加密、损坏或包含不支持的内容。仍可下载原文件。';
  }
}

const descendants = (node,tag)=>Array.from(node.getElementsByTagNameNS('*',tag));
const first = (node,tag)=>node.getElementsByTagNameNS('*',tag)[0];
async function xmlPart(zip,path) {
  const xml = new DOMParser().parseFromString(await zip.file(path).async('string'),'application/xml');
  if (first(xml,'parsererror')) throw Error('Invalid XML');
  return xml;
}
async function relationships(zip,path) {
  const dir = path.slice(0,path.lastIndexOf('/')+1);
  const rel = dir+'_rels/'+path.slice(dir.length)+'.rels';
  const paths = new Map();
  if (!zip.file(rel)) return paths;
  for (const node of descendants(await xmlPart(zip,rel),'Relationship')) {
    if (node.getAttribute('TargetMode')==='External') continue;
    paths.set(node.getAttribute('Id'),localPath(decode(node.getAttribute('Target')),path.startsWith('/')?path:'/'+path).slice(1));
  }
  return paths;
}
async function picture(session,blip,rels,container,palette) {
  const svgPath=rels.get(first(blip,'svgBlip')?.getAttribute('r:embed'));
  if (palette && svgPath && session.zip.file(svgPath)) {
    const svg=await xmlPart(session.zip,svgPath);
    for(const gradient of descendants(svg,'linearGradient')) {
      const key=gradient.id.match(/@(Accent[1-6])_0\.00/i)?.[1].toLowerCase();
      if (/^[a-f0-9]{6}$/i.test(palette[key])) {
        for(const stop of descendants(gradient,'stop')) stop.setAttribute('stop-color','#'+palette[key]);
      }
    }
    const blob=new Blob([new XMLSerializer().serializeToString(svg)],{type:'image/svg+xml'});
    element('img',container).src=objectUrl(session,blob);
    return;
  }
  const path = rels.get(blip.getAttribute('r:embed'));
  const file = path && session.zip.file(path);
  if (!file || !/\.(jpe?g|png|gif|webp|bmp|svg)$/i.test(path)) return;
  const img = element('img',container);
  img.alt = path.split('/').pop();
  img.src = objectUrl(session,await file.async('blob'));
}
function readSheets(bytes,content,tools) {
  const book = XLSX.read(bytes,{type:'array',codepage:65001,cellHTML:false});
  const pick = element('select',tools);
  book.SheetNames.forEach(name=>pick.add(new Option(name,name)));
  content.classList.add('sheet');
  function draw() {
    content.replaceChildren();
    const sheet = book.Sheets[pick.value];
    if (!sheet['!ref']) { content.textContent='空工作表'; return; }
    const range = XLSX.utils.decode_range(sheet['!ref']);
    const cols = Math.min(150,range.e.c-range.s.c+1);
    const rows = Math.min(1000,Math.floor(30000/cols),range.e.r-range.s.r+1);
    if (range.s.c+cols<=range.e.c || range.s.r+rows<=range.e.r)
      element('p',content,'预览前 '+rows+' 行、'+cols+' 列，下载文件可查看全部内容。');
    const table = element('table',content);
    const header = element('tr',table);
    element('th',header,'');
    for(let c=0;c<cols;c++) element('th',header,XLSX.utils.encode_col(range.s.c+c));
    for(let r=range.s.r;r<range.s.r+rows;r++) {
      const tr = element('tr',table);
      element('th',tr,r+1);
      for(let c=range.s.c;c<range.s.c+cols;c++) {
        const cell = sheet[XLSX.utils.encode_cell({r,c})];
        element('td',tr,cell?.w ?? cell?.v ?? (cell?.f?'='+cell.f:''));
      }
    }
  }
  pick.onchange = draw;
  draw();
}
// Update only the changed span, leaving other runs and their formatting intact.
function editParagraph(p,value) {
  let nodes = descendants(p,'t').filter(t=>t.namespaceURI===p.namespaceURI);
  const old = nodes.map(t=>t.textContent).join('');
  if (old===value) return;
  if (!nodes.length) {
    const run = p.appendChild(p.ownerDocument.createElementNS(p.namespaceURI,p.prefix+':r'));
    nodes = [run.appendChild(p.ownerDocument.createElementNS(p.namespaceURI,p.prefix+':t'))];
  }
  let start=0, end=old.length, tail=value.length;
  while (start<end && old[start]===value[start]) start++;
  while (end>start && tail>start && old[end-1]===value[tail-1]) { end--; tail--; }
  let offset=0, inserted=false;
  for (const node of nodes) {
    const raw = node.textContent;
    const next = offset+raw.length;
    if (next>=start && offset<=end) {
      const replacement = inserted ? '' : value.slice(start,tail);
      node.textContent = raw.slice(0,Math.max(0,start-offset))+replacement+raw.slice(Math.max(0,end-offset));
      node.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
      inserted = true;
    }
    offset = next;
  }
}

async function saveOffice() {
  const session = officeSession;
  if (!session?.parts) return;
  if (session.saving) return session.saving;
  if (!session.dirty) return;
  session.saving = (async()=>{
    while (session.dirty) {
      session.dirty = false;
      session.status.textContent = '保存中…';
      for (const [path,xml] of session.parts) {
        session.zip.file(path,new XMLSerializer().serializeToString(xml));
      }
      const content = await session.zip.generateAsync({type:'blob',compression:'DEFLATE',
        mimeType:session.mime});
      const item = await store.get(session.path);
      if (session!==officeSession || !item) return;
      await store.put({...item,content,updatedAt:Date.now()});
      session.status.textContent = '已保存';
    }
  })();
  try { await session.saving; }
  catch(e) {
    session.dirty = true;
    session.status.textContent='保存失败';
    showToast('保存失败，请检查存储空间后重试');
    throw e;
  } finally { session.saving = null; }
}
window.addEventListener('beforeunload',e=>{
  if (officeSession?.dirty || officeSession?.saving) {e.preventDefault(); e.returnValue='';}
});
