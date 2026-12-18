// This module is inlined inside ui.html's closure by server.py.
const $ = id => document.getElementById(id);
const icons = {
  search:'M20 20l-5-5M17 10a7 7 0 1 1-14 0 7 7 0 0 1 14 0',
  more:'M5 12h.2m6.7 0h.2m6.7 0h.2', down:'M6 9l6 6 6-6',
  left:'M15 6l-6 6 6 6',right:'M9 6l6 6-6 6', minus:'M5 12h14',plus:'M5 12h14M12 5v14',
  box:'M9 4h6m5 0v5m0 6v5m-5 0H9m-5 0v-5m0-6V4M4 4h1m14 0h1m0 16h-1M5 20H4',
  external:'M10 5H5a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-5M13 3h8v8M21 3L10 14',
  folder:'M3 19V5h7l2 3h9v11z',refresh:'M20 10a8 8 0 1 0-1 7M20 4v6h-6',
  sun:'M16 12a4 4 0 1 1-8 0 4 4 0 1 1 8 0M12 2v2m0 16v2M2 12h2m16 0h2M5 5l1 1m12 12 1 1M5 19l1-1M18 6l1-1',
  comment:'M20 15a3 3 0 0 1-3 3h-6l-6 3v-4a3 3 0 0 1-2-3V7a3 3 0 0 1 3-3h11a3 3 0 0 1 3 3zM8 11h7m-3.5-3.5v7',
  list:'M8 6h12M8 12h12M8 18h12M3 6h.5M3 12h.5M3 18h.5',x:'M6 6l12 12M6 18L18 6',
  copy:'M9 8h11v13H9zM15 5V3H4v13h2', edit:'M4 16L16 4l4 4L8 20H4zM14 6l4 4',
  delete:'M3 6h18M9 6V3h6v3M6 6l1 15h10l1-15M10 10v7M14 10v7'
};
function icon(name) {
  return '<svg viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round" stroke-width="'+(name==='more'?3:1.7)+'"><path d="'+icons[name]+'"/></svg>';
}
document.querySelectorAll('[data-icon]').forEach(el=>{
  el.insertAdjacentHTML('afterbegin',icon(el.dataset.icon));
  if (el.title && !el.textContent.trim()) el.setAttribute('aria-label',el.title);
});
const conv = window.sidecar?.conversationId || params.get('conversationId');
const directChat = params.get('fromChat') === '1';
if (directChat) $('galleryBtn').hidden=false;
let lastEditState;
function reportEdits(dirty = !!pending || busy || totalDirtyCount() > 0){
  if (window.parent === window || (!directChat && params.has('file')) || dirty === lastEditState) return;
  lastEditState=dirty;
  window.parent.postMessage({type:'office-preview-edit-state',dirty},'*');
}
window.addEventListener('pagehide',()=>reportEdits(false));
window.addEventListener('message',event=>{
  if(event.source===window.parent && event.data?.type==='office-preview-keep-editing' && lastEditState)
    showToast('已保留当前编辑。暂存标注或保存文档后可切换文件');
});
let scope = conv ? 'conversation:'+conv : 'file:'+fileParam;
let loadId=0;
const fileKey = path => /^[a-z]:[\\/]/i.test(path) ? path.replaceAll('\\','/').toLowerCase() : path;
const onFile = n => !!payload && fileKey(n.file) === fileKey(payload.filePath);
const stale = n => onFile(n) && (diskOutdated || n.version !== payload.mtimeNs);
const isOffice = () => ['docx','pptx'].includes(payload.kind);
const isVisual = () => payload?.kind === 'image' || paper;
const clamp = (n,low,high) => Math.min(high,Math.max(n,low));
const noteText = $('noteText');
let state = {revision:'',notes:[]}, pending = null, deleted = null, busy = false, syncId = 0;
let paper = false, layout = null, page = 1, zoom = null, scale = 1, drawing = true;
let viewId = 0, photo = '', imageSize = null, blocks = [], picked = null;
let activeKey = '', targetPage = null;
const api = async (path, extra={}, binary=false) => {
  const res = await fetch(path,{headers:apiHeaders(), ...extra});
  if (!res.ok) {
    const error = new Error((await res.json().catch(()=>({}))).error || 'HTTP '+res.status);
    error.status = res.status;
    throw error;
  }
  return binary ? res.blob() : res.json();
};
const query = (path, values) => path+'?'+new URLSearchParams(values);
async function showChatHealth(el) {
  try {
    const status=await api('/api/chat-status');
    el.hidden=status.state==='off';
    if(el.hidden) return;
    const healthy=['ready','restored'].includes(status.state);
    el.className='chat-health'+(healthy?'':' attention');
    el.textContent=status.message+(status.state==='ready'?' · 自动检查已开启':'');
    el.title=[status.antigravity && 'Antigravity '+status.antigravity,
      status.prism && 'Prism '+status.prism,
      status.checkedAt && '最近检查 '+new Date(status.checkedAt).toLocaleString(),
      status.lastRestoredAt && '最近恢复 '+new Date(status.lastRestoredAt).toLocaleString()
    ].filter(Boolean).join('\n');
  } catch { el.hidden=true; }
}
$('moreMenu').addEventListener('toggle',e=>{
  if(e.newState==='open') showChatHealth($('chatHealth'));
});
setInterval(()=>{
  if(document.hidden) return;
  const visible=document.querySelector('.gallery .chat-health:not([hidden]), #moreMenu:popover-open .chat-health:not([hidden])');
  if(visible) showChatHealth(visible);
},15000);
const versioned = () => ({file:fileParam,version:payload.mtimeNs});
const fileUri = path => {
  const parts = path.replaceAll('\\','/').split('/');
  if (/^[a-z]:$/i.test(parts[0])) return 'file:///'+parts.shift()+'/'+parts.map(encodeURIComponent).join('/');
  return 'file://'+parts.map(encodeURIComponent).join('/');
};
function refreshFile() {
  if (pending || totalDirtyCount()) return showToast('请先暂存标注，保存或放弃文档修改',true);
  loadFile();
}
async function showGallery(){
  if(busy || pending || totalDirtyCount()) return showToast('请先暂存标注，保存或放弃文档修改',true);
  const id=++loadId;
  invalidateLayout();
  if(photo) URL.revokeObjectURL(photo);
  photo=fileParam='';
  payload=origData=null;
  syncId++;
  paper=false;
  currentMaxRows=2000;
  closeTray();
  closeInspector();
  hideSearch();
  diskBanner.classList.remove('show');
  sheetBar.style.display='none';
  mainArea.classList.remove('visual');
  for(const key of ['readModes','reviewBar','canvasTools','selectionNote','extBadge','galleryBtn','findBtn','moreBtn']) $(key).hidden=true;
  if(conv) {
    $('reviewBar').hidden=false;
    $('newNote').hidden=true;
    $('hint').textContent='本次会话的标注可一起核对';
    syncNotes();
  }
  fileTitle.textContent='预览与标注';
  fileTitle.title='';
  mainArea.innerHTML='<div class="gallery"><div class="openPath"><input id="localFile" placeholder="粘贴图片或文档的本地路径" aria-label="本地文件路径"><button class="strong" id="openPathBtn">打开</button></div><header><strong>本次会话</strong><button class="icon" id="reloadGallery" title="刷新">'+icon('refresh')+'</button></header><div id="galleryGrid"></div></div>';
  $('openPathBtn').onclick=()=>{
    const path=$('localFile').value.trim().replace(/^"|"$/g,'');
    if(path) loadFile(path);
  };
  $('localFile').onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();$('openPathBtn').click();}};
  $('reloadGallery').onclick=showGallery;
  const health=document.createElement('small');
  health.hidden=true;
  $('galleryGrid').after(health);
  showChatHealth(health);
  try{
    const {files}=await api(query('/api/conversation-files',{conversation:conv||''}));
    if(loadId!==id) return;
    const grid=$('galleryGrid');
    if(!files.length) grid.innerHTML='<small>这里会列出当前会话的图片和文档。也可以在文件菜单中复制路径，粘贴到上方打开。</small>';
    for(const entry of files){
      const tile=document.createElement('button');
      tile.className='tile';
      tile.title=entry.name;
      tile.onclick=()=>loadFile(entry.file);
      if(entry.type==='image'){
        const img=new Image();
        img.loading='lazy';
        img.alt=entry.ext.toUpperCase();
        img.src=query('/api/image',{file:entry.file,version:entry.version,thumbnail:1,token:tokenParam});
        tile.append(img);
      }else{
        const badge=document.createElement('b');
        badge.textContent=entry.ext.toUpperCase();
        tile.append(badge);
      }
      const name=document.createElement('span');
      name.textContent=entry.name;
      const stamp=document.createElement('small');
      stamp.textContent=entry.label+' · '+new Date(Number(entry.version)/1e6).toLocaleDateString();
      tile.append(name,stamp);
      grid.append(tile);
    }
  }catch(e){if(id===loadId)showToast(e.message,true);}
}
$('galleryBtn').onclick=showGallery;
$('moreMenu').onclick = e => { if (e.target.closest('button')) $('moreMenu').hidePopover(); };
function invalidateLayout(){
  layout = null;
  imageSize = null;
  viewId++;
}
function prepareView(){
  viewId++;
  if (photo) URL.revokeObjectURL(photo);
  photo = '';
  blocks = [];
  picked = null;
  activeKey = '';
  $('selectionNote').hidden = true;
  $('reviewBar').hidden = false;
  $('newNote').hidden=false;
  sheetTabs.style.cssText='';
  $('moreBtn').hidden=false;
  $('readModes').hidden = !isOffice();
  $('flowBtn').setAttribute('aria-pressed',String(!paper));
  $('paperBtn').setAttribute('aria-pressed',String(paper));
  $('findBtn').hidden = payload.kind==='image';
  $('canvasTools').hidden = !isVisual() && payload.kind!=='pptx';
  $('zoomTools').hidden = $('markMode').hidden = !isVisual();
  $('pager').hidden = payload.kind === 'image';
  if (isVisual()) {
    closeInspector();
    sheetBar.style.display = 'none';
    toggleRichBtn.style.display = 'none';
    if (payload.kind==='image') extBadge.className='ext-badge image';
  }
  mainArea.classList.toggle('visual',isVisual());
  updatePager();
  updateHint();
  paintList();
}
function updateHint(){
  if(!payload) return;
  $('hint').textContent = isVisual() ? (drawing?'单击打点 · 拖动框选':'拖动平移 · Ctrl+滚轮缩放') :
    (activeKey ? '已定位 · 可添加标注' : '选中文字可标注');
}
function decorateContent() {
  if (payload.kind==='pptx') {
    sheetBar.style.display = 'none';
    const thumb=mainArea.querySelector('.ppt-thumb.active');
    if (thumb) thumb.parentElement.scrollTop=Math.max(0,thumb.offsetTop-40);
  }
  if (payload.kind==='docx') {
    const outline=payload.outline || [];
    if (outline.length) {
      const select=document.createElement('select');
      select.id='outlineJump';
      select.setAttribute('aria-label','跳转到章节');
      select.add(new Option('目录  ·  '+outline.length+' 节',''));
      outline.forEach(o=>select.add(new Option('　'.repeat(o.level-1)+o.text,String(o.paraIdx))));
      select.onchange=()=>{
        if(!select.value) return;
        const idx=select.value;
        clearSearch();
        mainArea.querySelector('.doc-editable-block[data-pidx="'+idx+'"]')?.scrollIntoView({block:'start'});
      };
      sheetTabs.replaceChildren(select);
      sheetTabs.style.cssText='min-width:0;flex:1';
      filterStat.textContent=payload.paraCount+' 段 · '+payload.tableCount+' 表';
    }
  }
  if(['markdown','text'].includes(payload.kind)) {
    filterStat.textContent=(payload.content||'').split('\n').length+' 行';
    mainArea.querySelectorAll('.md-preview > *').forEach((el,i)=>el.dataset.block=i);
  }
  markAnchors();
}
function updatePager(){
  const total=paper ? layout?.pages.length : payload.slideCount;
  const current=paper ? page : currentSlideIdx+1;
  $('pageNo').value=current;
  $('pages').textContent='/ '+(total||'…');
  $('prevPage').disabled=!total || current<=1;
  $('nextPage').disabled=!total || current>=total;
}
function goPage(n) {
  const total=paper ? layout?.pages.length : payload.slideCount;
  if(!total || !Number.isInteger(n)) return updatePager();
  n=clamp(n,1,total);
  if (paper) page=n;
  if (payload.kind==='pptx') currentSlideIdx=n-1;
  closeInspector();
  renderAll();
}
$('prevPage').onclick=()=>goPage((paper?page:currentSlideIdx+1)-1);
$('nextPage').onclick=()=>goPage((paper?page:currentSlideIdx+1)+1);
$('pageNo').onchange=e=>goPage(Number(e.target.value));
$('pageNo').onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing)e.target.blur();};
$('paperBtn').onclick=()=>{
  if (paper) return;
  if (totalDirtyCount() || diskOutdated) return showToast('请先保存修改或刷新文档，原貌取自磁盘文件',true);
  paper=true;
  if(payload.kind==='pptx') page=currentSlideIdx+1;
  zoom=null;
  hideSearch();
  renderAll();
};
$('flowBtn').onclick=()=>{
  if(!paper) return;
  paper=false;
  renderAll();
};
function sizeSheet(anchor) {
  const sheet=$('sheet');
  if(!sheet || !imageSize) return;
  const old=sheet.getBoundingClientRect();
  const {width,height}=imageSize;
  const ratio=(mainArea.clientWidth-30)/width;
  const fit=Math.min(ratio,(mainArea.clientHeight-30)/height,paper?Infinity:1);
  scale=zoom==='width'?ratio:zoom || (payload.kind==='docx'?ratio:fit);
  scale=Math.max(0.001, scale);
  sheet.style.width=width*scale+'px';
  sheet.style.height=height*scale+'px';
  $('zoomText').textContent=zoom==='width'?'适宽':zoom===null?(payload.kind==='docx'?'适宽':'适应'):Math.round(scale*100)+'%';
  if (anchor && old.width) {
    const r=sheet.getBoundingClientRect();
    mainArea.scrollLeft+=r.left+(anchor.x-old.left)*r.width/old.width-anchor.x;
    mainArea.scrollTop+=r.top+(anchor.y-old.top)*r.height/old.height-anchor.y;
  }
}
new ResizeObserver(()=>sizeSheet()).observe(mainArea);
function magnify(factor, anchor){
  const r=mainArea.getBoundingClientRect();
  const minimum=Math.min(.05,Math.max(.001,80/(imageSize?.width||100)));
  zoom=clamp(scale*factor,minimum,Math.max(5,scale));
  sizeSheet(anchor || {x:r.left+r.width/2,y:r.top+r.height/2});
}
$('zoomIn').onclick=()=>magnify(1.25);
$('zoomOut').onclick=()=>magnify(.8);
$('zoomText').onclick=()=>{
  zoom=zoom===null ? (payload.kind==='docx'?1:'width') : zoom==='width'?1:null;
  sizeSheet();
};
mainArea.addEventListener('wheel',e=>{
  if(isVisual() && (e.ctrlKey||e.metaKey)) {
    e.preventDefault();
    magnify(e.deltaY<0?1.12:1/1.12,e);
  }
},{passive:false});
$('markMode').onclick=()=>{
  drawing=!drawing;
  $('markMode').innerHTML=icon(drawing?'box':'plus')+(drawing?'框选':'平移');
  $('markMode').setAttribute('aria-pressed',String(drawing));
  $('sheet')?.classList.toggle('pan',!drawing);
  updateHint();
};
async function renderVisual() {
  const id=viewId;
  mainArea.innerHTML='<div class="empty-state">'+(paper?'正在加载本机 Office 原貌…<small>首次转换可能需要几十秒，可随时切回内容</small>':'正在打开图片…')+'</div>';
  try{
    if (paper && !layout) {
      const loaded=await api(query('/api/layout',versioned()));
      if (id!==viewId) return;
      if (payload.kind==='pptx' && loaded.pages.length!==payload.slideCount) throw new Error('原貌页数与幻灯片不一致，请切换到内容视图');
      layout=loaded;
      page=clamp(page,1,layout.pages.length);
      updatePager();
    }
    const path=paper?query('/api/layout',{...versioned(),page,width:2000}):query('/api/image',versioned());
    const [blob,meta]=await Promise.all([api(path,{},true),paper?api(query('/api/layout',{...versioned(),page,width:0})):null]);
    if (id!==viewId) return;
    const img=new Image();
    img.alt=payload.fileName;
    img.draggable=false;
    photo=URL.createObjectURL(blob);
    img.src=photo;
    await img.decode();
    if(id!==viewId) return;
    imageSize=paper?layout.pages[page-1]:{width:img.naturalWidth,height:img.naturalHeight};
    blocks=meta?.lines||[];
    const sheet=document.createElement('div');
    sheet.id='sheet';
    sheet.className=(paper?'':'image')+(drawing?'':' pan');
    sheet.append(img);
    mainArea.replaceChildren(sheet);
    mainArea.scrollTo(0,0);
    sizeSheet();
    wireSheet(sheet);
    markAnchors();
    paintList();
    if (targetPage) {
      const pin=$(targetPage);
      if (pin) {pin.scrollIntoView({block:'center',inline:'center'});pin.classList.add('current');}
      targetPage=null;
    }
  } catch(e){
    if(id===viewId) mainArea.innerHTML='<div class="empty-state">'+escapeHtml(e.message)+'<button class="tool" id="retryView">重试</button></div>';
    if(id===viewId) $('retryView').onclick=renderAll;
  }
}
function regionNode(box,num) {
  const node=document.createElement('button');
  node.className='region'+(box.w?'':' point');
  Object.assign(node.style,{left:box.x*100+'%',top:box.y*100+'%',width:box.w*100+'%',height:box.h*100+'%'});
  node.append(document.createElement('span'));
  node.firstChild.textContent=num;
  return node;
}
function wireSheet(sheet) {
  let drag=null, ghost=null;
  const at=e=>{
    const r=sheet.getBoundingClientRect();
    return {x:clamp((e.clientX-r.left)/r.width,0,1),y:clamp((e.clientY-r.top)/r.height,0,1)};
  };
  const bounds=e=>{
    const end=at(e);
    return {x:Math.min(end.x,drag.x),y:Math.min(end.y,drag.y),w:Math.abs(end.x-drag.x),h:Math.abs(end.y-drag.y)};
  };
  sheet.onpointerdown=e=>{
    if(e.button || !e.isPrimary || e.target.closest('.region')) return;
    if(drawing && pending) return showToast('请先暂存当前标注');
    sheet.setPointerCapture(e.pointerId);
    drag={...at(e),left:mainArea.scrollLeft,top:mainArea.scrollTop,sx:e.clientX,sy:e.clientY};
  };
  sheet.onpointermove=e=>{
    if(!drag) return;
    if(!drawing) return mainArea.scrollTo(drag.left+drag.sx-e.clientX,drag.top+drag.sy-e.clientY);
    ghost?.remove();
    ghost=regionNode(bounds(e),'+');
    ghost.classList.add('draft');
    sheet.append(ghost);
  };
  sheet.onpointercancel=()=>{ghost?.remove();drag=null;};
  sheet.onpointerup=e=>{
    if(!drag) return;
    const box=bounds(e);
    if(Math.abs(e.clientX-drag.sx)<5 || Math.abs(e.clientY-drag.sy)<5) Object.assign(box,{x:drag.x,y:drag.y,w:0,h:0});
    sheet.onpointercancel();
    if(!drawing) return;
    const quote=blocks.filter(([x,y,w,h])=>x<=box.x+box.w&&x+w>=box.x&&y<=box.y+box.h&&y+h>=box.y)
      .map(b=>b[4]).join(' ').slice(0,500);
    const pct=n=>Number((n*100).toFixed(1))+'%';
    const where='左上起 ('+pct(box.x)+', '+pct(box.y)+')'+(box.w?' 至 ('+pct(box.x+box.w)+', '+pct(box.y+box.h)+')':'');
    beginNote({box,page:paper?page:1,label:(paper?'第 '+page+' 页':'图片')+' · '+where,quote,visual:true});
  };
}

// Content anchors and selection. Dragging a selection must not open the editor.
const contentSelector='.doc-editable-block,td[data-bidx],.ppt-shape-box[data-iidx],td[data-iidx],#pptNotesBox,td[data-uidx],.doc-img-wrap img,.md-preview > *';
function anchorFor(el) {
  const base={key:'',label:'全文',quote:''};
  if (!el) return base;
  const d=el.dataset;
  const rc=d.r==null?'':' · '+(+d.r+1)+' 行 '+(+d.c+1)+' 列';
  if(payload.kind==='docx'){
    const b=payload.blocks[d.bidx];
    if (!b) {
      const i=[...mainArea.querySelectorAll('.doc-img-wrap img')].indexOf(el)+1;
      return {key:'img'+i,label:'文中图片 '+i};
    }
    return {key:'w'+d.bidx+rc,label:b.type==='paragraph'?'第 '+(b.paraIdx+1)+' 段':'表 '+(b.tableIdx+1)+rc};
  }
  if (payload.kind==='pptx') {
    const slide=payload.slides[currentSlideIdx];
    const name=el.id==='pptNotesBox'?'演讲者备注':slide?.items[d.iidx]?.name||el.alt||'本页';
    return {key:'p'+currentSlideIdx+'-'+(d.iidx??name)+rc,label:'第 '+(currentSlideIdx+1)+' 页 · '+name+rc,slide:currentSlideIdx};
  }
  if(payload.kind==='spreadsheet'){
    const sheet=payload.sheets[currentSheetIdx];
    const cell=sheet.colLetters[d.c]+(+d.uidx+1);
    return {key:'s'+currentSheetIdx+'-'+cell,label:sheet.name+' · '+cell,sheet:currentSheetIdx};
  }
  const idx=d.block??[...el.parentElement.children].indexOf(el);
  return {key:'m'+idx,label:'正文第 '+(idx+1)+' 块'};
}
function contextOf(el, text=''){
  const result=anchorFor(el);
  result.quote=(text || el?.innerText || el?.alt || '').trim().slice(0,1000);
  if(!el && payload.kind==='pptx') Object.assign(result,{label:'第 '+(currentSlideIdx+1)+' 页',slide:currentSlideIdx});
  if(!el && isVisual()) Object.assign(result,{page:paper?page:1,visual:true,label:paper?'第 '+page+' 页':'整张图片'});
  return result;
}
// Keep percentages in the tooltip and handoff. Use plain locations in the list.
function displayLabel(n){
  if(!n.box) return n.label;
  const {x,y,w,h}=n.box;
  const row=clamp(Math.floor((y+h/2)*3),0,2);
  const col=clamp(Math.floor((x+w/2)*3),0,2);
  const location=['左上','上方','右上','左侧','中央','右侧','左下','下方','右下'][row*3+col];
  return n.label.split(' · ')[0]+' · '+location+(w?'区域':'标记点');
}
function markAnchors(){
  if(!payload) return;
  mainArea.querySelectorAll('.region:not(.draft),.region.saved-draft').forEach(el=>el.remove());
  mainArea.querySelectorAll('[data-count]').forEach(el=>delete el.dataset.count);
  const anchors=new Map();
  const sheet=$('sheet');
  const notes=pending?[...state.notes.filter(n=>n.id!==pending.id),pending]:state.notes;
  notes.forEach((n,i)=>{
    if(!onFile(n)||stale(n)) return;
    if(!n.visual && n.key) anchors.set(n.key,(anchors.get(n.key)||0)+1);
    if(!n.box || !sheet || n.page!==(paper?page:1)) return;
    const node=regionNode(n.box,n===pending?'+':i+1);
    if(n===pending) node.classList.add('draft','saved-draft');
    node.id='pin-'+n.id;
    node.title=n.text||n.label;
    node.onclick=()=>n.placed?openTray():beginNote(n);
    sheet.append(node);
  });
  if(anchors.size) mainArea.querySelectorAll(contentSelector).forEach(el=>{
    const count=anchors.get(anchorFor(el).key);
    if(count) el.dataset.count=count;
  });
}
function selection(){
  const editor=$('fullTextEditor');
  if(editor && document.activeElement===editor && editor.selectionStart!==editor.selectionEnd){
    const line=editor.value.slice(0,editor.selectionStart).split('\n').length;
    return {label:'第 '+line+' 行',start:editor.selectionStart,end:editor.selectionEnd,quote:editor.value.slice(editor.selectionStart,editor.selectionEnd).slice(0,1000)};
  }
  const sel=window.getSelection();
  if(!sel?.rangeCount||sel.isCollapsed||!sel.toString().trim()) return null;
  const range=sel.getRangeAt(0);
  if(!mainArea.contains(range.commonAncestorContainer)) return null;
  const start=range.startContainer;
  return contextOf((start.nodeType===1?start:start.parentElement).closest(contentSelector),sel.toString());
}
function showSelection(){
  const button=$('selectionNote');
  const anchor=selection();
  button.hidden=!anchor || !!pending || isVisual();
  if(button.hidden) return;
  picked=anchor;
  const rect=anchor.start!=null?$('fullTextEditor').getBoundingClientRect():window.getSelection().getRangeAt(0).getBoundingClientRect();
  button.style.left=clamp(rect.right-62,6,innerWidth-85)+'px';
  button.style.top=clamp(rect.top>84?rect.top-38:rect.bottom+6,48,innerHeight-89)+'px';
}
document.addEventListener('selectionchange',()=>{if(payload && !isVisual())showSelection();});
mainArea.addEventListener('scroll',()=>{$('selectionNote').hidden=true;},true);
mainArea.addEventListener('click',e=>{
  if(isVisual()) return;
  if(selection() && !e.target.closest('textarea')) {
    e.stopPropagation();
    showSelection();
    return;
  }
  if(pending && e.target.closest(contentSelector)) {
    e.stopPropagation();
    showToast('请先暂存当前标注');
    return;
  }
  const el=e.target.closest(contentSelector);
  picked=el?contextOf(el):null;
  activeKey=picked?.key || '';
  updateHint();
},true);
$('selectionNote').onpointerdown=e=>e.preventDefault();
$('selectionNote').onclick=()=>beginNote(picked);
$('newNote').onpointerdown=e=>e.preventDefault();
$('newNote').onclick=()=>beginNote(selection()||picked||contextOf(null));

function reveal(n) {
  if(!onFile(n)){
    if((!payload||!$('galleryBtn').hidden) && !totalDirtyCount()) {
      closeTray();
      loadFile(n.file).then(()=>{if(onFile(n)) reveal(n);});
      return;
    }
    if(window.sidecar?.ui?.toggleAuxPane) window.sidecar.ui.toggleAuxPane({tabType:'fileView',uri:n.uri});
    else showToast('请打开 '+n.name+' 查看标注');
    return;
  }
  if(stale(n)) return showToast('原文件已变动，请核对引用',true);
  closeTray();
  hideSearch();
  closeInspector();
  if (n.visual && totalDirtyCount()) return showToast('请先处理未保存的修改',true);
  paper=!!n.visual && isOffice();
  if (n.page) page=n.page;
  if (n.slide!=null || (n.page && payload.kind==='pptx')) currentSlideIdx=n.slide??(n.page-1);
  if (n.sheet!=null) currentSheetIdx=n.sheet;
  if (payload.kind==='markdown') mdMode=n.start!=null?'edit':'preview';
  targetPage=n.visual?'pin-'+n.id:null;
  renderAll();
  if(n.start!=null){
    const ed=$('fullTextEditor');
    ed.focus();
    ed.setSelectionRange(n.start,n.end);
    ed.scrollTop=Math.max(0,ed.value.slice(0,n.start).split('\n').length*23-100);
  }else if(n.key){
    const el=[...mainArea.querySelectorAll(contentSelector)].find(el=>anchorFor(el).key===n.key);
    if(el){el.scrollIntoView({block:'center',inline:'center'});el.classList.add('focus-note');}
  }
}

// Server revisions prevent two pane tabs silently overwriting each other.
async function syncNotes() {
  if((!fileParam && !conv) || busy) return;
  const ticket=++syncId;
  try{
    const next=await api(query('/api/reviews',{scope}));
    if(ticket!==syncId||busy||next.revision===state.revision) return;
    state=next;
    paintList();
    markAnchors();
  }catch(e){showToast('读取标注失败 · '+e.message,true);}
}
async function persist(notes){
  if(busy) return false;
  busy=true;
  reportEdits();
  syncId++;
  try{
    state=await api('/api/reviews',{method:'POST',body:JSON.stringify({scope,revision:state.revision,notes})});
    return true;
  }catch(e){
    showToast(e.message,true);
    if(e.status===409) setTimeout(syncNotes,0);
    return false;
  }finally{
    busy=false;
    reportEdits();
    paintList();
    markAnchors();
  }
}
function beginNote(anchor){
  if(!anchor||pending||busy) return;
  closeInspector();
  closeTray();
  $('selectionNote').hidden=true;
  const editing=!!anchor.id;
  pending=editing?{...anchor}:{id:'op-'+crypto.randomUUID(),file:payload.filePath,name:payload.fileName,
    uri:fileUri(payload.filePath),version:payload.mtimeNs,...anchor};
  $('noteAnchor').textContent=(onFile(pending)?'':pending.name+' · ')+displayLabel(pending);
  $('noteAnchor').title=pending.name+' · '+pending.label;
  $('noteQuote').textContent=pending.quote||'';
  noteText.value=pending.text||'';
  $('composer').hidden=false;
  reportEdits();
  $('reviewBar').hidden=true;
  $('keepNote').textContent=editing?'更新标注':'暂存标注';
  $('keepNote').disabled=!noteText.value.trim();
  window.getSelection()?.removeAllRanges();
  noteText.focus();
  markAnchors();
}
function endNote(){
  const editing=!!pending?.text;
  pending=null;
  reportEdits();
  picked=null;
  activeKey='';
  noteText.value='';
  $('composer').hidden=true;
  $('reviewBar').hidden=false;
  markAnchors();
  updateHint();
  if(editing) openTray();
}
async function keepNote(){
  if(!pending||busy||!noteText.value.trim()) return;
  const entry={...pending,text:noteText.value.trim()};
  const exists=state.notes.find(n=>n.id===entry.id);
  if(pending.text && (!exists || exists.placed || exists.text!==pending.text)) return showToast('本条已在其他标签页改变，请核对后再编辑',true);
  const notes=exists?state.notes.map(n=>n===exists?entry:n):[...state.notes,entry];
  if(await persist(notes)){
    endNote();
    showToast('已暂存 · 可继续标注');
  }
}
noteText.oninput=()=>{$('keepNote').disabled=!noteText.value.trim();};
noteText.onkeydown=e=>{
  e.stopPropagation();
  if(e.isComposing||e.keyCode===229) return;
  if(e.key==='Enter'&&(e.ctrlKey||e.metaKey)){
    e.preventDefault();
    if(!e.repeat) keepNote();
  }
  if(e.key==='Escape'&&!noteText.value.trim()) endNote();
};
noteText.onkeyup=e=>e.stopPropagation();
$('keepNote').onclick=keepNote;
$('cancelNote').onclick=()=>{if(!busy)endNote();};
function openTray(){
  if(pending) return;
  closeInspector();
  $('tray').hidden=false;
  $('showTray').setAttribute('aria-expanded','true');
  paintList();
  syncNotes();
}
function closeTray(){
  $('tray').hidden=true;
  $('showTray').setAttribute('aria-expanded','false');
}
$('showTray').onclick=()=>$('tray').hidden?openTray():closeTray();
$('collapseTray').onclick=closeTray;
const available=()=>state.notes.filter(n=>!n.placed);
const canStage=()=>!!(conv && window.parent!==window && window.sidecar?.ui?.addArtifactComment);
function paintList(){
  const count=available().length;
  $('noteCount').textContent=count;
  $('showTray').title=state.notes.length>count?'另有 '+(state.notes.length-count)+' 条已请求加入聊天框，可在列表退回':'核对暂存标注';
  $('showTray').classList.toggle('has-notes',count>0);
  if($('tray').hidden) return;
  $('trayTitle').textContent='暂存标注 · '+count+' 条待加入';
  $('undoDelete').hidden=!deleted;
  $('addBatch').hidden=!canStage();
  $('addBatch').disabled=!count;
  $('addBatch').textContent='加入对话'+(count?' ('+count+')':'');
  $('copyBatch').disabled=!state.notes.length;
  $('handoffHint').textContent=canStage()?'加入后请在聊天框核对并手动发送。':'可复制标注到聊天框，手动发送。';
  const list=$('noteList');
  list.replaceChildren();
  if(!state.notes.length) list.innerHTML='<div class="empty-state">选中文字或框选区域后，可在这里一起核对。</div>';
  state.notes.forEach((n,i)=>{
    const item=document.createElement('article');
    const title=(onFile(n)?'':n.name+' · ')+displayLabel(n);
    const row=document.createElement('div');
    const label=document.createElement('button');
    label.className='location';
    label.title=n.name+' · '+n.label;
    label.textContent=(i+1)+'. '+title;
    label.onclick=()=>reveal(n);
    row.append(label);
    function action(title,glyph,fn){
      const b=document.createElement('button');
      b.className='icon';
      b.title=title;
      b.setAttribute('aria-label',title);
      b.innerHTML=icon(glyph);
      b.onclick=fn;
      row.append(b);
    }
    if(!n.placed) action('编辑','edit',()=>beginNote(n));
    action(n.placed?'从聊天框移除并恢复暂存':'删除',n.placed?'refresh':'delete',async()=>{
      if(n.placed){
        if(!window.sidecar?.ui?.removeArtifactComment) return showToast('请在聊天框处理已加入的标注');
        if(await persist(state.notes.map(m=>m===n?{...m,placed:false}:m))) window.sidecar.ui.removeArtifactComment(n.id);
      }else{
        const last={n,i};
        if(await persist(state.notes.filter(m=>m!==n))){deleted=last;paintList();}
      }
    });
    item.append(row);
    const currentImage=$('sheet')?.querySelector('img');
    if(n.box && onFile(n) && !stale(n) && currentImage && (paper?page:1)===n.page){
      const crop=previewCrop(currentImage,n.box);
      crop.title='查看标注位置';
      crop.onclick=()=>reveal(n);
      item.append(crop);
    }
    if(n.quote){
      const q=document.createElement('div');
      q.className='excerpt';
      q.textContent=n.quote;
      q.title=n.quote;
      item.append(q);
    }
    const p=document.createElement('p');
    p.textContent=n.text;
    item.append(p);
    if(n.placed || stale(n)){
      const tag=document.createElement('small');
      tag.textContent=[n.placed?'已请求加入 · 请在聊天框核对':'',stale(n)?'文件已更新，请核对位置':''].filter(Boolean).join(' · ');
      item.append(tag);
    }
    list.append(item);
  });
}
// Render a small crop in the tray without persisting any pixels.
function previewCrop(img,box){
  const canvas=document.createElement('canvas');
  canvas.width=136;
  canvas.height=88;
  const g=canvas.getContext('2d');
  const w=img.naturalWidth,h=img.naturalHeight;
  const scale=Math.min(112/(Math.max(.14,box.w)*w),72/(Math.max(.14,box.h)*h));
  const cx=(box.x+box.w/2)*w,cy=(box.y+box.h/2)*h;
  g.translate(68,44);
  g.drawImage(img,-cx*scale,-cy*scale,w*scale,h*scale);
  g.strokeStyle='#2664e5';
  g.lineWidth=2;
  if(box.w)g.strokeRect((box.x*w-cx)*scale,(box.y*h-cy)*scale,box.w*w*scale,box.h*h*scale);
  else{g.beginPath();g.arc(0,0,5,0,Math.PI*2);g.stroke();}
  return canvas;
}
$('undoDelete').onclick=async()=>{
  if(!deleted||busy) return;
  const notes=[...state.notes];
  notes.splice(deleted.i,0,deleted.n);
  if(await persist(notes)){deleted=null;paintList();}
};
const messageOf=n=>n.label+(n.quote?'\n引用「'+n.quote+'」':'')+'\n'+n.text;
$('copyBatch').onclick=async()=>{
  const content=state.notes.map((n,i)=>(i+1)+'. '+n.file+'\n'+messageOf(n)).join('\n\n');
  try{
    await navigator.clipboard.writeText(content);
    showToast('已复制全部标注');
  }catch{
    const fallback=document.createElement('textarea');
    fallback.className='copyFallback';
    fallback.value=content;
    fallback.readOnly=true;
    $('noteList').prepend(fallback);
    fallback.select();
    if(document.execCommand('copy')){fallback.remove();showToast('已复制全部标注');}
    else showToast('已选中全部标注，按 Ctrl+C 复制');
  }
};
// Only this explicit button hands comments to the host. No chat submission API.
$('addBatch').onclick=async()=>{
  const batch=available();
  if(!canStage()||!batch.length||busy) return;
  if(!await persist(state.notes.map(n=>({...n,placed:true})))) return;
  try{
    for(const n of batch) window.sidecar.ui.addArtifactComment({
      id:n.id,uri:n.uri,pageTitle:n.name,selection:{content:n.quote||n.label},
      comment:'['+n.label+'] '+n.text,fallbackConversationId:conv
    });
    showToast('请在聊天框核对 '+batch.length+' 条标注，尚未发送');
  }catch{
    showToast('请核对聊天框，未加入的条目可以恢复或复制',true);
  }
};
const removed=new Set();
let removalTimer;
async function reconcile(){
  if(busy){removalTimer=setTimeout(reconcile,200);return;}
  await syncNotes();
  const notes=state.notes.filter(n=>!(n.placed&&removed.has(n.id)));
  const snapshot=[...removed];
  if(notes.length===state.notes.length||await persist(notes)) snapshot.forEach(id=>removed.delete(id));
}
window.sidecar?.ui?.onArtifactCommentRemoved?.(id=>{
  if(!id.startsWith('op-')) return;
  removed.add(id);
  clearTimeout(removalTimer);
  removalTimer=setTimeout(reconcile,180);
});
window.addEventListener('focus',syncNotes);
document.addEventListener('visibilitychange',()=>{if(!document.hidden)syncNotes();});
syncNotes();


let matches=[], matchIndex=-1;
const findInput=$('searchInput');
function hideSearch(){
  $('findBar').hidden=true;
  searchQuery=findInput.value='';
  matches=[];matchIndex=-1;
  $('findCount').textContent='';
}
function clearSearch(){
  if(!searchQuery) return;
  hideSearch();
  renderAll();
}
function openSearch(){
  if(!payload || payload.kind==='image'||pending) return;
  if(paper){paper=false;renderAll();}
  $('findBar').hidden=false;
  findInput.focus();
  findInput.select();
}
function findInDocument(){
  searchQuery=findInput.value.trim();
  const term=searchQuery.toLowerCase();
  matches=[];
  matchIndex=-1;
  if(term && payload.kind==='pptx'){
    payload.slides.forEach((s,i)=>{
      if([s.notes,...s.items.flatMap(item=>item.rows?.flat()||[item.text])].some(v=>v?.toLowerCase().includes(term))) matches.push(i);
    });
    if(matches.length) currentSlideIdx=matches[0];
  }
  if(term && ['text','markdown'].includes(payload.kind)){
    const source=payload.content.toLowerCase();
    for(let i=source.indexOf(term);i!==-1;i=source.indexOf(term,i+term.length)) matches.push(i);
    mdMode='edit';
  }
  closeInspector();
  renderAll();
  if(!['pptx','text','markdown'].includes(payload.kind)) matches=[...mainArea.querySelectorAll('mark.hl')];
  $('findCount').textContent=term?(matches.length+' 处'):'';
  if(matches.length) nextMatch(false);
}
function nextMatch(focus=true){
  if(!matches.length) return;
  matchIndex=(matchIndex+1)%matches.length;
  const match=matches[matchIndex];
  $('findCount').textContent=(matchIndex+1)+' / '+matches.length;
  if(payload.kind==='pptx') goPage(match+1);
  else if(typeof match==='number'){
    const ed=$('fullTextEditor');
    if(!ed) return;
    if(focus) ed.focus();
    ed.setSelectionRange(match,match+searchQuery.length);
    ed.scrollTop=Math.max(0,ed.value.slice(0,match).split('\n').length*23-100);
  } else {
    mainArea.querySelector('.focus-note')?.classList.remove('focus-note');
    match.classList.add('focus-note');
    match.scrollIntoView({block:'center',inline:'center'});
  }
}
$('findBtn').onclick=openSearch;
$('findClose').onclick=()=>{hideSearch();renderAll();};
$('findNext').onclick=()=>nextMatch();
findInput.oninput=e=>{if(!e.isComposing)findInDocument();};
findInput.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing)nextMatch();};
window.addEventListener('keydown',e=>{
  if(!payload||e.isComposing||e.keyCode===229) return;
  if(e.target===noteText) return;
  if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='f'&&payload.kind!=='image'){
    e.preventDefault();e.stopImmediatePropagation();openSearch();return;
  }
  if(e.key==='Escape'){
    if(!$('tray').hidden)closeTray();
    else if(!findInput.parentElement.hidden)$('findClose').click();
    else closeInspector();
  }
  if(e.target.closest('textarea,input,select,[contenteditable]') || pending) return;
  if(!$('pager').hidden && !$('canvasTools').hidden && ['ArrowLeft','ArrowRight','PageUp','PageDown'].includes(e.key)){
    e.preventDefault();e.stopImmediatePropagation();
    goPage((paper?page:currentSlideIdx+1)+(['ArrowLeft','PageUp'].includes(e.key)?-1:1));
  }
},true);
