/* ================================================================
   ExcelMaster · 03-grid.js — 网格渲染/选区/状态栏/名称框导航/富文本
   （由 build-split.py 从 index.html 拆分生成，勿手改行序；改 index.html 后重跑脚本）
   ================================================================ */
"use strict";
/* ================= 网格渲染（含冻结窗格/隐藏行列） ================= */
let tdMap={},cur={r:0,c:0},sel={r1:0,c1:0,r2:0,c2:0},selecting=false,filling=false;
function mkCol(w){const c=document.createElement('col');c.style.width=w+'px';return c}
function colW(c){return SH().colW[c]||DEF_W}
function rowH(r){return SH().rowH[r]||DEF_H}
function buildGrid(){
  const s=SH(),cg=$('colgroup'),ch=$('colHeadRow'),tb=$('tbody');
  cg.innerHTML='';ch.innerHTML='';tb.innerHTML='';tdMap={};
  const nc=s.nc||32,nr=s.nr||120;
  s.nc=nc;s.nr=nr;
  const fz=s.freeze||{r:-1,c:-1};
  /* 列组：隐藏列跳过 */
  cg.appendChild(mkCol(42));
  const vcols=viewCols();
  for(const c of vcols){
    cg.appendChild(mkCol(colW(c)));
    const th=document.createElement('th');th.textContent=colName(c);th.dataset.c=c;
    if(fz.c>=c)th.classList.add('fz');
    th.appendChild(Object.assign(document.createElement('span'),{className:'colRes'}));
    ch.appendChild(th);
  }
  const corner=document.createElement('th');corner.className='corner';corner.style.width='42px';corner.style.left='0';
  ch.insertBefore(corner,ch.firstChild);
  /* 行：隐藏行跳过 + 折叠组跳过 */
  for(let r=0;r<nr;r++){
    if(isRowHidden(r)||isRowInCollapsedGroup(r))continue;
    const tr=document.createElement('tr');tr.style.height=rowH(r)+'px';
    const rh=document.createElement('th');rh.className='rowhead';rh.dataset.r=r;
    const grp=(SH().rowGroups||[]).find(g=>g.start===r);
    const grpSpan=document.createElement('span');
    grpSpan.className='grpBtn';
    grpSpan.textContent=grp?(grp.collapsed?'+':'−'):'';
    if(grp){
      grpSpan.title=grp.collapsed?'展开分组':'收起分组';
      grpSpan.addEventListener('click',e=>{
        e.stopPropagation();
        grp.collapsed=!grp.collapsed;
        buildGrid();autosave();
      });
    }
    const numSpan=document.createElement('span');
    numSpan.textContent=r+1;
    rh.appendChild(grpSpan);
    rh.appendChild(numSpan);
    if(fz.r>=r)rh.classList.add('fz');
    rh.appendChild(Object.assign(document.createElement('span'),{className:'rowRes'}));
    tr.appendChild(rh);
    for(const c of vcols){
      const m=mergeAt(r,c);
      if(m&&(r!==m[0]||c!==m[1]))continue;
      const td=document.createElement('td');
      if(m){td.colSpan=m[3]-m[1]+1;td.rowSpan=m[2]-m[0]+1}
      td.dataset.r=r;td.dataset.c=c;
      /* 冻结窗格：sticky 定位 */
      if(fz.r>=r&&fz.c>=c){td.classList.add('fzCorner');td.style.top='26px';td.style.left='42px'}
      else if(fz.r>=r){td.classList.add('fzR')}
      else if(fz.c>=c){td.classList.add('fzC');td.style.left=(42+colOffset(c))+'px'}
      tdMap[key(r,c)]=td;
      tr.appendChild(td);
    }
    tb.appendChild(tr);
  }
  refreshAll();renderCharts();
  gridInnerZoom();
}
/* 冻结列的 sticky left 偏移（行号列宽 42 + 前序冻结列宽和） */
function colOffset(c){
  const s=SH(),fz=s.freeze||{r:-1,c:-1};
  let x=42;
  for(let i=0;i<=fz.c&&i<c;i++)x+=colW(i);
  return x-42+0;
}
function applyStyle(td,cell){
  const s=cell&&cell.s;
  td.style.fontWeight=s&&s.b?'700':'';
  td.style.fontStyle=s&&s.i?'italic':'';
  td.style.textDecoration=[s&&s.u?'underline':'',s&&s.st?'line-through':''].join(' ').trim();
  td.style.color=s&&s.fc?s.fc:'';
  td.style.background=s&&s.bg?s.bg:'';
  td.style.fontFamily=s&&s.ff?s.ff:'';
  td.style.fontSize=s&&s.fs?s.fs+'px':'';
  td.style.verticalAlign=s&&s.va?s.va:'middle';
  td.style.textAlign=s&&s.ha?s.ha:'';
  td.style.whiteSpace=s&&s.wrap?'pre-wrap':'';
  td.style.borderTop=s&&s.bd&&s.bd.t?'1px solid #555':'';
  td.style.borderBottom=s&&s.bd&&s.bd.b?'1px solid #555':'';
  td.style.borderLeft=s&&s.bd&&s.bd.l?'1px solid #555':'';
  td.style.borderRight=s&&s.bd&&s.bd.r?'1px solid #555':'';
}
/* ================= 富文本只读渲染（xlsx rich text runs；编辑时降级纯文本） ================= */
function richHTML(runs){
  const text=runs.map(r=>r.t||'').join('');
  if(!window.purifyHTML)return esc(text);
  const h=runs.map(r=>'<span style="'+styleToCss(r.s)+'">'+esc(r.t||'')+'</span>').join('');
  return window.purifyHTML(h);
}
function fmtCell(cell,v){
  const nf=cell&&cell.s&&cell.s.nf||'';
  if(v===''||v===null||v===undefined)return '';
  if(isErr(v))return errStr(v);
  if(typeof v==='number'){
    if(nf==='text')return String(v);
    if(nf==='date')return excelSerialToDate(v);
    if(nf.startsWith('pct'))return(v*100).toFixed(+nf.slice(3)||2)+'%';
    if(nf.startsWith('cur')){
      const d=+nf.split(':')[2]||2;
      return '¥'+v.toLocaleString('zh-CN',{minimumFractionDigits:d,maximumFractionDigits:d});
    }
    if(nf.startsWith('num')){
      const d=+nf.split(':')[1]||2;
      return v.toLocaleString('zh-CN',{minimumFractionDigits:d,maximumFractionDigits:d});
    }
    if(nf==='sci')return v.toExponential(2);
    return Math.round(v*1e10)/1e10===Math.round(v)?String(Math.round(v)):String(Math.round(v*1e10)/1e10);
  }
  return String(v);
}
/* Excel 日期序列号 → 'YYYY-MM-DD'（基准 1899-12-30） */
function excelSerialToDate(n){
  const ms=Math.round((n-25569)*86400000);
  const d=new Date(ms);
  if(isNaN(d.getTime()))return String(n);
  const p=x=>String(x).padStart(2,'0');
  return d.getUTCFullYear()+'-'+p(d.getUTCMonth()+1)+'-'+p(d.getUTCDate());
}
function setDisplay(td,cell,v){
  td.textContent=fmtCell(cell,v);
  td.classList.toggle('err',isErr(v));
  const num=typeof v==='number';
  td.style.textAlign=cell&&cell.s&&cell.s.ha?cell.s.ha:(num?'right':'left');
}
/* ================= 组合分级显示（行分组折叠） ================= */
function isRowInCollapsedGroup(r){
  const s=SH();
  return (s.rowGroups||[]).some(g=>g.collapsed&&r>=g.start&&r<=g.end);
}
/* ================= 公式追踪（引用/引用者高亮） =================
   引用：当前格公式文本解析所引用的单元格区域（含区域展开）
   引用者：扫描当前表全部公式，凡引用当前格的公式格 */
let trackSet=null;
function clearTrackMarks(){
  if(trackSet)for(const k of trackSet){const td=tdMap[k];if(td)td.classList.remove('trackRef')}
  trackSet=null;
}
function applyTrackMarks(){
  if(!trackSet)return;
  for(const k of trackSet){const td=tdMap[k];if(td)td.classList.add('trackRef')}
}
function collectRefs(f){
  const out=new Set();
  const re=/(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}))?/g;
  let m;
  while((m=re.exec(f))){
    const c1=colIdx(m[2]),r1=+m[4]-1;
    const c2=m[5]?colIdx(m[6]):c1,r2=m[5]?+m[8]-1:r1;
    for(let r=Math.max(0,r1);r<=Math.min(r2,MAXR);r++)for(let c=Math.max(0,c1);c<=Math.min(c2,MAXC);c++)out.add(key(r,c));
    if(re.lastIndex===m.index)re.lastIndex++;
  }
  return out;
}
function toggleTrackRefs(){
  if(trackSet){clearTrackMarks();refreshAll();toast('已清除追踪标记');return}
  const cell=getCell(cur.r,cur.c);
  const f=cell?String(cell.v??''):'';
  if(!f.startsWith('=')){toast('当前格不是公式，无法追踪引用');return}
  trackSet=collectRefs(f);
  trackSet.delete(key(cur.r,cur.c));
  refreshAll();applyTrackMarks();
  toast('追踪引用：'+trackSet.size+' 个单元格已高亮（再次点击清除）');
}
function toggleTrackDependents(){
  if(trackSet){clearTrackMarks();refreshAll();toast('已清除追踪标记');return}
  const curRef=refStr(cur.r,cur.c);
  const re=new RegExp('(?<![A-Za-z0-9$])'+curRef.replace(/\$/g,'')+'(?![0-9A-Za-z])','i');
  trackSet=new Set();
  const s=SH();
  for(const k in s.cells){
    if(k===key(cur.r,cur.c))continue;
    const v=String(s.cells[k].v??'');
    if(v.startsWith('=')&&re.test(v))trackSet.add(k);
  }
  refreshAll();applyTrackMarks();
  toast(trackSet.size?('追踪引用者：'+trackSet.size+' 个公式已高亮（再次点击清除）'):'没有公式引用当前格');
}

function refreshAll(){
  for(const k in tdMap){
    const[r,c]=k.split(',').map(Number);
    const cell=getCell(r,c);
    applyStyle(tdMap[k],cell);
    if(cell&&Array.isArray(cell.r)&&cell.r.length){
      /* 富文本 cell：runs 渲染（净化后），跳过纯文本路径 */
      tdMap[k].classList.remove('err');
      tdMap[k].innerHTML=richHTML(cell.r);
    }else{
      const v=cellVal(r,c);
      setDisplay(tdMap[k],cell,v);
    }
    if(window.MX&&MX.plug) MX.plug.emit('cellRender', tdMap[k], r, c);
  }
  updateNameBox();updateStatus();
  scheduleChartUpdate();
  applyTrackMarks();
  if(window.MX&&MX.plug) MX.plug.emit('sheetActive', WB.active);
}
const recalcAll=refreshAll;
function refreshCell(r,c){
  const td=tdMap[key(r,c)];if(!td)return;
  const cell=getCell(r,c);
  applyStyle(td,cell);
  if(cell&&Array.isArray(cell.r)&&cell.r.length){
    td.classList.remove('err');
    td.innerHTML=richHTML(cell.r);
  }else{
    setDisplay(td,cell,cellVal(r,c));
  }
  if(window.MX&&MX.plug) MX.plug.emit('cellRender', td, r, c);
  scheduleChartUpdate();
}
/* 传递依赖精准刷新：只重绘引擎实际报告变化的公式格 */
let HF_DIRTY=null;
function refreshDependents(){
  if(!HF_DIRTY)return;
  const dirty=HF_DIRTY;HF_DIRTY=null;
  for(const a of dirty){
    if(a.sheet!==WB.active)continue;
    refreshCell(a.row,a.col);
  }
}
function updateNameBox(){
  const n=sel.r1===sel.r2&&sel.c1===sel.c2?refStr(cur.r,cur.c):refStr(sel.r1,sel.c1)+':'+refStr(sel.r2,sel.c2);
  if(document.activeElement!==$('nameBox'))$('nameBox').value=n;
  const cell=getCell(cur.r,cur.c);
  if(!editing)$('formulaInput').value=cell?(cell.v??''):'';
}
/* ================= 名称框导航（Excel"转到"语义） ================= */
function parseNav(txt){
  const t=txt.trim();
  if(!t)return null;
  /* 支持 Sheet2!A3 / Sheet2!A1:B5 / A3 / A1:B5（表名可含空格） */
  let sheetName=null,ref=t;
  const i=t.lastIndexOf('!');
  if(i>0){ sheetName=t.slice(0,i).replace(/^'/,'').replace(/'$/,''); ref=t.slice(i+1); }
  const m=/^\$?([A-Za-z]{1,3})\$?(\d{1,7})(\s*:\s*\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$/.exec(ref.trim());
  if(!m)return null;
  const r1=+m[2]-1,c1=colIdx(m[1]);
  const r2=m[4]?+m[5]-1:r1, c2=m[4]?colIdx(m[4]):c1;
  let si=WB.active;
  if(sheetName!==null){
    const f=WB.sheets.findIndex(s=>s.name.toLowerCase()===sheetName.toLowerCase());
    if(f<0)return {err:'未找到工作表「'+sheetName+'」'};
    si=f;
  }
  return {r1,c1,c2,r2,si};
}
function navGo(txt){
  const p=parseNav(txt);
  if(!p){toast('无法识别位置，示例：A5 / A1:B10 / Sheet2!A3');return}
  if(p.err){toast(p.err);return}
  if(p.si!==WB.active){WB.active=clamp(p.si,0,WB.sheets.length-1);buildGrid();renderTabs()}
  setSel(p.r1,p.c1,p.r2,p.c2);
  gotoCell(p.r1,p.c1);
  $('nameBox').value=txt.trim();
}
$('nameBox').addEventListener('keydown',e=>{
  if(e.key==='Enter'){e.preventDefault();navGo($('nameBox').value);$('nameBox').blur()}
  else if(e.key==='Escape'){e.preventDefault();$('nameBox').blur();updateNameBox()}
  e.stopPropagation();
});
function selValues(){
  const out=[];
  for(let r=sel.r1;r<=sel.r2;r++)for(let c=sel.c1;c<=sel.c2;c++){
    const v=cellVal(r,c);
    if(typeof v==='number')out.push(v);
  }
  return out;
}
/* 选区统计：数值单元格 + 非空计数（Excel 状态栏语义） */
function selStats(){
  let sum=0,cnt=0,cntAll=0,max=-Infinity,min=Infinity;
  for(let r=sel.r1;r<=sel.r2;r++)for(let c=sel.c1;c<=sel.c2;c++){
    const cell=getCell(r,c);
    if(cell&&(cell.v!==''&&cell.v!==null&&cell.v!==undefined))cntAll++;
    const v=cellVal(r,c);
    if(typeof v==='number'){
      sum+=v;cnt++;
      if(v>max)max=v;if(v<min)min=v;
    }
  }
  return {sum,cnt,cntAll,max:cnt?max:null,min:cnt?min:null};
}
function updateStatus(){
  const st=selStats();
  const el=$('stStat');
  if(st.cnt){
    const f=n=>Math.round(n*100)/100;
    el.textContent=`计数 ${st.cnt} · 非空 ${st.cntAll} · 求和 ${f(st.sum)} · 平均 ${f(st.sum/st.cnt)} · 最大 ${f(st.max)} · 最小 ${f(st.min)}`;
  }else if(st.cntAll){
    el.textContent=`非空 ${st.cntAll}`;
  }else el.textContent='';
  $('stMsg').textContent=editing?'编辑':'就绪';
  $('stHF').textContent='HF v'+HF.version;
  $('stProt').textContent=SH().protect?'🔒 已保护':'';
  window.updateStatus&&window.updateStatus!==updateStatus&&0;
}
function overlayPos(r,c){
  const td=tdMap[key(r,c)];if(!td)return null;
  return{x:td.offsetLeft,y:td.offsetTop,w:td.offsetWidth,h:td.offsetHeight};
}
function updateSelBox(){
  const a=overlayPos(sel.r1,sel.c1),b=overlayPos(sel.r2,sel.c2);
  if(!a||!b){$('selBox').style.display='none';$('fillHandle').style.display='none';return}
  const x=Math.min(a.x,b.x),y=Math.min(a.y,b.y),w=Math.max(a.x+a.w,b.x+b.w)-x,h=Math.max(a.y+a.h,b.y+b.h)-y;
  Object.assign($('selBox').style,{display:'block',left:x-1+'px',top:y-1+'px',width:w+2+'px',height:h+2+'px'});
  Object.assign($('fillHandle').style,{display:'block',left:x+w-4+'px',top:y+h-4+'px'});
  updateNameBox();updateStatus();highlightHeaders();
}
function highlightHeaders(){
  document.querySelectorAll('#grid thead th[data-c]').forEach(th=>{if(!th.classList.contains('fz'))th.style.background=''});
  document.querySelectorAll('#grid .rowhead').forEach(th=>{if(!th.classList.contains('fz'))th.style.background=''});
  for(let c=sel.c1;c<=sel.c2;c++){const th=document.querySelector(`#grid thead th[data-c="${c}"]`);if(th)th.style.background='#d5e5f7'}
  for(let r=sel.r1;r<=sel.r2;r++){const th=document.querySelector(`#grid .rowhead[data-r="${r}"]`);if(th)th.style.background='#d5e5f7'}
}
function setSel(r1,c1,r2,c2,anchorCur=true){
  sel={r1:clamp(Math.min(r1,r2),0,MAXR),c1:clamp(Math.min(c1,c2),0,MAXC),r2:clamp(Math.max(r1,r2),0,MAXR),c2:clamp(Math.max(c1,c2),0,MAXC)};
  if(anchorCur)cur={r:sel.r1,c:sel.c1};
  document.querySelectorAll('#grid td.sel').forEach(td=>td.classList.remove('sel'));
  for(let r=sel.r1;r<=sel.r2;r++)for(let c=sel.c1;c<=sel.c2;c++){
    if(isRowHidden(r)||isColHidden(c))continue;
    const m=mergeAt(r,c);
    if(m&&(r!==m[0]||c!==m[1]))continue;
    tdMap[key(r,c)]&&tdMap[key(r,c)].classList.add('sel');
  }
  document.querySelectorAll('#grid td.cur').forEach(td=>td.classList.remove('cur'));
  const ct=tdMap[key(cur.r,cur.c)];if(ct)ct.classList.add('cur');
  updateSelBox();
}
function gotoCell(r,c){setSel(r,c,r,c);const p=overlayPos(r,c);if(p)scrollInto(p)}

