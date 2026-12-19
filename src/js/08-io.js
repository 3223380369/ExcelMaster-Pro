/* ================================================================
   ExcelMaster · 08-io.js — 工作表管理/右键菜单/文件IO/自动保存
   （由 build-split.py 从 index.html 拆分生成，勿手改行序；改 index.html 后重跑脚本）
   ================================================================ */
"use strict";
/* ================= 组合分级（行分组） ================= */
function groupRows(){
  if(isProtected()){toast('工作表已保护');return}
  if(sel.r1===sel.r2){toast('请选中多行以组合（右键数据→组合）');return}
  pushUndoWB();
  const s=SH();
  s.rowGroups=s.rowGroups||[];
  s.rowGroups.push({start:sel.r1,end:sel.r2,collapsed:true});
  buildGrid();autosave();
  toast('已组合行 '+refStr(sel.r1,0)+'-'+refStr(sel.r2,0)+'（默认折叠，行号前 −/+ 切换）');
}
function ungroupRows(){
  if(isProtected()){toast('工作表已保护');return}
  pushUndoWB();
  const s=SH();
  s.rowGroups=(s.rowGroups||[]).filter(g=>!(g.end>=sel.r1&&g.start<=sel.r2));
  buildGrid();autosave();
  toast('已取消选区范围内的分组');
}
function expandAllGroups(){
  const s=SH();
  if(!(s.rowGroups||[]).length)return toast('没有分组');
  s.rowGroups.forEach(g=>g.collapsed=false);
  buildGrid();autosave();
  toast('已展开全部分组');
}

/* ================= 公式错误检查面板（全簿扫描，最多列 300 处） ================= */
function scanErrors(){
  const results=[];
  for(let si=0;si<WB.sheets.length&&results.length<300;si++){
    const s=WB.sheets[si];
    for(const k in s.cells){
      const[r,c]=k.split(',').map(Number);
      const v=cellVal(r,c,si);
      if(isErr(v)){
        results.push({si,name:s.name,r,c,err:errStr(v),f:String(s.cells[k].v??'')});
        if(results.length>=300)break;
      }
    }
  }
  return results;
}
function showErrors(){
  const results=scanErrors();
  const box=document.getElementById('errList');
  const msg=$('errMsg');
  if(!results.length){
    msg.textContent='未发现错误单元格 ✓（全簿扫描完成）';
    box.innerHTML='';
  }else{
    msg.textContent='共 '+results.length+' 处错误'+(results.length>=300?'（已达上限）':'')+'，点击跳转：';
    box.innerHTML=results.map((x,n)=>'<div class="eitem" data-n="'+n+'" style="padding:3px 10px;cursor:pointer;border-bottom:1px solid #f0f3f6">'+
      '<b style="color:#c0392b">'+esc(x.err)+'</b> ['+esc(x.name)+'] '+refStr(x.r,x.c)+' : '+esc(x.f.length>40?x.f.slice(0,40)+'…':x.f)+'</div>').join('');
    box.querySelectorAll('.eitem').forEach(el=>{
      el.addEventListener('click',()=>{
        const x=results[+el.dataset.n];
        if(x.si!==WB.active){WB.active=x.si;buildGrid();renderTabs()}
        gotoCell(x.r,x.c);
      });
      el.addEventListener('mouseenter',()=>el.style.background='#fdeaea');
      el.addEventListener('mouseleave',()=>el.style.background='');
    });
  }
  openModal('modalErrors');
}

/* ================= 工作表管理 ================= */
function renderTabs(){
  document.querySelectorAll('.sTab').forEach(t=>t.remove());
  const bar=$('sheetBar');
  WB.sheets.forEach((s,i)=>{
    const t=document.createElement('span');
    t.className='sTab'+(i===WB.active?' active':'');
    const nmStyle=s.tabColor?` style="border-bottom:3px solid ${s.tabColor}"`:'';
    t.innerHTML=`<span class="nm"${nmStyle}>${esc(s.name)}</span>${s.protect?'<span class="lock">🔒</span>':''}`;
    t.dataset.idx=i;
    t.addEventListener('click',()=>{if(WB.active!==i){WB.active=i;undoStack=[];redoStack=[];buildGrid();renderTabs();autosave()}});
    t.addEventListener('dblclick',(e)=>{e.preventDefault();openRenameSheet(i)});
    t.addEventListener('contextmenu',e=>{
      e.preventDefault();
      const colors=[['#e74c3c','红'],['#e67e22','橙'],['#f1c40f','黄'],['#2ecc71','绿'],['#3498db','蓝'],['#9b59b6','紫'],['#95a5a6','灰'],['','清除颜色']];
      showCtx(e.clientX,e.clientY,[
        {label:'重命名…',fn:()=>openRenameSheet(i)},
        ...colors.map(([cv,cn])=>({label:(cv?'🎨':'🚫')+' '+cn,fn:()=>{
          pushUndoWB();
          WB.sheets[i].tabColor=cv||null;
          renderTabs();autosave();
          if(!cv)toast('标签颜色已清除');
        }})),
        ...(s.pivot&&window.MX&&MX._pivotRefresh?[{label:'🔄 刷新透视表',fn:()=>MX._pivotRefresh(i)}]:[]),
        {label:'⬅ 左移工作表',fn:()=>{
          if(i<=0)return toast('已在最左侧');
          pushUndoWB();
          [WB.sheets[i-1],WB.sheets[i]]=[WB.sheets[i],WB.sheets[i-1]];
          if(WB.active===i)WB.active=i-1;else if(WB.active===i-1)WB.active=i;
          renderTabs();autosave()}},
        {label:'➡ 右移工作表',fn:()=>{
          if(i>=WB.sheets.length-1)return toast('已在最右侧');
          pushUndoWB();
          [WB.sheets[i+1],WB.sheets[i]]=[WB.sheets[i],WB.sheets[i+1]];
          if(WB.active===i)WB.active=i+1;else if(WB.active===i+1)WB.active=i;
          renderTabs();autosave()}},
        {label:'插入新表',fn:()=>insertSheetAt(i)},
        {label:'删除工作表',fn:()=>{
          if(WB.sheets.length<=1)return toast('至少保留一个工作表');
          pushUndoWB();WB.sheets.splice(i,1);
          WB.active=Math.min(WB.active,WB.sheets.length-1);
          undoStack=[];redoStack=[];
          hfBuild();buildGrid();renderTabs();autosave()}},
        {label:'清空内容',fn:()=>{
          if(s.protect)return toast('工作表已保护');
          pushUndoWB();s.cells={};s.merges=[];s.charts=[];hfBuild();buildGrid();autosave()}},
        {label:'保护工作表…',fn:protectSheet},'-',
        {label:'导出此工作表…',fn:()=>{const old=WB.active;WB.active=i;saveXLSX();WB.active=old}},
      ]);
    });
    bar.insertBefore(t,bar.querySelector('.spacer'));
  });
}
$('addSheet').addEventListener('click',()=>insertSheetAt(-1));
function insertSheetAt(after){
  pushUndoWB();
  const base='Sheet'+(WB.sheets.length+1);
  const nm=uniqueSheetName(base);
  const sh=newSheet(nm);
  const pos=after<0?WB.sheets.length:after+1;
  WB.sheets.splice(pos,0,sh);
  WB.active=pos;
  hfBuild();buildGrid();renderTabs();autosave();
}
function openRenameSheet(i){
  const s=WB.sheets[i];
  $('newSheetName').value=s.name;
  openModal('modalRenameSheet');
  $('btnRenameSheetOk').onclick=()=>{
    let nm=$('newSheetName').value.trim();
    if(!nm){closeModal('modalRenameSheet');return}
    if(nm.length>31)nm=nm.slice(0,31);
    const dup=WB.sheets.findIndex((x,j)=>j!==i&&x.name===nm);
    if(dup>=0){toast('已存在同名工作表');return}
    pushUndo();s.name=nm;renderTabs();closeModal('modalRenameSheet');autosave();
  };
}

/* ================= 右键菜单 ================= */
const ctx=$('ctxMenu');
function showCtx(x,y,items){
  ctx.innerHTML='';
  items.forEach(it=>{
    if(it==='-'){const s=document.createElement('div');s.className='sep';ctx.appendChild(s);return}
    const d=document.createElement('div');d.className='item';
    d.innerHTML=`<span>${esc(it.label)}</span>${it.acc?`<span class="acc">${it.acc}</span>`:''}`;
    d.addEventListener('click',()=>{ctx.style.display='none';it.fn()});
    ctx.appendChild(d);
  });
  ctx.style.display='block';
  ctx.style.left=Math.min(x,innerWidth-240)+'px';
  ctx.style.top=Math.min(y,innerHeight-ctx.offsetHeight-10)+'px';
}
document.addEventListener('mousedown',e=>{if(!ctx.contains(e.target))ctx.style.display='none'});
$('grid').addEventListener('contextmenu',e=>{
  e.preventDefault();
  const td=e.target.closest('td');const th=e.target.closest('thead th[data-c]');const rh=e.target.closest('.rowhead');
  if(th){const c=+th.dataset.c;return showCtx(e.clientX,e.clientY,[
    {label:'在左侧插入列',fn:()=>shiftRC('col',c,1)},{label:'删除此列',fn:()=>delRC('col',c,1)},
    {label:'隐藏此列',fn:()=>{setSel(0,c,0,c);hideCols(true)}},{label:'清空此列',fn:()=>{setSel(0,c,SH().nr-1,c);clearSelection()}},'-',
    {label:'冻结至此列',fn:()=>setFreeze('col')},
    {label:'列宽…',fn:async()=>{const w=await MX.ui.prompt('列宽（像素）：',colW(c),'列宽');if(w){pushUndo();SH().colW[c]=Math.max(30,+w||88);buildGrid();autosave()}}},
  ])}
  if(rh){const r=+rh.dataset.r;return showCtx(e.clientX,e.clientY,[
    {label:'在上方插入行',fn:()=>shiftRC('row',r,1)},{label:'删除此行',fn:()=>delRC('row',r,1)},
    {label:'隐藏此行',fn:()=>{setSel(r,0,r,0);hideRows(true)}},{label:'清空此行',fn:()=>{setSel(r,0,r,SH().nc-1);clearSelection()}},'-',
    {label:'冻结至此行',fn:()=>setFreeze('row')},
    {label:'行高…',fn:async()=>{const h=await MX.ui.prompt('行高（像素）：',rowH(r),'行高');if(h){pushUndo();SH().rowH[r]=Math.max(18,+h||26);buildGrid();autosave()}}},
  ])}
  if(!td)return;
  const r=+td.dataset.r,c=+td.dataset.c,m=mergeAt(r,c);
  if(!(r>=sel.r1&&r<=sel.r2&&c>=sel.c1&&c<=sel.c2))setSel(m?m[0]:r,m?m[1]:c,m?m[2]:r,m?m[3]:c);
  const baseItems=[
    {label:'剪切',acc:'Ctrl+X',fn:()=>document.execCommand('cut')},
    {label:'复制',acc:'Ctrl+C',fn:()=>{document.execCommand('copy')}},
    {label:'粘贴',acc:'Ctrl+V',fn:()=>toast('请按 Ctrl+V 粘贴')},
    ...(clip?[
      {label:'📋 粘贴为数值',fn:pasteValues},
      {label:'🎨 粘贴为格式',fn:pasteFormats},
      {label:'🔁 粘贴并转置',fn:pasteTranspose},
    ]:[]),'-',
    {label:'插入图表…',acc:'Ctrl+Shift+V',fn:openChartModal},'-',
    {label:'在上方插入行',fn:()=>shiftRC('row',sel.r1,1)},
    {label:'在左侧插入列',fn:()=>shiftRC('col',sel.c1,1)},
    {label:'删除行',fn:()=>delRC('row',sel.r1,sel.r2-sel.r1+1)},
    {label:'删除列',fn:()=>delRC('col',sel.c1,sel.c2-sel.c1+1)},'-',
    {label:'升序排序 ⬆',fn:()=>sortSel(1)},
    {label:'降序排序 ⬇',fn:()=>sortSel(-1)},'-',
    {label:'🗂️ 组合选中行',fn:groupRows},
    {label:'🗂️ 取消组合',fn:ungroupRows},
    {label:'🗂️ 展开全部',fn:expandAllGroups},
    {label:'🔍 追踪引用',fn:()=>toggleTrackRefs()},
    {label:'🔍 追踪引用者',fn:()=>toggleTrackDependents()},
    {label:'合并/拆分单元格',fn:toggleMerge},
    {label:'格式刷（从当前格）',fn:formatPainter},
    {label:'导出选区为 CSV',fn:()=>exportCSV({r1:sel.r1,r2:sel.r2,c1:sel.c1,c2:sel.c2})},
    {label:'清除内容',acc:'Del',fn:()=>clearSelection()},
  ];
  const pluginItems=(window._pluginCtxItems||[]).map(it=>({label:it.label,fn:it.fn}));
  if(pluginItems.length)baseItems.push('-',...pluginItems);
  showCtx(e.clientX,e.clientY,baseItems);
});

/* ================= 文件 IO ================= */
function download(name,content,type){
  const a=document.createElement('a');
  a.href=URL.createObjectURL(new Blob([content],{type:type||'application/octet-stream'}));
  a.download=name;a.click();URL.revokeObjectURL(a.href);
}
function saveJSON(){
  download(WB.name+'.myexcel.json',JSON.stringify(WB),'application/json');
  toast('工程文件已保存（JSON）');
}

/* ---- xlsx 读写 ---- */
function cellStyleToXLSX(s){
  if(!s)return null;
  const out={};
  if(s.b||s.i||s.u||s.st){
    out.font={name:s.ff||'Calibri',sz:s.fs||11,b:!!s.b,i:!!s.i,u:s.u?'single':'none',strike:!!s.st,color:hexARGB(s.fc||'#333333')};
  }else if(s.fc){
    out.font={color:hexARGB(s.fc)};
  }
  if(s.bg){out.fill={patternType:'solid',fgColor:hexARGB(s.bg)};}
  if(s.ha||s.va){out.alignment={horizontal:s.ha||'general',vertical:s.va==='top'?'top':s.va==='bottom'?'bottom':'center',wrapText:!!s.wrap}}
  else if(s.wrap){out.alignment={wrapText:true}}
  if(s.bd&&(s.bd.t||s.bd.b||s.bd.l||s.bd.r)){
    out.border={};
    if(s.bd.t)out.border.top={style:'thin',color:{rgb:'FF555555'}};
    if(s.bd.b)out.border.bottom={style:'thin',color:{rgb:'FF555555'}};
    if(s.bd.l)out.border.left={style:'thin',color:{rgb:'FF555555'}};
    if(s.bd.r)out.border.right={style:'thin',color:{rgb:'FF555555'}};
  }
  return out;
}
function hexARGB(hex){
  let h=String(hex||'').replace('#','');
  if(h.length===3)h=h.split('').map(c=>c+c).join('');
  if(h.length!==6)return{rgb:'FF'+h};
  return{argb:'FF'+h};
}
function xlsxStyleToInternal(s){
  const out={};
  if(!s)return out;
  if(s.font){
    if(s.font.b)out.b=true;
    if(s.font.i)out.i=true;
    if(s.font.u==='single'||s.font.u==='double')out.u=true;
    if(s.font.strike)out.st=true;
    if(s.font.name)out.ff=s.font.name;
    if(s.font.sz)out.fs=+s.font.sz;
    if(s.font.color){
      const c=s.font.color.rgb||s.font.color.argb||'000000';
      out.fc='#'+String(c).replace(/^FF/,'').slice(0,6);
    }
  }
  if(s.fill&&s.fill.fgColor){
    const c=s.fill.fgColor.rgb||s.fill.fgColor.argb||'FFFFFF';
    out.bg='#'+String(c).replace(/^FF/,'').slice(0,6);
  }
  if(s.alignment){
    if(s.alignment.horizontal)out.ha=s.alignment.horizontal;
    if(s.alignment.vertical)out.va=s.alignment.vertical;
    if(s.alignment.wrapText)out.wrap=true;
  }
  if(s.border){
    const bd={};
    if(s.border.top)bd.t=1;if(s.border.bottom)bd.b=1;if(s.border.left)bd.l=1;if(s.border.right)bd.r=1;
    if(Object.keys(bd).length)out.bd=bd;
  }
  if(s.numFmt){
    const nf=s.numFmt;
    if(nf.includes('%'))out.nf='pct:1';
    else if(nf.includes('¥')||nf.includes('"$'))out.nf='cur:¥:2';
    else if(/0\.0+|0,0\.+/.test(nf)){const d=(nf.split('.')[1]||'').length;out.nf='num:'+d}
    else out.nf='num:2';
  }
  return out;
}
function saveXLSX(){
  /* Electron：原生对话框；浏览器：anchor 下载 */
  if(window.excelmaster&&window.excelmaster.saveDialog){
    return window.excelmaster.saveDialog(WB.name+'.xlsx').then(async fp=>{
      if(!fp)return null;
      const xb=XLSX.utils.book_new();
      WB.sheets.forEach((s,idx)=>writeSheetToXLSX(xb,s,idx));
      const out=XLSX.write(xb,{type:'array',bookType:'xlsx',cellDates:true});
      const r=await window.excelmaster.saveToFile(fp,out);
      if(r&&r.ok){toast('已保存到 '+fp);return fp;}
      toast('保存失败：'+(r&&r.err||'未知错误'));
      return null;
    });
  }
  const xb=XLSX.utils.book_new();
  WB.sheets.forEach((s,idx)=>writeSheetToXLSX(xb,s,idx));
  XLSX.writeFile(xb,WB.name+'.xlsx');
  toast('已导出 xlsx（'+WB.sheets.length+' 个工作表）');
}
function writeSheetToXLSX(xb,s,idx){
  const nr=s.nr,nc=s.nc;
  const aoa=[];
  for(let r=0;r<nr;r++){
    const row=[];
    for(let c=0;c<nc;c++){
      const cell=s.cells[key(r,c)];let v='';
      if(cell){
        if(typeof cell.v==='number')v=cell.v;
        else if(typeof cell.v==='string'&&cell.v.startsWith('=')){row.push({f:cell.v.slice(1),t:'n'});continue}
        else v=cell.v;
      }
      row.push(v);
    }
    aoa.push(row);
  }
  const ws=XLSX.utils.aoa_to_sheet(aoa,{cellDates:true});
  for(let r=0;r<nr;r++)for(let c=0;c<nc;c++){
    const cell=s.cells[key(r,c)];
    if(cell&&typeof cell.v==='string'&&cell.v.startsWith('=')){
      const addr=XLSX.utils.encode_cell({r,c});
      const xc=ws[addr]||{};
      xc.f=cell.v.slice(1);
      try{
        const v=cellVal(r,c,idx);
        if(typeof v==='number'){xc.v=v;xc.t='n'}
        else if(isErr(v)){xc.w=errStr(v)}
        else{xc.v=String(v);xc.t=typeof v==='string'?'s':'n'}
      }catch(e){}
      ws[addr]=xc;
      const st=cellStyleToXLSX(cell.s);
      if(st)ws[addr].s=st;
    }else if(cell){
      const addr=XLSX.utils.encode_cell({r,c});
      if(ws[addr]){
        const st=cellStyleToXLSX(cell.s);
        if(st)ws[addr].s=st;
      }
    }
  }
  const cols=[];
  const cAll=Object.keys(s.colW).map(Number).sort((a,b)=>a-b);
  cAll.forEach(c=>{if(c<nc)cols[c]={wpx:s.colW[c]}});
  const hasCols=cols.some(Boolean);
  if(hasCols)ws['!cols']=cols.map(x=>x||{wpx:DEF_W});
  const rows=[];
  const rAll=Object.keys(s.rowH).map(Number).sort((a,b)=>a-b);
  rAll.forEach(r=>{if(r<nr)rows[r]={hpx:s.rowH[r]}});
  if(rows.some(Boolean))ws['!rows']=rows.map(x=>x||{hpx:DEF_H});
  if(s.freeze&&(s.freeze.r>=0||s.freeze.c>=0)){
    ws['!freeze']={xSplit:s.freeze.c>=0?s.freeze.c+1:0,ySplit:s.freeze.r>=0?s.freeze.r+1:0};
  }
  if(s.merges&&s.merges.length){
    ws['!merges']=s.merges.map(([r1,c1,r2,c2])=>XLSX.utils.encode_cell({r:r1,c:c1})+':'+XLSX.utils.encode_cell({r:r2,c:c2}));
  }
  XLSX.utils.book_append_sheet(xb,ws,s.name.slice(0,31));
}
function openXLSXFromBuffer(buf,filename){
  if(window.MX&&MX.plug){
    MX.plug.emit('fileOpen', filename, buf);
    if(window.MX._securityWarnings===undefined)window.MX._securityWarnings=0;
  }
  const xb=XLSX.read(buf,{type:'array',cellFormula:true,cellStyles:true,cellDates:true});
  const sheets=xb.SheetNames.map(name=>{
    const ws=xb.Sheets[name];const s=newSheet(name);
    if(!ws['!ref'])return s;
    const range=XLSX.utils.decode_range(ws['!ref']);
    for(let r=range.s.r;r<=range.e.r;r++)for(let c=range.s.c;c<=range.e.c;c++){
      const addr=XLSX.utils.encode_cell({r,c});
      const cell=ws[addr];if(!cell)continue;
      const entry={v:''};
      if(cell.f)entry.v='='+cell.f;
      else if(cell.v!==undefined&&cell.v!==null&&cell.v!=='')entry.v=cell.v;
      if(cell.r&&Array.isArray(cell.r)&&cell.r.length)entry.r=cell.r;   /* 富文本 runs 保留（只读渲染） */
      if(cell.s)entry.s=Object.assign(entry.s||{},xlsxStyleToInternal(cell.s));
      s.cells[key(r,c)]=entry;
    }
    if(ws['!cols'])ws['!cols'].forEach((col,i)=>{if(col&&col.wpx)s.colW[i]=col.wpx;else if(col&&col.width)s.colW[i]=col.width*7.5});
    if(ws['!rows'])ws['!rows'].forEach((row,i)=>{if(row&&row.hpx)s.rowH[i]=row.hpx});
    if(ws['!merges'])ws['!merges'].forEach(m=>{
      const ss=m.split(':');
      const a=XLSX.utils.decode_cell(ss[0]),b=XLSX.utils.decode_cell(ss[1]);
      s.merges.push([a.r,a.c,b.r,b.c]);
    });
    if(ws['!freeze']){
      const f=ws['!freeze'];
      s.freeze={r:f.ySplit?f.ySplit-1:-1,c:f.xSplit?f.xSplit-1:-1};
    }
    s.nr=Math.max(120,range.e.r+5);
    s.nc=Math.max(32,range.e.c+5);
    return s;
  });
  WB.name=filename.replace(/\.(xlsx|xls|xlsm|xlsb)$/i,'')||'工作簿1';
  WB.sheets=sheets;WB.active=0;WB.zoom=1;
  syncTitle();
  hfBuild();buildGrid();renderTabs();autosave();
  toast('已导入：'+sheets.length+' 个工作表，'+sheets.reduce((n,s)=>n+Object.keys(s.cells).length,0)+' 个单元格');
}
function openLocalXLSX(){
  if(window.excelmaster&&window.excelmaster.openDialog){
    window.excelmaster.openDialog().then(p=>{if(p)openXLSXFromBuffer(new Uint8Array(p.buf),p.name);});
    return;
  }
  const inp=document.createElement('input');inp.type='file';inp.accept='.xlsx,.xls,.xlsm,.xlsb';
  inp.onchange=e=>{const f=e.target.files[0];if(!f)return;
    const rd=new FileReader();
    rd.onload=()=>openXLSXFromBuffer(new Uint8Array(rd.result),f.name);
    rd.readAsArrayBuffer(f);
  };inp.click();
}

/* ---- CSV ---- */
function exportCSV(range){
  const s=SH();
  const r1=range?range.r1:0, r2=range?range.r2:(s.nr||120)-1;
  const c1=range?range.c1:0, c2=range?range.c2:(s.nc||32)-1;
  let out='';
  for(let r=r1;r<=r2;r++){
    if(isRowHidden(r))continue;
    const cols=[];
    for(let c=c1;c<=c2;c++){
      let v=cellVal(r,c);if(isErr(v))v=errStr(v);
      let x=fmtCell(getCell(r,c),v);
      if(x.includes(',')||x.includes('"')||x.includes('\n'))x='"'+x.replace(/"/g,'""')+'"';
      cols.push(x);
    }
    out+=cols.join(',')+'\n';
  }
  download((s.name||'sheet')+(range?'-选区':'')+'.csv','\ufeff'+out,'text/csv');
  toast(range?('选区 CSV 已导出（'+(r2-r1+1)+'×'+(c2-c1+1)+'）'):'CSV 已导出');
}
function importCSV(txt){
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();const s=SH();
  const rows=[];let row=[],cellv='',q=false;
  for(let i=0;i<txt.length;i++){
    const ch=txt[i];
    if(q){if(ch==='"'){if(txt[i+1]==='"'){cellv+='"';i++}else q=false}else cellv+=ch}
    else if(ch==='"')q=true;
    else if(ch===','){row.push(cellv);cellv=''}
    else if(ch==='\n'||ch==='\r'){if(ch==='\r'&&txt[i+1]==='\n')i++;row.push(cellv);rows.push(row);row=[];cellv=''}
    else cellv+=ch;
  }
  if(cellv!==''||row.length){row.push(cellv);rows.push(row)}
  /* CSV 公式注入防护（CVE-2018-10561 类 DDE 载荷）：命中即告警并以文本形式写入（前缀 '） */
  const danger=/(^\s*=)(cmd\||powershell\||DDE\(|Microsoft\.XMLHTTP|Microsoft\.XMLDOM|HYPERLINK\(|WEBSERVICE\()/i;
  let blocked=0;
  rows.forEach((cols,r)=>cols.forEach((v,c)=>{
    if(v==='')return;
    if(danger.test(v)){blocked++;v="'"+v;}
    const cell=ensureCell(r,c);cell.v=autoType(v);
  }));
  s.nr=Math.max(120,rows.length+5);
  hfBuild();buildGrid();autosave();
  toast('CSV 已导入 '+rows.length+' 行'+(blocked?(' · ⚠️ 已拦截 '+blocked+' 个危险公式（DDE/远程加载载荷，转为文本）'):''));
}
$('fileCSV').addEventListener('change',e=>{
  const f=e.target.files[0];if(!f)return;
  const rd=new FileReader();
  rd.onload=()=>{const s=newSheet(uniqueSheetName('导入数据'));WB.sheets.push(s);WB.active=WB.sheets.length-1;buildGrid();renderTabs();importCSV(rd.result)};
  rd.readAsText(f,'utf-8');e.target.value='';
});
$('fileOpen').addEventListener('change',e=>{
  const f=e.target.files[0];if(!f)return;
  if(/\.(xlsx|xls|xlsm|xlsb)$/i.test(f.name)){
    const rd=new FileReader();rd.onload=()=>openXLSXFromBuffer(new Uint8Array(rd.result),f.name);rd.readAsArrayBuffer(f);
  }else{
    const rd=new FileReader();rd.onload=()=>{
      try{const w=JSON.parse(rd.result);if(!w.sheets)throw 0;WB=w;WB.active=0;hfBuild();buildGrid();renderTabs();toast('已打开：'+WB.name)}
      catch(_){toast('文件格式错误')}
    };rd.readAsText(f);
  }
  e.target.value='';
});

/* ================= 自动保存 ================= */
let saveT=null,quotaWarned=false;
function autosave(){
  clearTimeout(saveT);
  saveT=setTimeout(()=>{
    const run=()=>{
      try{localStorage.setItem('excelmaster-autosave',JSON.stringify(WB))}
      catch(e){
        /* localStorage 通常 5MB 上限：大工作簿写失败时明确告警一次，不再静默吞掉 */
        if(!quotaWarned){
          quotaWarned=true;
          toast('⚠️ 自动保存失败（浏览器存储已满），请及时导出 xlsx/json 保存工作');
        }
      }
    };
    if(typeof requestIdleCallback==='function')requestIdleCallback(run,{timeout:3000});
    else setTimeout(run,0);
  },600);
}
function loadAuto(){
  try{
    const w=JSON.parse(localStorage.getItem('excelmaster-autosave'));
    if(w&&w.sheets&&w.sheets.length){WB=w;return true}
  }catch(_){}
  return false;
}

