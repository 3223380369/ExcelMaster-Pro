/* ================================================================
   ExcelMaster · 05-clipboard.js — 复制粘贴/格式刷/样式/行列操作/排序/查找替换
   （由 build-split.py 从 index.html 拆分生成，勿手改行序；改 index.html 后重跑脚本）
   ================================================================ */
"use strict";
/* ================= 复制/剪切/粘贴 + 格式刷 ================= */
let clip=null,copyCut=false;
/* ================= 选择性粘贴（Excel 语义：仅数值/仅格式/转置） ================= */
function pasteValues(){
  if(!clip){toast('剪贴板为空，请先复制');return}
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();
  const rows=clip.r2-clip.r1+1,cols=clip.c2-clip.c1+1;
  for(let i=0;i<rows;i++)for(let j=0;j<cols;j++){
    const v=cellVal(clip.r1+i,clip.c1+j);        /* 公式取引擎计算值 */
    const cell=ensureCell(sel.r1+i,sel.c1+j);
    cell.v=isErr(v)?errStr(v):(v===''?'':v);
    delete cell.s;                                /* 仅数值：不携带样式 */
  }
  setSel(sel.r1,sel.c1,sel.r1+rows-1,sel.c1+cols-1);
  hfBuild();recalcAll();autosave();
  toast('已粘贴为数值（'+rows+'×'+cols+'，公式转为计算值）');
}
function pasteFormats(){
  if(!clip){toast('剪贴板为空，请先复制');return}
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();
  const rows=clip.r2-clip.r1+1,cols=clip.c2-clip.c1+1;
  for(let i=0;i<rows;i++)for(let j=0;j<cols;j++){
    const src=getCell(clip.r1+i,clip.c1+j);
    const cell=ensureCell(sel.r1+i,sel.c1+j);
    if(src&&src.s)cell.s=JSON.parse(JSON.stringify(src.s));else delete cell.s;
    /* 仅格式：值保持不变 */
  }
  recalcAll();autosave();
  toast('已粘贴格式（值保持不变）');
}
function pasteTranspose(){
  if(!clip){toast('剪贴板为空，请先复制');return}
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();
  const rows=clip.r2-clip.r1+1,cols=clip.c2-clip.c1+1;
  for(let i=0;i<rows;i++)for(let j=0;j<cols;j++){
    const src=getCell(clip.r1+i,clip.c1+j);
    const cell=ensureCell(sel.r1+j,sel.c1+i);     /* 行列互换 */
    let v=src?cellVal(clip.r1+i,clip.c1+j):'';    /* 转置后引用必然错位：公式转为值（与 Excel 一致） */
    cell.v=isErr(v)?errStr(v):(v===''?'':v);
    if(src&&src.s)cell.s=JSON.parse(JSON.stringify(src.s));else delete cell.s;
  }
  hfBuild();recalcAll();autosave();
  setSel(sel.r1,sel.c1,sel.r1+cols-1,sel.c1+rows-1);
  toast('已粘贴并转置（'+rows+'×'+cols+' → '+cols+'×'+rows+'，公式转为值）');
}
function rangeTSV(r1,c1,r2,c2){
  const rows=[];
  for(let r=r1;r<=r2;r++){
    const cols=[];
    for(let c=c1;c<=c2;c++){
      const cell=getCell(r,c);let v=cellVal(r,c);
      if(isErr(v))v=errStr(v);
      const s=String(v??'');
      cols.push(s.includes('\t')||s.includes('\n')?'"'+s.replace(/"/g,'""')+'"':s);
    }
    rows.push(cols.join('\t'));
  }
  return rows.join('\n');
}
let painterSrc=null,painterSticky=false;   /* 格式刷来源样式；双击按钮=连续应用模式 */
function formatPainter(){
  const src=getCell(cur.r,cur.c);
  if(!src||!src.s){toast('当前单元格无格式可刷');return}
  painterSrc=JSON.parse(JSON.stringify(src.s));
  painterSticky=false;
  toast('格式已拾取，点击目标区域应用（双击按钮=连续应用，Esc 退出）');
  document.body.style.cursor='crosshair';
}
function formatPainterSticky(){
  const src=getCell(cur.r,cur.c);
  if(!src||!src.s){toast('当前单元格无格式可刷');return}
  painterSrc=JSON.parse(JSON.stringify(src.s));
  painterSticky=true;
  toast('连续应用模式：点击多个目标区域持续刷格式（Esc 退出）');
  document.body.style.cursor='crosshair';
}
function applyPainter(){
  if(!painterSrc)return;
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();
  for(let r=sel.r1;r<=sel.r2;r++)for(let c=sel.c1;c<=sel.c2;c++){
    const cell=ensureCell(r,c);
    cell.s=JSON.parse(JSON.stringify(painterSrc));
  }
  recalcAll();autosave();
  if(painterSticky){
    toast('已应用（连续模式，可继续刷其他区域）');
  }else{
    painterSrc=null;
    document.body.style.cursor='';
    toast('格式已应用');
  }
}
document.addEventListener('keydown',e=>{
  if(e.key==='Escape'&&painterSrc){painterSrc=null;painterSticky=false;document.body.style.cursor='';toast('格式刷已退出')}
});

document.addEventListener('copy',e=>{
  if(editing||modalOpen())return;
  const tsv=rangeTSV(sel.r1,sel.c1,sel.r2,sel.c2);
  clip={r1:sel.r1,c1:sel.c1,r2:sel.r2,c2:sel.c2,tsv};copyCut=false;
  e.clipboardData.setData('text/plain',tsv);
  e.preventDefault();
  const p=overlayPos(sel.r1,sel.c1),q=overlayPos(sel.r2,sel.c2);
  if(p&&q)Object.assign($('copyGhost').style,{display:'block',left:p.x-1+'px',top:p.y-1+'px',width:q.x+q.w-p.x+2+'px',height:q.y+q.h-p.y+2+'px'});
  setTimeout(()=>$('copyGhost').style.display='none',900);
  toast('已复制 '+tsv.split('\n').length+'×'+tsv.split('\n')[0].split('\t').length);
});
document.addEventListener('cut',e=>{
  if(editing||modalOpen())return;
  if(isProtected()){toast('工作表已保护');return}
  const tsv=rangeTSV(sel.r1,sel.c1,sel.r2,sel.c2);
  clip={r1:sel.r1,c1:sel.c1,r2:sel.r2,c2:sel.c2,tsv};copyCut=true;
  e.clipboardData.setData('text/plain',tsv);e.preventDefault();
  pushUndo();clearSelection(true);autosave();toast('已剪切');
});
document.addEventListener('paste',e=>{
  if(editing||modalOpen())return;
  if(isProtected()){toast('工作表已保护');return}
  const txt=e.clipboardData.getData('text/plain');
  if(!txt)return;
  e.preventDefault();
  pushUndo();
  if(clip&&clip.tsv===txt){
    const rows=txt.split('\n').map(l=>l.split('\t'));
    for(let i=0;i<rows.length;i++)for(let j=0;j<rows[i].length;j++){
      const src=getCell(clip.r1+i,clip.c1+j),dst=ensureCell(sel.r1+i,sel.c1+j);
      dst.v=src?src.v:'';if(src&&src.s)dst.s=JSON.parse(JSON.stringify(src.s));else delete dst.s;
    }
    if(copyCut){
      for(let r=clip.r1;r<=clip.r2;r++)for(let c=clip.c1;c<=clip.c2;c++){
        if(r>=sel.r1&&r<sel.r1+rows.length&&c>=sel.c1&&c<sel.c1+rows[0].length)continue;
        const cell=getCell(r,c);if(cell){cell.v='';delete cell.s}
      }
      copyCut=false;
    }
  }else{
    const rows=txt.replace(/\r\n/g,'\n').replace(/\r/g,'\n').split('\n');
    for(let i=0;i<rows.length;i++){if(rows[i]==='')continue;
      let cols=rows[i].split('\t');
      if(cols.length===1&&cols[0].includes(',')&&!cols[0].startsWith('"'))cols=cols[0].split(',');
      for(let j=0;j<cols.length;j++){
        let w=cols[j];
        if(/^".*"$/.test(w))w=w.slice(1,-1).replace(/""/g,'"');
        const cell=ensureCell(sel.r1+i,sel.c1+j);
        cell.v=autoType(w);delete cell.s;
      }
    }
  }
  hfBuild();recalcAll();autosave();
});
function autoType(v){
  const t=String(v).trim();
  if(t==='')return '';
  if(/^-?\d+(\.\d+)?$/.test(t))return Number(t);
  if(/^-?¥[\d,]+(\.\d+)?$/.test(t))return Number(t.replace(/[¥,]/g,''));
  if(/^\d{4}-\d{1,2}-\d{1,2}$/.test(t))return t;
  return v;
}
function clearSelection(keepStyle){
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();
  for(let r=sel.r1;r<=sel.r2;r++)for(let c=sel.c1;c<=sel.c2;c++){
    const m=mergeAt(r,c);
    if(m&&(m[0]!==r||m[1]!==c))continue;
    const cell=getCell(r,c);
    if(cell){cell.v='';if(!keepStyle)delete cell.s}
  }
  hfBuild();recalcAll();autosave();
}

/* 格式刷：formatPainter/formatPainterSticky/applyPainter 见复制区段前的新版实现 */
document.addEventListener('mousedown',e=>{
  if(painterSrc&&e.target.closest('#grid td')){setTimeout(applyPainter,0)}
});

/* ================= 样式操作 ================= */
function selStyle(fn){
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();
  for(let r=sel.r1;r<=sel.r2;r++)for(let c=sel.c1;c<=sel.c2;c++){
    const m=mergeAt(r,c);
    if(m&&(m[0]!==r||m[1]!==c))continue;
    const cell=ensureCell(r,c);
    if(!cell.s)cell.s={};
    fn(cell.s,r,c);
    if(!Object.keys(cell.s).length)delete cell.s;
  }
  recalcAll();autosave();
}
function toggleStyle(prop){selStyle(s=>s[prop]=!s[prop])}
function selSetStyle(k,v){selStyle(s=>{if(v===null)delete s[k];else s[k]=v})}
function applyBorders(mode){
  selStyle(s=>{delete s.bd});
  if(mode!=='none'){
    selStyle((s,r,c)=>{
      const t=mode==='all'||mode==='outer'||r===sel.r1,bo=mode==='all'||mode==='outer'||r===sel.r2,
            l=mode==='all'||mode==='outer'||c===sel.c1,rg=mode==='all'||mode==='outer'||c===sel.c2;
      if(t)s.bd=s.bd||{},s.bd.t=1;if(bo)s.bd=s.bd||{},s.bd.b=1;
      if(l)s.bd=s.bd||{},s.bd.l=1;if(rg)s.bd=s.bd||{},s.bd.r=1;
    });
  }
  recalcAll();autosave();
}
function toggleMerge(){
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();const s=SH();
  const ex=s.merges.find(m=>m[0]===sel.r1&&m[1]===sel.c1&&m[2]===sel.r2&&m[3]===sel.c2);
  if(ex){s.merges.splice(s.merges.indexOf(ex),1)}
  else if(sel.r1!==sel.r2||sel.c1!==sel.c2){
    s.merges.push([sel.r1,sel.c1,sel.r2,sel.c2]);
    const cell=ensureCell(sel.r1,sel.c1);if(!cell.s)cell.s={};cell.s.ha='center';
  }
  buildGrid();autosave();
}

/* ================= 插入/删除行列（同步 HF） ================= */
function shiftRC(axis,index,count){
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();const s=SH();
  const newCells={};
  for(const k in s.cells){
    let[r,c]=k.split(',').map(Number);
    if(axis==='row'&&r>=index)r+=count;
    if(axis==='col'&&c>=index)c+=count;
    if(r<=MAXR&&c<=MAXC)newCells[key(r,c)]=s.cells[k];
  }
  s.cells=newCells;
  s.merges=s.merges.map(([r1,c1,r2,c2])=>{
    let m=[r1,c1,r2,c2].slice();
    if(axis==='row'){if(r1>=index)m[0]+=count;if(r2>=index)m[2]+=count}
    else{if(c1>=index)m[1]+=count;if(c2>=index)m[3]+=count}
    if(m[0]===m[2]&&m[1]===m[3])return null;
    return m;
  }).filter(Boolean);
  /* 隐藏映射与冻结偏移同步 */
  shiftHidMap(axis==='row'?s.rowHid:s.colHid,index,count);
  if(s.freeze){
    if(axis==='row'&&s.freeze.r>=index)s.freeze.r+=count;
    if(axis==='col'&&s.freeze.c>=index)s.freeze.c+=count;
  }
  const dims=axis==='row'?s.rowH:s.colW;
  const newDims={};
  for(const k in dims){let i=+k;if(i>=index)i+=count;newDims[i]=dims[k]}
  if(axis==='row'){s.rowH=newDims;s.nr+=count}else{s.colW=newDims;s.nc+=count}
  hfBuild();buildGrid();autosave();
}
function shiftHidMap(map,index,count){
  const out={};
  for(const k in map){let i=+k;if(i>=index)i+=count;out[i]=map[k]}
  const keys=Object.keys(map);for(const k of keys)delete map[k];
  Object.assign(map,out);
}
function delRC(axis,index,count){
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();const s=SH();
  const newCells={};
  for(const k in s.cells){
    let[r,c]=k.split(',').map(Number);
    const p=axis==='row'?r:c;
    if(p<index){newCells[key(r,c)]=s.cells[k]}
    else if(p>=index+count){if(axis==='row')r-=count;else c-=count;newCells[key(r,c)]=s.cells[k]}
  }
  s.cells=newCells;
  s.merges=s.merges.map(m=>{
    let[r1,c1,r2,c2]=m.slice();
    if(axis==='row'){r1=r1>=index?Math.max(index,r1-count):r1;r2=r2>=index?r2-count:r2}
    else{c1=c1>=index?Math.max(index,c1-count):c1;c2=c2>=index?c2-count:c2}
    if(r1>r2)r2=r1;if(c1>c2)c2=c1;
    if(r1===r2&&c1===c2)return null;return[r1,c1,r2,c2];
  }).filter(Boolean);
  delHidMap(axis==='row'?s.rowHid:s.colHid,index,count);
  if(s.freeze){
    if(axis==='row'&&s.freeze.r>=index+count)s.freeze.r-=count;
    if(axis==='col'&&s.freeze.c>=index+count)s.freeze.c-=count;
  }
  const dims=axis==='row'?s.rowH:s.colW;
  const newDims={};
  for(const k in dims){
    let i=+k;
    if(i<index)newDims[i]=dims[k];
    else if(i>=index+count)newDims[i-count]=dims[k];
  }
  if(axis==='row'){s.rowH=newDims;s.nr=Math.max(120,s.nr-count)}else{s.colW=newDims;s.nc=Math.max(32,s.nc-count)}
  hfBuild();buildGrid();autosave();
}
function delHidMap(map,index,count){
  const out={};
  for(const k in map){
    let i=+k;
    if(i<index)out[i]=map[k];
    else if(i>=index+count)out[i-count]=map[k];
  }
  const keys=Object.keys(map);for(const k of keys)delete map[k];
  Object.assign(map,out);
}

/* ================= 排序（多级排序：选区各列从左到右为主键到次键） ================= */
function sortSel(dir){
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();const s=SH();
  const r1=sel.r1,c1=sel.c1,c2=sel.c2,r2=sel.r2;
  const rows=[];
  for(let r=r1;r<=r2;r++){
    const row={};
    for(let c=c1;c<=c2;c++){const cell=getCell(r,c);row[c]=cell?{v:cell.v,s:cell.s}:null}
    /* 预计算每列排序键（公式取引擎计算值），从左到右构成多级键 */
    const keys=[];
    for(let c=c1;c<=c2;c++){
      const raw=cellVal(r,c);
      const num=typeof raw==='number'?raw:(Number(String(raw).replace(/[¥,]/g,''))||NaN);
      keys.push({num:isNaN(num)?null:num, str:String(raw??'').toLowerCase()});
    }
    rows.push({row,keys});
  }
  rows.sort((a,b)=>{
    for(let i=0;i<a.keys.length;i++){
      const ka=a.keys[i],kb=b.keys[i];
      if(ka.num!==null&&kb.num!==null){
        if(ka.num!==kb.num)return dir*(ka.num-kb.num);
      }else if(ka.num!==null)return -dir;
      else if(kb.num!==null)return dir;
      else if(ka.str!==kb.str)return dir*(ka.str<kb.str?-1:ka.str>kb.str?1:0);
    }
    return 0;
  });
  rows.forEach((row,i)=>{
    for(let c=c1;c<=c2;c++){
      const k=key(r1+i,c);
      if(row.row[c]){s.cells[k]={v:row.row[c].v};if(row.row[c].s)s.cells[k].s=row.row[c].s}
      else delete s.cells[k];
    }
  });
  hfBuild();recalcAll();autosave();toast('排序完成（多级键：'+(c2-c1+1)+' 列）');
}

/* ================= 查找替换（支持跨工作表） ================= */
let findPos={sheet:0,r:0,c:0};
function findNext(){
  const what=$('findWhat').value;if(!what){$('findMsg').textContent='请输入查找内容';return}
  const cs=$('findCase').checked,wo=$('findWhole').checked,all=$('findAllSheets').checked;
  const sheetStart=all?0:WB.active;
  const sheetEnd=all?WB.sheets.length-1:WB.active;
  for(let si=sheetStart;si<=sheetEnd;si++){
    const s=WB.sheets[si];
    for(let n=0;n<s.nr*s.nc;n++){
      let r=(si===findPos.sheet?findPos.r:0),c=(si===findPos.sheet?findPos.c:0);
      c++;if(c>=s.nc){c=0;r++;if(r>=s.nr)r=0}
      if(si===findPos.sheet)findPos={sheet:si,r,c};else findPos={sheet:si,r,c};
      const cell=s.cells[key(r,c)];
      let v=cell?String(cell.v??''):'';
      if(wo&&v!==what)continue;
      const hit=cs?v.includes(what):v.toLowerCase().includes(what.toLowerCase());
      if(hit){
        if(si!==WB.active){WB.active=si;buildGrid();renderTabs()}
        gotoCell(r,c);
        $('findMsg').textContent=`找到：[${s.name}] ${refStr(r,c)}`;
        return;
      }
    }
  }
  $('findMsg').textContent='未找到匹配内容';
}
/* 查找全部：结果列表（点击跳转） */
function findAll(){
  const what=$('findWhat').value;
  if(!what){$('findMsg').textContent='请输入查找内容';return}
  const cs=$('findCase').checked,wo=$('findWhole').checked,all=$('findAllSheets').checked;
  const targets=all?WB.sheets.map((s,i)=>({s,i})).filter(x=>!x.s.protect):[{s:SH(),i:WB.active}];
  const list=[];
  targets.forEach(({s,i})=>{
    for(let r=0;r<s.nr;r++)for(let c=0;c<s.nc;c++){
      const cell=s.cells[key(r,c)];
      const v=cell?String(cell.v??''):'';
      if(!v)continue;
      const hit=wo?v===what:(cs?v.includes(what):v.toLowerCase().includes(what.toLowerCase()));
      if(hit)list.push({i,name:s.name,r,c,v});
      if(list.length>=500)return;
    }
  });
  const box=$('findList');
  if(!list.length){box.style.display='none';$('findMsg').textContent='未找到匹配内容';return}
  $('findMsg').textContent=`共 ${list.length} 处匹配${list.length>=500?'（仅显示前 500）':''}，点击跳转：`;
  box.style.display='block';
  box.innerHTML=list.map((x,n)=>`<div class="fitem" data-n="${n}" style="padding:3px 10px;cursor:pointer;border-bottom:1px solid #f0f3f6">`+
    `<b style="color:#1a5fb4">[${esc(x.name)}] ${refStr(x.r,x.c)}</b> : ${esc(x.v.length>60?x.v.slice(0,60)+'…':x.v)}</div>`).join('');
  box.querySelectorAll('.fitem').forEach(el=>{
    el.addEventListener('click',()=>{
      const x=list[+el.dataset.n];
      if(x.i!==WB.active){WB.active=x.i;buildGrid();renderTabs()}
      gotoCell(x.r,x.c);
    });
    el.addEventListener('mouseenter',()=>el.style.background='#e8f1fb');
    el.addEventListener('mouseleave',()=>el.style.background='');
  });
}
$('btnFindAll').addEventListener('click',findAll);
function replaceAll(){
  const what=$('findWhat').value,rep=$('repWhat').value;
  if(!what)return $('findMsg').textContent='请输入查找内容';
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();
  const cs=$('findCase').checked,all=$('findAllSheets').checked;
  let n=0;
  const rx=new RegExp(what.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),cs?'g':'gi');
  const targets=all?WB.sheets:[SH()];
  for(const s of targets){
    for(const k in s.cells){
      const v=String(s.cells[k].v??'');
      if(v&&(cs?v.includes(what):v.toLowerCase().includes(what.toLowerCase()))){
        s.cells[k].v=v.replace(rx,rep);n++;
      }
    }
  }
  hfBuild();recalcAll();autosave();$('findMsg').textContent=`共替换 ${n} 处`;
}

