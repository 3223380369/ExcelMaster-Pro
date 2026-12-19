/* ================================================================
   ExcelMaster · 04-edit.js — 编辑/键盘导航/鼠标交互/自动填充/行列宽高
   （由 build-split.py 从 index.html 拆分生成，勿手改行序；改 index.html 后重跑脚本）
   ================================================================ */
"use strict";
/* ================= 编辑（含工作表保护拦截） ================= */
let editing=false,editKey=null;
const ed=$('cellEditor');
function isProtected(){return !!SH().protect}
function startEdit(initial){
  if(isProtected()){toast('工作表已保护，无法编辑（审阅 → 保护工作表解除）');return}
  const td=tdMap[key(cur.r,cur.c)];if(!td)return;
  const cell=getCell(cur.r,cur.c),m=mergeAt(cur.r,cur.c);
  editing=true;editKey=key(cur.r,cur.c);
  const p=overlayPos(cur.r,cur.c);
  let w=p.w,h=p.h;
  if(m){w=0;h=0;for(let c=m[1];c<=m[3];c++)w+=colW(c);for(let r=m[0];r<=m[2];r++)h+=rowH(r)}
  ed.style.display='block';ed.style.left=p.x+'px';ed.style.top=p.y+'px';
  ed.style.width=Math.max(w,60)+'px';ed.style.height=h+'px';ed._h0=h;
  ed.value=initial!==undefined?initial:(cell?String(cell.v??''):'');
  ed.focus();ed.setSelectionRange(ed.value.length,ed.value.length);
  $('formulaInput').value=ed.value;
  updateStatus();
}
function commitEdit(move){
  if(!editing)return;
  const raw=ed.value;
  editing=false;ed.style.display='none';
  pushUndo();
  const cell=ensureCell(cur.r,cur.c);
  const prev=String(cell.v||'');
  cell.v=raw;
  /* 同步到 HF：数字串转数值，'=' 开头为公式 */
  let hv=raw;
  if(typeof raw==='string'&&/^-?\d+(\.\d+)?$/.test(raw.trim()))hv=Number(raw.trim());
  hfUpdateCell(WB.active,cur.r,cur.c,raw===''?null:hv);
  /* 含换行 → 自动开启换行样式 + 自动增高行（Excel 行为） */
  let heightChanged=false;
  if(typeof raw==='string'&&raw.includes('\n')){
    const cellE=ensureCell(cur.r,cur.c);
    if(!cellE.s)cellE.s={};
    if(!cellE.s.wrap){
      cellE.s.wrap=1;
      const lines=raw.split('\n').length;
      const needed=Math.max(rowH(cur.r),lines*19+6);
      if(needed>rowH(cur.r)){pushUndo();SH().rowH[cur.r]=needed;heightChanged=true}
    }
  }
  if(prev!==raw){refreshCell(cur.r,cur.c);refreshDependents()}
  else refreshCell(cur.r,cur.c);
  if(heightChanged)buildGrid();
  if(window.MX&&MX.plug) MX.plug.emit('cellChange', cur.r, cur.c, prev, raw);
  autosave();
  if(move==='down')moveSel(1,0);else if(move==='right')moveSel(0,1);else if(move==='up')moveSel(-1,0);
  updateNameBox();
}
function cancelEdit(){editing=false;ed.style.display='none';updateNameBox();updateStatus()}
ed.addEventListener('input',()=>{
  $('formulaInput').value=ed.value;
  /* 多行内容时编辑器自适应增高（行高 19px） */
  const lines=ed.value.split('\n').length;
  ed.style.height=Math.max(ed._h0||26,lines*19+4)+'px';
});
ed.addEventListener('keydown',e=>{
  if(e.key==='Enter'&&e.altKey){
    /* Alt+Enter 单元格内换行（Excel 语义） */
    e.preventDefault();
    const s=ed.selectionStart,en=ed.selectionEnd;
    ed.value=ed.value.slice(0,s)+'\n'+ed.value.slice(en);
    ed.selectionStart=ed.selectionEnd=s+1;
    ed.dispatchEvent(new Event('input'));
    return;
  }
  if(e.key==='Enter'){e.preventDefault();commitEdit(e.shiftKey?'up':'down')}
  else if(e.key==='Tab'){e.preventDefault();commitEdit();moveSel(0,e.shiftKey?-1:1)}
  else if(e.key==='Escape'){e.preventDefault();cancelEdit()}
});
$('formulaInput').addEventListener('focus',()=>{if(!editing)startEdit($('formulaInput').value)});
$('formulaInput').addEventListener('keydown',e=>{
  if(e.key==='Enter'){e.preventDefault();commitEdit('down')}
  else if(e.key==='Escape')cancelEdit();
  e.stopPropagation();
});
$('formulaInput').addEventListener('input',()=>{if(editing)ed.value=$('formulaInput').value});

/* ================= 键盘导航 ================= */
function nextVisibleRow(r,dir){
  let n=r+dir;
  while(n>=0&&n<=(SH().nr||120)-1&&isRowHidden(n))n+=dir;
  return clamp(n,0,MAXR);
}
function nextVisibleCol(c,dir){
  let n=c+dir;
  while(n>=0&&n<=(SH().nc||32)-1&&isColHidden(n))n+=dir;
  return clamp(n,0,MAXC);
}
function moveSel(dr,dc,extend=false){
  const nr=dr?nextVisibleRow(cur.r,dr):cur.r;
  const nc=dc?nextVisibleCol(cur.c,dc):cur.c;
  if(extend)setSel(sel.r1,sel.c1,nr,nc,false);
  else setSel(nr,nc,nr,nc);
  const p=overlayPos(nr,nc);if(p)scrollInto(p);
}
function scrollInto(p){
  const wrap=$('gridWrap');
  if(p.x<wrap.scrollLeft)wrap.scrollLeft=Math.max(0,p.x-80);
  if(p.y<wrap.scrollTop)wrap.scrollTop=Math.max(0,p.y-80);
  if(p.x+p.w>wrap.scrollLeft+wrap.clientWidth)wrap.scrollLeft=p.x+p.w-wrap.clientWidth+20;
  if(p.y+p.h>wrap.scrollTop+wrap.clientHeight)wrap.scrollTop=p.y+p.h-wrap.clientHeight+20;
}
document.addEventListener('keydown',e=>{
  if(modalOpen())return;
  if(editing)return;
  const ctrl=e.ctrlKey||e.metaKey;
  if(ctrl&&e.key.toLowerCase()==='z'){e.preventDefault();return doUndo()}
  if(ctrl&&e.key.toLowerCase()==='y'){e.preventDefault();return doRedo()}
  if(ctrl&&e.key.toLowerCase()==='a'){e.preventDefault();return setSel(0,0,SH().nr-1,SH().nc-1)}
  if(ctrl&&e.key.toLowerCase()==='g'){e.preventDefault();$('nameBox').focus();$('nameBox').select();return}
  if(ctrl&&e.key.toLowerCase()==='f'){e.preventDefault();return openModal('modalFind')}
  if(ctrl&&e.key.toLowerCase()==='s'){e.preventDefault();return saveXLSX()}
  if(ctrl&&e.key.toLowerCase()==='o'){e.preventDefault();return openLocalXLSX()}
  if(ctrl&&e.key.toLowerCase()==='b'){e.preventDefault();return toggleStyle('b')}
  if(ctrl&&e.key.toLowerCase()==='i'){e.preventDefault();return toggleStyle('i')}
  if(ctrl&&e.key.toLowerCase()==='u'){e.preventDefault();return toggleStyle('u')}
  if(ctrl&&e.key===';'){e.preventDefault();return insertTodayDate()}
  if(ctrl&&e.key==='1'){e.preventDefault();return openFormatDialog()}
/* Ctrl+; 插入今天日期（Excel 语义） */
function insertTodayDate(){
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();
  const cell=ensureCell(cur.r,cur.c);
  const p=x=>String(x).padStart(2,'0');
  const d=new Date();
  cell.v=d.getFullYear()+'-'+p(d.getMonth()+1)+'-'+p(d.getDate());
  hfUpdateCell(WB.active,cur.r,cur.c,cell.v);
  refreshCell(cur.r,cur.c);autosave();
  toast('已插入今天日期：'+cell.v);
}
  if(ctrl&&e.shiftKey&&e.key.toLowerCase()==='v'){e.preventDefault();return openChartModal()}
  switch(e.key){
    case 'ArrowUp':e.preventDefault();moveSel(-1,0,e.shiftKey);break;
    case 'ArrowDown':e.preventDefault();moveSel(1,0,e.shiftKey);break;
    case 'ArrowLeft':e.preventDefault();moveSel(0,-1,e.shiftKey);break;
    case 'ArrowRight':e.preventDefault();moveSel(0,1,e.shiftKey);break;
    case 'Tab':e.preventDefault();moveSel(0,e.shiftKey?-1:1);break;
    case 'Enter':e.preventDefault();moveSel(e.shiftKey?-1:1,0);break;
    case 'Home':e.preventDefault();setSel(cur.r,0,cur.r,0);break;
    case 'PageDown':e.preventDefault();moveSel(20,0,e.shiftKey);break;
    case 'PageUp':e.preventDefault();moveSel(-20,0,e.shiftKey);break;
    case 'F2':e.preventDefault();startEdit();break;
    case 'Delete':case 'Backspace':e.preventDefault();clearSelection();break;
    default:
      if(e.key.length===1&&!ctrl&&!e.altKey){startEdit(e.key);e.preventDefault()}
  }
});

/* ================= 网格鼠标交互 ================= */
$('grid').addEventListener('mousedown',e=>{
  const res=e.target.closest('.colRes,.rowRes');
  if(res){return startResize(res,e)}
  const th=e.target.closest('thead th[data-c]');
  if(th){const c=+th.dataset.c;setSel(0,c,nextVisibleRow(SH().nr-1,-1),c);selecting=true;e.preventDefault();return}
  const rh=e.target.closest('.rowhead');
  if(rh){const r=+rh.dataset.r;setSel(r,0,r,nextVisibleCol(SH().nc-1,-1));selecting=true;e.preventDefault();return}
  const td=e.target.closest('td');
  if(!td)return;
  const r=+td.dataset.r,c=+td.dataset.c;
  const m=mergeAt(r,c);
  const rr=m?m[0]:r,cc=m?m[1]:c;
  if(e.shiftKey){setSel(sel.r1,sel.c1,rr,cc,false)}
  else{setSel(rr,cc,rr,cc);selecting=true}
});
document.addEventListener('mousemove',e=>{
  if(selecting){
    const td=document.elementFromPoint(e.clientX,e.clientY)?.closest('td');
    if(td&&td.dataset.r!==undefined&&td.closest('#grid')){
      const r=+td.dataset.r,c=+td.dataset.c,m=mergeAt(r,c);
      setSel(sel.r1,sel.c1,m?m[0]:r,m?m[1]:c,false);
    }
    e.preventDefault();return;
  }
  if(filling)doFillMove(e);
});
document.addEventListener('mouseup',()=>{if(selecting)selecting=false;if(filling){filling=false;doFillApply()}stopResize()});
$('grid').addEventListener('dblclick',e=>{const td=e.target.closest('td');if(td&&td.dataset.r!==undefined)startEdit()});
$('fillHandle').addEventListener('mousedown',e=>{e.preventDefault();e.stopPropagation();filling=true;fillOrig={r1:sel.r1,c1:sel.c1,r2:sel.r2,c2:sel.c2};fillTarget=null});

/* ================= 自动填充 ================= */
let fillOrig=null,fillTarget=null;
function shiftRefs(f,dr,dc){
  if(typeof f!=='string'||!f.startsWith('='))return f;
  return f.replace(/(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/g,(m,d1,cl,d2,rn)=>{
    if(d1&&d2)return m;
    return (d1?d1:'')+colName(colIdx(cl)+(d2?0:dc))+(d2?d2:'')+(rn.replace('$','')*1+(d1?0:dr));
  });
}
function doFillMove(e){
  const td=document.elementFromPoint(e.clientX,e.clientY)?.closest('td');
  if(!td||td.dataset.r===undefined)return;
  const r=+td.dataset.r,c=+td.dataset.c,o=fillOrig;
  if(r>=Math.min(o.r1,r)&&r<=Math.max(o.r1,r)&&c>=Math.min(o.c1,c)&&c<=Math.max(o.c1,c)){fillTarget=null;return}
  fillTarget={r,c};
  const p=overlayPos(o.r1,o.c1),q=overlayPos(o.r2,o.c2);
  if(!p||!q)return;
  let x1=p.x,y1=p.y,x2=q.x+q.w,y2=q.y+q.h;
  if(r>o.r2){const t=overlayPos(r,o.c2);if(t)y2=t.y+rowH(r)}
  if(r<o.r1){const t=overlayPos(r,o.c2);if(t)y1=t.y}
  if(c>o.c2){const t=overlayPos(o.r2,c);if(t)x2=t.x+colW(c)}
  if(c<o.c1){const t=overlayPos(o.r2,c);if(t)x1=t.x}
  Object.assign($('copyGhost').style,{display:'block',left:x1-1+'px',top:y1-1+'px',width:x2-x1+2+'px',height:y2-y1+2+'px'});
}
function doFillApply(){
  $('copyGhost').style.display='none';
  if(!fillTarget)return;
  if(isProtected()){toast('工作表已保护');return}
  const o=fillOrig,t=fillTarget;
  pushUndo();
  const vert=t.r<o.r1||t.r>o.r2;
  if(vert){
    const down=t.r>o.r2,srcRows=o.r2-o.r1+1;
    for(const c of colsRange(o.c1,o.c2)){
      const a=getCell(o.r2,c),b=getCell(o.r2-1,c);
      let step=null;
      if(a&&b&&typeof a.v==='number'&&typeof b.v==='number')step=a.v-b.v;
      const from=down?o.r2+1:o.r1-1,to=t.r;
      for(let r=from;down?r<=to:r>=to;down?r++:r--){
        const src=getCell(o.r1+(Math.abs(r-o.r1)%srcRows),c);
        const cell=ensureCell(r,c);
        if(src&&src.v!==''&&src.v!==undefined){
          if(typeof src.v==='number'){
            if(step===null)step=1;
            const edge=down?getCell(o.r2,c):getCell(o.r1,c);
            const dv=edge&&typeof edge.v==='number'?edge.v:src.v;
            cell.v=dv+step*(down?Math.abs(r-o.r2):Math.abs(r-o.r1));
          }else if(typeof src.v==='string'&&src.v.startsWith('=')){
            cell.v=shiftRefs(src.v,down?r-o.r2:r-o.r1,0);
          }else cell.v=src.v;
          if(src.s)cell.s=JSON.parse(JSON.stringify(src.s));
        }else{cell.v='';delete cell.s}
      }
    }
  }else{
    const right=t.c>o.c2,srcCols=o.c2-o.c1+1;
    for(const r of rowsRange(o.r1,o.r2)){
      const a=getCell(r,o.c2),b=getCell(r,o.c2-1);
      let step=null;
      if(a&&b&&typeof a.v==='number'&&typeof b.v==='number')step=a.v-b.v;
      const from=right?o.c2+1:o.c1-1,to=t.c;
      for(let c=from;right?c<=to:c>=to;right?c++:c--){
        const src=getCell(r,o.c1+(Math.abs(c-o.c1)%srcCols));
        const cell=ensureCell(r,c);
        if(src&&src.v!==''&&src.v!==undefined){
          if(typeof src.v==='number'){
            if(step===null)step=1;
            const edge=right?getCell(r,o.c2):getCell(r,o.c1);
            const dv=edge&&typeof edge.v==='number'?edge.v:src.v;
            cell.v=dv+step*(right?Math.abs(c-o.c2):Math.abs(c-o.c1));
          }else if(typeof src.v==='string'&&src.v.startsWith('=')){
            cell.v=shiftRefs(src.v,0,right?c-o.c2:c-o.c1);
          }else cell.v=src.v;
          if(src.s)cell.s=JSON.parse(JSON.stringify(src.s));
        }else{cell.v='';delete cell.s}
      }
    }
  }
  hfBuild();
  setSel(Math.min(o.r1,t.r),Math.min(o.c1,t.c),Math.max(o.r2,t.r),Math.max(o.c2,t.c));
  recalcAll();autosave();
}
function*colsRange(a,b){for(let c=a;c<=b;c++)yield c}
function*rowsRange(a,b){for(let r=a;r<=b;r++)yield r}

/* ================= 行列宽高调整 ================= */
let resizeState=null;
function startResize(el,e){
  const th=el.parentElement;
  const isCol=el.classList.contains('colRes');
  resizeState={isCol,th,startX:e.clientX,startY:e.clientY,size:isCol?th.offsetWidth:th.offsetHeight,
    c:isCol?+th.dataset.c:0,r:isCol?0:+th.dataset.r};
  e.preventDefault();e.stopPropagation();
}
function stopResize(){
  if(!resizeState)return;
  pushUndo();
  const s=resizeState;resizeState=null;
  if(s.isCol){SH().colW[s.c]=Math.max(30,s.size)}
  else{SH().rowH[s.r]=Math.max(18,s.size)}
  buildGrid();autosave();
}
document.addEventListener('mousemove',e=>{
  if(!resizeState)return;
  const s=resizeState;
  if(s.isCol){const w=Math.max(30,s.size+e.clientX-s.startX);document.querySelectorAll('#grid colgroup col')[s.c+1].style.width=w+'px'}
  else{const h=Math.max(18,s.size+e.clientY-s.startY);const tr=document.querySelector(`#grid tbody tr:nth-child(${s.r+1})`);if(tr)tr.style.height=h+'px'}
});

