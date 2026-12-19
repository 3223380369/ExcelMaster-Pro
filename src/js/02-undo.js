/* ================================================================
   ExcelMaster · 02-undo.js — 撤销与重做（双级快照：表级+全簿级）
   （由 build-split.py 从 index.html 拆分生成，勿手改行序；改 index.html 后重跑脚本）
   ================================================================ */
"use strict";
/* ================= 撤销/重做 =================
   双级快照：表级（单元格编辑，带表索引防止跨表错恢复）+ 全簿级（插表/删表等工作表结构操作） */
let undoStack=[],redoStack=[];
function snapshot(){
  const s=SH();
  return JSON.stringify({cells:s.cells,colW:s.colW,rowH:s.rowH,merges:s.merges,charts:s.charts,
    rowHid:s.rowHid,colHid:s.colHid,freeze:s.freeze,protect:s.protect,nr:s.nr,nc:s.nc,tabColor:s.tabColor});
}
function pushUndo(){
  undoStack.push({type:'sheet',idx:WB.active,data:snapshot()});
  if(undoStack.length>150)undoStack.shift();
  redoStack=[];
}
/* 工作表结构级操作（插表/删表/清空他表/新建工作簿）使用全簿快照，避免错表恢复 */
function pushUndoWB(){
  undoStack.push({type:'wb',data:JSON.stringify({name:WB.name,sheets:WB.sheets,active:WB.active,zoom:WB.zoom})});
  if(undoStack.length>150)undoStack.shift();
  redoStack=[];
}
function restoreSheet(json){
  const s=SH(),d=JSON.parse(json);
  const dimChanged=(s.nr||120)!==(d.nr||120)||(s.nc||32)!==(d.nc||32)
    ||JSON.stringify(s.merges||[])!==JSON.stringify(d.merges||[])
    ||JSON.stringify(s.freeze||{})!==JSON.stringify(d.freeze||{});
  s.cells=d.cells;s.colW=d.colW||{};s.rowH=d.rowH||{};s.merges=d.merges||[];
  s.charts=d.charts||[];s.rowHid=d.rowHid||{};s.colHid=d.colHid||{};
  s.freeze=d.freeze||{r:-1,c:-1};s.protect=d.protect||null;
  s.tabColor=d.tabColor||null;
  s.nr=d.nr||120;s.nc=d.nc||32;
  if(dimChanged)buildGrid();else refreshAll();
}
function restoreWB(json){
  const d=JSON.parse(json);
  WB={name:d.name||WB.name,sheets:d.sheets||[],active:clamp(d.active||0,0,(d.sheets||[]).length-1),zoom:d.zoom||1};
  buildGrid();renderTabs();
}
function doUndo(){
  if(!undoStack.length)return toast('没有可撤销的操作');
  const rec=undoStack.pop();
  if(rec.type==='wb'){
    redoStack.push({type:'wb',data:JSON.stringify({name:WB.name,sheets:WB.sheets,active:WB.active,zoom:WB.zoom})});
    restoreWB(rec.data);
  }else{
    /* 表级快照：按记录的表索引恢复，索引失效则放弃该记录继续回溯 */
    redoStack.push({type:'sheet',idx:WB.active,data:snapshot()});
    if(rec.idx<0||rec.idx>=WB.sheets.length)return doUndo();
    if(WB.active!==rec.idx){WB.active=rec.idx;buildGrid();renderTabs()}
    restoreSheet(rec.data);
  }
  hfBuild();autosave();
}
function doRedo(){
  if(!redoStack.length)return toast('没有可重做的操作');
  const rec=redoStack.pop();
  undoStack.push(rec);
  if(rec.type==='wb')restoreWB(rec.data);
  else{
    if(rec.idx<0||rec.idx>=WB.sheets.length)return doRedo();
    if(WB.active!==rec.idx){WB.active=rec.idx;buildGrid();renderTabs()}
    restoreSheet(rec.data);
  }
  hfBuild();autosave();
}

