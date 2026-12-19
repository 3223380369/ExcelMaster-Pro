/* ================================================================
   ExcelMaster · 01-core.js — 核心：文件头/HyperFormula 引擎桥/工作簿模型
   （由 build-split.py 从 index.html 拆分生成，勿手改行序；改 index.html 后重跑脚本）
   ================================================================ */
"use strict";
/* ================================================================
   卓越表格 ExcelMaster · Pro —— Excel/WPS 级离线表格应用
   引擎：HyperFormula v3.4 · IO：SheetJS xlsx · 图表：ECharts
   相对基线的增强：冻结窗格/格式刷/行列隐藏/打印设置/工作表保护/
   跨表查找/统一 ECharts 图表（修复双弹窗冲突）/SUBTOTAL
   ================================================================ */
const HF = HyperFormula;
const DEF_W=88, DEF_H=26, MAXR=1000, MAXC=200;
const $=id=>document.getElementById(id);
const colName=n=>{let s='';n++;while(n>0){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26)}return s};
const colIdx=s=>{let n=0;for(const ch of s.toUpperCase())n=n*26+(ch.charCodeAt(0)-64);return n-1};
const key=(r,c)=>r+','+c;
const esc=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const clamp=(v,a,b)=>Math.max(a,Math.min(b,v));
function parseRef(t){const m=/^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(t);return m?{r:+m[2]-1,c:colIdx(m[1])}:null}
function refStr(r,c){return colName(c)+(r+1)}
function isErr(v){return v&&typeof v==='object'&&v.__err}
function errStr(v){return v&&typeof v==='object'&&v.__err?v.__err:'#ERROR!'}

/* ================= 工作簿数据模型 ================= */
let WB={name:'工作簿1',sheets:[],active:0,zoom:1};
let UID=1;
function newSheet(name){
  return {id:UID++,name,nameOrig:name,cells:{},colW:{},rowH:{},merges:[],charts:[],
    rowHid:{},colHid:{},freeze:{r:-1,c:-1},protect:null,
    print:{area:'',landscape:false},nc:32,nr:120,fg:'#333'};
}
function SH(){return WB.sheets[WB.active]}
function getCell(r,c){return SH().cells[key(r,c)]}
function ensureCell(r,c){const s=SH(),k=key(r,c);if(!s.cells[k])s.cells[k]={v:''};return s.cells[k]}
function mergeAt(r,c){return SH().merges.find(m=>r>=m[0]&&r<=m[2]&&c>=m[1]&&c<=m[3])||null}
function isRowHidden(r){const s=SH();return !!s.rowHid[r]}
function isColHidden(c){const s=SH();return !!s.colHid[c]}
/* 逻辑坐标 → 视图行号（隐藏行折叠） */
function viewRows(){const out=[];for(let r=0;r<(SH().nr||120);r++)if(!isRowHidden(r))out.push(r);return out}
function viewCols(){const out=[];for(let c=0;c<(SH().nc||32);c++)if(!isColHidden(c))out.push(c);return out}
function uniqueSheetName(base){
  let nm=base,nameSet=new Set(WB.sheets.map(s=>s.name));
  let i=2;while(nameSet.has(nm))nm=base+'_'+i++;
  return nm;
}

/* ================= HyperFormula 公式引擎 ================= */
let HF_INSTANCE=null;
function hfBuild(){
  const data={};
  WB.sheets.forEach((s,i)=>{
    const m=[];const nr=s.nr||120,nc=s.nc||32;
    for(let r=0;r<nr;r++){
      const row=[];
      for(let c=0;c<nc;c++){
        const cell=s.cells[key(r,c)];
        if(!cell){row.push(null);continue}
        const v=cell.v;
        if(v===null||v===undefined||v===''){row.push(null)}
        else if(typeof v==='number')row.push(v);
        else if(typeof v==='string')row.push(v.startsWith('=')?v:String(v));
        else row.push(String(v));
      }
      m.push(row);
    }
    data[i]=m;
  });
  /* maxRows/maxColumns 对齐 Excel 上限，构建失败降级为无公式模式 */
  try{
    HF_INSTANCE=HF.buildFromSheets(data,{licenseKey:'gpl-v3',precisionRounding:14,
      nullDate:{year:1899,month:12,day:30},functionArgSeparator:',',
      smartRounding:false,maxRows:1048576,maxColumns:16384});
    if(HF_INSTANCE.on)HF_INSTANCE.on('valuesUpdated',chs=>{
      if(!HF_DIRTY)HF_DIRTY=[];
      for(let i=0;i<chs.length&&HF_DIRTY.length<20000;i++)HF_DIRTY.push(chs[i].address);
    });
  }catch(e){
    console.warn('[hfBuild] 引擎构建失败，降级为无公式模式：',e);
    HF_INSTANCE=null;
  }
  WB.sheets.forEach((s,i)=>{s.hfId=i});
}
function hfNormalizeFormula(v){
  if(typeof v==='string'&&v.startsWith('=')){
    return v.replace(/\b(TRUE|FALSE)\b(?!\()/gi, m=>m.toUpperCase()+'()');
  }
  return v;
}
function hfUpdateCell(sIdx,r,c,v){
  if(!HF_INSTANCE)return;
  try{HF_INSTANCE.setCellContents({sheet:sIdx,row:r,col:c},hfNormalizeFormula(v))}catch(e){}
}
function cellVal(r,c,sheetIdx){
  sheetIdx=sheetIdx===undefined?WB.active:sheetIdx;
  if(!HF_INSTANCE)hfBuild();
  if(r<0||c<0)return '';
  if(r>MAXR||c>MAXC)return {__err:'#REF!'};
  try{
    const v=HF_INSTANCE.getCellValue({sheet:sheetIdx,row:r,col:c});
    if(v===null||v===undefined)return '';
    if(typeof v==='object'){return v.__err?v:{__err:'#ERROR!'}}
    return v;
  }catch(e){return {__err:'#REF!'}}
}

