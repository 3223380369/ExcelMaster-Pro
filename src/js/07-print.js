/* ================================================================
   ExcelMaster · 07-print.js — 打印分页参考线/真实打印视图
   （由 build-split.py 从 index.html 拆分生成，勿手改行序；改 index.html 后重跑脚本）
   ================================================================ */
"use strict";
/* ================= 打印分页参考线（A4：纵向可打印宽≈718px 高≈1046px@96dpi，横向反之） ================= */
const A4={portrait:{w:718,h:1046},landscape:{w:1046,h:718}};
let guideOn=false;
function togglePageGuide(){
  const old=document.getElementById('pageGuide');
  if(old)old.remove();
  guideOn=!guideOn;
  $('prGuide').textContent=guideOn?'隐藏分页参考线（A4）':'显示分页参考线（A4）';
  if(!guideOn)return;
  const s=SH();
  const orient=$('prOrient').value;
  const box=A4[orient]||A4.portrait;
  const layer=document.createElement('div');
  layer.id='pageGuide';
  layer.style.cssText='position:absolute;inset:0;pointer-events:none;z-index:18';
  /* 纵向分页：列宽累计（含行号列 42px 起点） */
  let acc=0,page=1;
  const cols=[[42,0]];
  for(let c=0;c<(s.nc||32);c++){acc+=colW(c);cols.push([42+acc,c])}
  for(let c=1;c<cols.length;c++){
    if(cols[c][0]-42>box.w*page){
      const d=document.createElement('div');
      d.style.cssText=`position:absolute;left:${42+box.w*page}px;top:0;bottom:0;border-left:2px dashed #e05656`;
      d.title='第 '+(page+1)+' 页（纵向分页）';
      layer.appendChild(d);page++;
    }
  }
  /* 横向分页：行高累计 */
  let racc=0,rpage=1;
  const rowsAt=[];
  for(let r=0;r<(s.nr||120);r++){
    racc+=rowH(r);
    if(racc>box.h*rpage){
      const d=document.createElement('div');
      d.style.cssText=`position:absolute;top:${box.h*rpage}px;left:0;right:0;border-top:2px dashed #e0a056`;
      d.title='第 '+(rpage+1)+' 页（横向分页）';
      layer.appendChild(d);rpage++;
    }
  }
  $('gridInner').appendChild(layer);
  /* 页数估算：列向段数 × 行向段数 */
  const colPages=Math.max(1,page),rowPages=Math.max(1,rpage);
  toast('分页预览：约 '+(colPages*rowPages)+' 页（横向 '+colPages+' 段 × 纵向 '+rowPages+' 段，'+(orient==='landscape'?'横向':'纵向')+' A4）');
}
$('prGuide').addEventListener('click',togglePageGuide);
function syncTitle(){document.title=(WB.name||'工作簿1')+' — 卓越表格 ExcelMaster';}
function openPrint(){
  openModal('modalPrint');
  /* 智能方向建议：可见列宽总和超过 A4 纵向可打印宽（≈718px@96dpi）时自动建议横向 */
  const s=SH();
  let totalW=0;
  for(let c=0;c<(s.nc||32);c++)if(!(s.colHid||{})[c])totalW+=colW(c);
  if(!s.print.landscape&&totalW>718){
    $('prOrient').value='landscape';
    toast('列宽合计 '+totalW+'px 超出 A4 纵向可打印宽度，已自动建议横向（可手动改回）');
  }else{
    $('prOrient').value=s.print.landscape?'landscape':'portrait';
  }
  $('prArea').value=s.print.area||'';
}
function prepPrint(){
  const area=$('prArea').value.trim();
  SH().print.area=area;
  SH().print.landscape=$('prOrient').value==='landscape';
  autosave();
  if(area){
    const box=parseRange(area);
    if(!box){toast('打印区域格式错误，如 A1:F40');return false}
  }
  return true;
}
/* ================= 真实打印视图：按打印区域裁剪 + 跳过隐藏行列 + 多表分页 + 页眉 ================= */
function styleToCss(s){
  if(!s)return '';
  const css=[];
  if(s.b)css.push('font-weight:700');
  if(s.i)css.push('font-style:italic');
  if(s.u)css.push('text-decoration:underline');
  if(s.st)css.push('text-decoration:line-through');
  if(s.fc)css.push('color:'+s.fc);
  if(s.bg)css.push('background:'+s.bg);
  if(s.ff)css.push('font-family:'+s.ff);
  if(s.fs)css.push('font-size:'+s.fs+'px');
  if(s.ha)css.push('text-align:'+s.ha);
  if(s.va)css.push('vertical-align:'+s.va);
  if(s.wrap)css.push('white-space:pre-wrap');
  if(s.bd)css.push('border-color:#555');
  return css.join(';');
}
function buildPrintHTML(){
  const scope=$('prScope').value;
  const areaTxt=$('prArea').value.trim();
  const box=areaTxt?parseRange(areaTxt):null;
  const sheets=scope==='wb'?WB.sheets:[SH()];
  const wbName=esc(WB.name||'工作簿');
  const sec=[];
  sheets.forEach((s,si)=>{
    let r1=box?box.r1:0, r2=box?box.r2:(s.nr||120)-1, c1=box?box.c1:0, c2=box?box.c2:(s.nc||32)-1;
    r1=clamp(r1,0,MAXR);r2=clamp(r2,0,MAXR);c1=clamp(c1,0,MAXC);c2=clamp(c2,0,MAXC);
    /* 跳过隐藏行列（Excel 打印语义） */
    const cols=[];for(let c=c1;c<=c2;c++)if(!(s.colHid||{})[c])cols.push(c);
    const rows=[];for(let r=r1;r<=r2;r++)if(!(s.rowHid||{})[r])rows.push(r);
    if(!cols.length||!rows.length)return;
    let html='<table class="pvTable"><colgroup>';
    for(const c of cols)html+='<col style="width:'+(s.colW[c]||DEF_W)+'px">';
    html+='</colgroup><tbody>';
    for(const r of rows){
      html+='<tr style="height:'+(s.rowH[r]||DEF_H)+'px">';
      for(const c of cols){
        const m=(s.merges||[]).find(m=>r>=m[0]&&r<=m[2]&&c>=m[1]&&c<=m[3]);
        if(m&&(r!==m[0]||c!==m[1]))continue;
        let span='';
        if(m){
          const spanC=cols.filter(x=>x>=c&&x<=m[3]).length;
          const spanR=rows.filter(x=>x>=r&&x<=m[2]).length;
          if(spanC>1)span+=' colspan="'+spanC+'"';
          if(spanR>1)span+=' rowspan="'+spanR+'"';
        }
        const cell=s.cells[key(r,c)];
        const v=cellVal(r,c,si);
        html+='<td'+span+' style="'+styleToCss(cell&&cell.s)+'">'+esc(fmtCell(cell,v))+'</td>';
      }
      html+='</tr>';
    }
    html+='</tbody></table>';
    sec.push('<div class="pvSection'+(si<sheets.length-1?' pb':'')+'"><div class="pvHead">'+wbName+' — '+esc(s.name)+'（'+new Date().toLocaleString('zh-CN')+'）</div>'+html+'</div>');
  });
  return '<div id="printView">'+sec.join('')+'</div>';
}
function applyPrintView(){
  cleanupPrintView();
  document.body.classList.add('printing');
  document.body.insertAdjacentHTML('beforeend',buildPrintHTML());
}
function cleanupPrintView(){
  document.body.classList.remove('printing');
  const old=document.getElementById('printView');
  if(old)old.remove();
}
window.addEventListener('afterprint',cleanupPrintView);
/* 打印预览：模态展示真实打印视图内容 */
$('prPreview').addEventListener('click',()=>{
  if(!prepPrint())return;
  const pvHtml=buildPrintHTML();
  document.getElementById('previewBody').innerHTML=pvHtml.replace('<div id="printView">','<div>');
  openModal('modalPrintPreview');
});
$('prPreviewGo').addEventListener('click',()=>{
  closeModal('modalPrintPreview');
  applyPrintView();
  setTimeout(()=>{
    if(window.excelmaster&&window.excelmaster.print){window.excelmaster.print()}
    else window.print();
  },60);
});
$('prGo').addEventListener('click',async()=>{
  if(!prepPrint())return;
  closeModal('modalPrint');
  applyPrintView();
  setTimeout(()=>{
    if(window.excelmaster&&window.excelmaster.print){window.excelmaster.print()}
    else window.print();
  },60);
});
$('prPdf').addEventListener('click',async()=>{
  if(!prepPrint())return;
  closeModal('modalPrint');
  applyPrintView();
  try{
    if(window.excelmaster&&window.excelmaster.exportPDF){
      const r=await window.excelmaster.exportPDF(SH().print.landscape);
      toast(r&&r.ok?'PDF 已导出'+(r.path?'：'+r.path:''):('导出失败：'+(r&&r.err||'已取消')));
    }else{
      window.print();
    }
  }finally{ cleanupPrintView(); }
});

