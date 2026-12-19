/* ================================================================
   ExcelMaster · 06-charts.js — 图表/数据联动/冻结窗格/行列隐藏/工作表保护
   （由 build-split.py 从 index.html 拆分生成，勿手改行序；改 index.html 后重跑脚本）
   ================================================================ */
"use strict";
/* ================= 图表（统一 ECharts · 13 种验证可用类型） =================
   设计要点：
   - 只保留数据结构与表格选区天然匹配的类型（13 种），移除需要 OHLC/树形/节点边
     等专用数据布局的 6 种（K线/箱型/旭日/树图/关系图/词云）——这些在选区语义下
     必然渲染异常，词云甚至不在标准 echarts.min.js 中；
   - 图表持久化完整数据范围 range:[r1,r2,c1,c2]（修复只存锚点导致重建时数据被
     硬编码截断为 6 行×3 列的缺陷）；
   - 标准 Excel 图表语义：第一行=表头（系列名）、第一列=分类轴；单列选区整列为
     数据；单行选区行转列。 */
const CHART_TYPES={column:'柱状图',bar:'条形图',line:'折线图',area:'面积图',pie:'饼图',
  doughnut:'环形图',radar:'雷达图',scatter:'散点图',polarBar:'极坐标柱状图',
  heatmap:'热力图',funnel:'漏斗图',gauge:'仪表盘',sankey:'桑基图'};
function parseRange(txt){
  if(!txt)return null;
  const m=/^\s*([A-Za-z]{1,3})(\d+)\s*:\s*([A-Za-z]{1,3})(\d+)\s*$/.exec(txt);
  if(!m)return null;
  return{r1:Math.min(+m[2],+m[4])-1,r2:Math.max(+m[2],+m[4])-1,c1:Math.min(colIdx(m[1]),colIdx(m[3])),c2:Math.max(colIdx(m[1]),colIdx(m[3]))};
}
let chartInst=null,chartEditId=null;   /* chartEditId 非空=编辑已有图表 */
function openChartModal(editCh){
  openModal('modalChart');
  chartEditId=editCh?editCh.id:null;
  $('chartType').innerHTML=Object.entries(CHART_TYPES).map(([k,v])=>`<option value="${k}">${v}</option>`).join('');
  if(editCh){
    /* 编辑模式：回填图表当前配置 */
    $('chartType').value=editCh.type;
    $('chartTitle').value=editCh.title||'';
    chartEditRange=editCh.range?{r1:editCh.range[0],r2:editCh.range[1],c1:editCh.range[2],c2:editCh.range[3]}
                  :(editCh.anchor?{r1:editCh.anchor[0],r2:editCh.anchor[0]+5,c1:editCh.anchor[1],c2:editCh.anchor[1]+2}:null);
    $('chartApply').textContent='更新图表';
  }else{
    chartEditRange=null;
    if(sel.r1!==sel.r2&&sel.c1!==sel.c2){
      $('chartTitle').value=cellVal(sel.r1,sel.c1)||'我的图表';
    }
    $('chartApply').textContent='插入';
  }
  renderChartPreview();
  $('chartType').onchange=renderChartPreview;
  $('chartTitle').oninput=renderChartPreview;
}
let chartEditRange=null;
function numify(v){
  if(isErr(v))v=0;
  return typeof v==='number'?v:(Number(String(v).replace(/[¥,]/g,''))||0);
}
/* 按显式范围取数（不触碰全局 sel）：
   range = {r1,r2,c1,c2}，标准 Excel 语义：
   · 多行多列：第一行=表头，第一列=分类，交集=数据
   · 仅一列：整列为数据系列，分类用行号
   · 仅一行：行转列，各列表头做分类 */
function collectChartData(range){
  let r1=range.r1,r2=range.r2,c1=range.c1,c2=range.c2;
  r1=clamp(r1,0,MAXR);r2=clamp(r2,0,MAXR);c1=clamp(c1,0,MAXC);c2=clamp(c2,0,MAXC);
  const labels=[],series=[];
  if(r1===r2&&c1===c2){ /* 单格：向下扩 5 行做数据，本格做表头 */
    const name=String(cellVal(r1,c1)??'')||colName(c1);
    const data=[];
    for(let r=r1+1;r<=r1+5;r++)data.push(numify(cellVal(r,c1)));
    return{labels:[1,2,3,4,5],series:[{name,data}]};
  }
  if(c1===c2){ /* 单列：整列为数据（首格不做表头，避免吞掉首行数据），行号做分类 */
    const data=[];
    for(let r=r1;r<=r2;r++){
      labels.push(refStr(r,c1));
      data.push(numify(cellVal(r,c1)));
    }
    return{labels:labels.length?labels:[1],series:[{name:colName(c1),data}]};
  }
  if(r1===r2){ /* 单行：首格做系列名、其余列做数据，列字母做分类 */
    const data=[];
    for(let c=c1+1;c<=c2;c++){
      labels.push(colName(c));
      data.push(numify(cellVal(r1,c)));
    }
    const name=String(cellVal(r1,c1)??'')||'系列1';
    return{labels,series:[{name,data}]};
  }
  /* 多行多列：第一行表头 + 第一列分类，数据=交集 */
  for(let r=r1+1;r<=r2;r++)labels.push(String(cellVal(r,c1)??'')||refStr(r,c1));
  for(let c=c1+1;c<=c2;c++){
    const data=[];
    for(let r=r1+1;r<=r2;r++)data.push(numify(cellVal(r,c)));
    series.push({name:String(cellVal(r1,c)??'')||colName(c),data});
  }
  return{labels,series};
}
function renderChartPreview(){
  const type=$('chartType').value;
  const dom=$('chartPreview');
  dom.innerHTML='';
  if(!window.echarts){dom.textContent='ECharts 未加载';return}
  if(chartInst){chartInst.dispose();chartInst=null}
  try{
    chartInst=echarts.init(dom);
    const range=chartEditRange||{r1:sel.r1,r2:sel.r2,c1:sel.c1,c2:sel.c2};
    const d=collectChartData(range);
    const opt=buildChartOption(type,d,$('chartTitle').value||'图表');
    chartInst.setOption(opt);
  }catch(e){dom.textContent='无法渲染: '+e.message}
}
function buildChartOption(type,d,title){
  const opt={title:{text:title,left:'center'},tooltip:{trigger:'axis'},legend:{bottom:0},animation:false};
  const T=type;
  if(T==='pie'||T==='doughnut'){
    const first=d.series[0]?d.series[0].data:[];
    opt.tooltip={trigger:'item'};
    opt.series=[{type:'pie',radius:T==='doughnut'?['40%','70%']:'60%',
      data:first.map((v,i)=>({name:d.labels[i],value:v}))}];
    delete opt.xAxis;delete opt.yAxis;delete opt.legend;
    return opt;
  }
  if(T==='radar'){
    opt.tooltip={trigger:'item'};
    const max=Math.max(...d.series.flatMap(s=>s.data),1);
    opt.radar={indicator:d.labels.map(n=>({name:n,max:max*1.2}))};
    opt.series=d.series.map(s=>({type:'radar',name:s.name,data:[{value:s.data,name:s.name}]}));
    return opt;
  }
  if(T==='sankey'){
    opt.tooltip={trigger:'item'};
    const nodes=d.labels.map(n=>({name:n}));
    const links=[];
    d.series.forEach(s=>s.data.forEach((v,i)=>{if(v)links.push({source:d.labels[i],target:s.name,value:v})}));
    opt.series=[{type:'sankey',data:nodes,links}];
    return opt;
  }
  if(T==='funnel'){
    opt.tooltip={trigger:'item'};
    const first=d.series[0]?d.series[0].data:[];
    opt.series=[{type:'funnel',sort:'descending',data:first.map((v,i)=>({name:d.labels[i],value:v}))}];
    return opt;
  }
  if(T==='gauge'){
    opt.tooltip={trigger:'item'};
    opt.series=[{type:'gauge',data:[{value:(d.series[0]?d.series[0].data[0]:0)||0,name:d.labels[0]||''}]}];
    return opt;
  }
  if(T==='heatmap'){
    /* 数据矩阵 → [x索引, y索引, 值] 三元组 + visualMap 色阶 */
    opt.tooltip={trigger:'item',formatter:p=>`${d.labels[p.value[0]]} × ${p.seriesName||''}：${p.value[2]}`};
    const data=[];
    d.series.forEach((s,y)=>s.data.forEach((v,x)=>data.push([x,y,v])));
    opt.grid={top:30,left:90,right:30,bottom:50};
    opt.xAxis={type:'category',data:d.labels};
    opt.yAxis={type:'category',data:d.series.map(s=>s.name)};
    opt.visualMap={min:Math.min(...data.map(p=>p[2]),0),max:Math.max(...data.map(p=>p[2]),1),
      calculable:true,orient:'horizontal',left:'center',bottom:0,inRange:{color:['#e8f1fb','#1a5fb4']}};
    opt.series=[{type:'heatmap',name:'值',data,label:{show:true}}];
    delete opt.legend;
    return opt;
  }
  if(T==='polarBar'){
    /* 极坐标柱状：需完整 polar/angleAxis/radiusAxis 配置 */
    opt.tooltip={trigger:'item'};
    opt.polar={};
    opt.angleAxis={type:'category',data:d.labels,startAngle:0};
    opt.radiusAxis={};
    opt.series=d.series.map(s=>({type:'bar',name:s.name,coordinateSystem:'polar',data:s.data}));
    delete opt.xAxis;delete opt.yAxis;
    return opt;
  }
  const axisTypeMap={column:'bar',bar:'bar',line:'line',area:'line',scatter:'scatter'};
  const et=axisTypeMap[T]||T;
  opt.xAxis={type:'category',data:d.labels};
  opt.yAxis={type:'value'};
  opt.series=d.series.map(s=>({name:s.name,type:et,data:s.data,
    areaStyle:T==='area'?{}:undefined,
    smooth:T==='line'?false:undefined}));
  return opt;
}
function applyChart(){
  const type=$('chartType').value;
  const title=$('chartTitle').value||CHART_TYPES[type];
  pushUndo();
  if(chartEditId){
    /* 编辑模式：仅更新类型/标题/数据范围，保留位置尺寸 */
    const ch=SH().charts.find(x=>x.id===chartEditId);
    if(ch){
      ch.type=type;ch.title=title;
      const rg=chartEditRange||{r1:sel.r1,r2:sel.r2,c1:sel.c1,c2:sel.c2};
      ch.range=[rg.r1,rg.r2,rg.c1,rg.c2];
    }
    chartEditId=null;chartEditRange=null;
    closeModal('modalChart');
    renderCharts();autosave();
    toast('图表已更新');
    return;
  }
  const p=overlayPos(sel.r1,sel.c1);
  /* 关键：持久化完整数据范围 range（此前只存锚点，重建时数据被截断为 6×3） */
  SH().charts.push({id:'ch'+Date.now(),type,title,
    range:[sel.r1,sel.r2,sel.c1,sel.c2],
    x:p?p.x+40:120,y:p?p.y+40:120,w:480,h:320});
  closeModal('modalChart');
  renderCharts();autosave();
  toast('已插入图表：'+CHART_TYPES[type]);
}
$('chartApply').addEventListener('click',applyChart);
function chartRangeOf(ch){
  /* 新格式 range:[r1,r2,c1,c2]；兼容旧数据 anchor:[r,c]（旧版仅存锚点） */
  if(ch.range)return{r1:ch.range[0],r2:ch.range[1],c1:ch.range[2],c2:ch.range[3]};
  const r1=ch.anchor?ch.anchor[0]:0,c1=ch.anchor?ch.anchor[1]:0;
  return{r1,c1,r2:r1+5,c2:c1+2};
}
function renderCharts(){
  const layer=$('chartLayer');layer.innerHTML='';
  const savedSel=sel,savedCur=cur;   /* 渲染取数不改全局选区（修复 sel 污染） */
  SH().charts.forEach(ch=>{
    const d=document.createElement('div');d.className='chart';
    d.style.left=ch.x+'px';d.style.top=ch.y+'px';d.style.width=ch.w+'px';d.style.height=ch.h+'px';
    d.dataset.id=ch.id;
    const head=document.createElement('div');head.className='chHead';
    head.innerHTML=`<span>${esc(ch.title)}</span><span class="chP" title="导出 PNG" style="cursor:pointer;padding:0 3px">📥</span><span class="chX" title="删除图表">✕</span>`;
    head.querySelector('span').addEventListener('dblclick',()=>openChartModal(ch));   /* 双击标题重新编辑 */
    head.querySelector('.chP').addEventListener('click',()=>{
      if(!ch._inst)return toast('图表尚未渲染');
      try{
        const dataURL=ch._inst.getDataURL({type:'png',pixelRatio:2,backgroundColor:'#fff'});
        const bin=atob(dataURL.split(',')[1]);
        const bytes=new Uint8Array(bin.length);
        for(let i=0;i<bin.length;i++)bytes[i]=bin.charCodeAt(i);
        download((ch.title||'图表')+'.png',new Blob([bytes],{type:'image/png'}),'image/png');
        toast('图表 PNG 已导出');
      }catch(e){toast('导出失败：'+e.message)}
    });
    head.title='拖动移动 · 双击标题编辑 · 📥 导出 PNG';
    d.appendChild(head);
    const cv=document.createElement('div');cv.style.flex='1';d.appendChild(cv);
    const rs=document.createElement('div');
    rs.style.cssText='position:absolute;right:0;bottom:0;width:14px;height:14px;cursor:nwse-resize;background:linear-gradient(135deg,transparent 50%,#b8c6d4 50%)';
    d.appendChild(rs);
    layer.appendChild(d);
    if(window.echarts){
      try{
        const inst=echarts.init(cv);
        inst.setOption(buildChartOption(ch.type,collectChartData(chartRangeOf(ch)),ch.title));
        ch._inst=inst;
        ch._cv=cv;
      }catch(e){cv.textContent='图表渲染失败'}
    }
    /* 右下角拖拽调整尺寸（实时重渲染 ECharts） */
    rs.addEventListener('mousedown',e=>{
      e.preventDefault();e.stopPropagation();
      const sw=ch.w,sh0=ch.h,sx=e.clientX,sy=e.clientY;
      const mv=ev=>{
        ch.w=Math.max(240,sw+ev.clientX-sx);ch.h=Math.max(180,sh0+ev.clientY-sy);
        d.style.width=ch.w+'px';d.style.height=ch.h+'px';
        if(ch._inst&&ch._cv)ch._inst.resize();
      };
      const up=()=>{document.removeEventListener('mousemove',mv);document.removeEventListener('mouseup',up);autosave()};
      document.addEventListener('mousemove',mv);document.addEventListener('mouseup',up);
    });
    head.querySelector('.chX').addEventListener('click',()=>{pushUndo();SH().charts=SH().charts.filter(x=>x.id!==ch.id);renderCharts();autosave()});
    head.addEventListener('contextmenu',e=>{
      e.preventDefault();
      showCtx(e.clientX,e.clientY,[
        {label:'✏️ 编辑图表…',fn:()=>openChartModal(ch)},
        {label:'📥 导出 PNG',fn:()=>head.querySelector('.chP').click()},
        {label:'🗑️ 删除图表',fn:()=>head.querySelector('.chX').click()},
      ]);
    });
    head.addEventListener('mousedown',e=>{
      if(e.target.classList.contains('chX'))return;
      const sx=e.clientX-ch.x,sy=e.clientY-ch.y;
      const mv=ev=>{ch.x=Math.max(0,ev.clientX-sx);ch.y=Math.max(0,ev.clientY-sy);d.style.left=ch.x+'px';d.style.top=ch.y+'px'};
      const up=()=>{document.removeEventListener('mousemove',mv);document.removeEventListener('mouseup',up);autosave()};
      document.addEventListener('mousemove',mv);document.addEventListener('mouseup',up);
    });
  });
  sel=savedSel;cur=savedCur;
}
/* ================= 图表数据联动：数据变化后防抖刷新图表内容（不重建 DOM） ================= */
let chartUpdT=null;
function scheduleChartUpdate(){
  clearTimeout(chartUpdT);
  chartUpdT=setTimeout(()=>{
    SH().charts.forEach(ch=>{
      if(!ch._inst)return;
      try{
        ch._inst.setOption(buildChartOption(ch.type,collectChartData(chartRangeOf(ch)),ch.title),false);
      }catch(e){/* 图表更新失败静默（保持上次渲染） */}
    });
  },200);
}

/* ================= 冻结窗格 ================= */
function setFreeze(mode){
  const s=SH();
  pushUndo();
  if(mode==='row')s.freeze={r:cur.r,c:-1};
  else if(mode==='col')s.freeze={r:-1,c:cur.c};
  else if(mode==='both')s.freeze={r:cur.r,c:cur.c};
  else s.freeze={r:-1,c:-1};
  buildGrid();autosave();
  toast(mode==='none'?'已取消冻结':`已冻结（${refStr(s.freeze.r<0?0:s.freeze.r,s.freeze.c<0?0:s.freeze.c)}）`);
}

/* ================= 行列隐藏 ================= */
function hideRows(hide){
  const s=SH();
  pushUndo();
  if(hide){for(let r=sel.r1;r<=sel.r2;r++)s.rowHid[r]=1}
  else{for(let r=sel.r1;r<=sel.r2;r++)delete s.rowHid[r]}
  buildGrid();autosave();
  toast(hide?`已隐藏 ${sel.r2-sel.r1+1} 行`:'已取消隐藏');
}
function hideCols(hide){
  const s=SH();
  pushUndo();
  if(hide){for(let c=sel.c1;c<=sel.c2;c++)s.colHid[c]=1}
  else{for(let c=sel.c1;c<=sel.c2;c++)delete s.colHid[c]}
  buildGrid();autosave();
  toast(hide?`已隐藏 ${sel.c2-sel.c1+1} 列`:'已取消隐藏');
}

/* ================= 工作表保护 ================= */
function hashPwd(p){
  /* 简单确定性哈希（本地保护强度有限，防误操作而非防破解） */
  let h=5381;
  for(let i=0;i<p.length;i++)h=((h<<5)+h+p.charCodeAt(i))>>>0;
  return 'h'+h.toString(36);
}
async function protectSheet(){
  const s=SH();
  $('protStatus').textContent=s.protect?'当前状态：已保护（输入原密码解除）':'当前状态：未保护';
  $('protPwd').value='';
  openModal('modalProtect');
  $('protOk').onclick=()=>{
    const pw=$('protPwd').value;
    if(s.protect){
      if(hashPwd(pw)!==s.protect.pwd){toast('密码错误，无法解除');return}
      s.protect=null;toast('工作表保护已解除');
    }else{
      s.protect={pwd:pw?hashPwd(pw):''};
      toast(pw?'工作表已保护（密码验证）':'工作表已保护（只读锁）');
    }
    closeModal('modalProtect');updateStatus();autosave();
  };
}

