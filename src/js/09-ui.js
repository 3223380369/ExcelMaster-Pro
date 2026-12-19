/* ================================================================
   ExcelMaster · 09-ui.js — 菜单栏/工具栏/弹窗/MX.ui/Electron桥/启动
   （由 build-split.py 从 index.html 拆分生成，勿手改行序；改 index.html 后重跑脚本）
   ================================================================ */
"use strict";
/* ================= 菜单栏 ================= */
const MENUS={
  '文件':[
    {label:'新建工作簿',acc:'Ctrl+N',fn:()=>newWorkbook(true)},
    {label:'载入示例工作簿（函数演示）',fn:loadDemo},
    {label:'打开…',acc:'Ctrl+O',fn:openLocalXLSX},
    {label:'保存为 Excel(.xlsx)',acc:'Ctrl+S',fn:saveXLSX},
    {label:'保存为工程文件(.json)',fn:saveJSON},'-',
    {label:'导入 CSV…',fn:()=>$('fileCSV').click()},
    {label:'导出当前表为 CSV',fn:exportCSV},
    {label:'导出 PDF…',fn:openPrint},'-',
    {label:'打印设置与打印…',acc:'Ctrl+P',fn:openPrint},
  ],
  '编辑':[
    {label:'撤销',acc:'Ctrl+Z',fn:doUndo},
    {label:'重做',acc:'Ctrl+Y',fn:doRedo},'-',
    {label:'格式刷（当前格）',fn:formatPainter},'-',
    {label:'查找与替换…',acc:'Ctrl+F',fn:()=>openModal('modalFind')},'-',
    {label:'清除内容',acc:'Del',fn:()=>clearSelection()},
  ],
  '视图':[
    {label:'冻结至当前行',fn:()=>setFreeze('row')},
    {label:'冻结至当前列',fn:()=>setFreeze('col')},
    {label:'冻结至当前格（行列）',fn:()=>setFreeze('both')},
    {label:'取消冻结',fn:()=>setFreeze('none')},'-',
    {label:'隐藏选中行',fn:()=>hideRows(true)},
    {label:'取消隐藏选中行',fn:()=>hideRows(false)},
    {label:'隐藏选中列',fn:()=>hideCols(true)},
    {label:'取消隐藏选中列',fn:()=>hideCols(false)},'-',
    {label:'放大',fn:()=>zoomBy(1)},
    {label:'缩小',fn:()=>zoomBy(-1)},
    {label:'恢复100%',fn:()=>{WB.zoom=1;gridInnerZoom()}},'-',
    {label:'切换网格线',fn:()=>{$('grid').classList.toggle('nogrid')}},
    {label:'全屏',fn:()=>{document.fullscreenElement?document.exitFullscreen():document.documentElement.requestFullscreen()}},
  ],
  '插入':[
    {label:'函数向导…',acc:'Ctrl+Shift+F',fn:openFxWizard},
    {label:'图表…',acc:'Ctrl+Shift+V',fn:openChartModal},'-',
    {label:'插入行（上方）',fn:()=>shiftRC('row',sel.r1,1)},
    {label:'插入列（左侧）',fn:()=>shiftRC('col',sel.c1,1)},
    {label:'插入工作表',fn:()=>insertSheetAt(-1)},
  ],
  '格式':[
    {label:'合并/拆分单元格',fn:toggleMerge},'-',
    {label:'数值格式',fn:()=>setNumFmt('num:2')},
    {label:'百分比格式',fn:()=>setNumFmt('pct:1')},
    {label:'货币格式',fn:()=>setNumFmt('cur:¥:2')},
    {label:'日期格式',fn:()=>setNumFmt('date')},
    {label:'常规格式',fn:()=>setNumFmt('')},
  ],
  '数据':[
    {label:'升序排序',fn:()=>sortSel(1)},
    {label:'降序排序',fn:()=>sortSel(-1)},
  ],
  '审阅':[
    {label:'错误检查面板…',fn:showErrors},
    {label:'保护工作表…',fn:protectSheet},
    {label:'加密导出工作簿…',fn:()=>window.exportEncrypted&&window.exportEncrypted()},
    {label:'解密导入工作簿…',fn:()=>window.importEncrypted&&window.importEncrypted()},
  ],
  '帮助':[
    {label:'功能与快捷键说明',fn:()=>openModal('modalHelp')},
  ],
};
function buildMenus(){
  const bar=$('menuBar');
  bar.querySelectorAll('.menu').forEach(m=>m.remove());
  for(const name in MENUS){
    const m=document.createElement('div');m.className='menu';
    m.innerHTML=`<span>${name}</span>`;
    const dd=document.createElement('div');dd.className='dropdown';
    MENUS[name].forEach(it=>{
      if(it==='-'){const s=document.createElement('div');s.className='sep';dd.appendChild(s);return}
      const d=document.createElement('div');d.className='item';
      d.innerHTML=`<span>${esc(it.label)}</span>${it.acc?`<span class="acc">${it.acc}</span>`:''}`;
      d.addEventListener('click',()=>{closeMenus();it.fn()});
      dd.appendChild(d);
    });
    m.appendChild(dd);
    m.addEventListener('click',e=>{e.stopPropagation();const open=m.classList.contains('open');closeMenus();if(!open)m.classList.add('open')});
    m.addEventListener('mouseenter',()=>{if(document.querySelector('#menuBar .menu.open')){closeMenus();m.classList.add('open')}});
    bar.appendChild(m);
  }
}
function closeMenus(){document.querySelectorAll('#menuBar .menu.open').forEach(m=>m.classList.remove('open'))}
document.addEventListener('click',closeMenus);

/* ================= 工具栏 ================= */
let ribbonCollapsed=false;
function applyCollapse(){
  const r=document.getElementById('ribbon');
  if(r)r.classList.toggle('ribbonCollapsed',ribbonCollapsed);
}
function buildRibbon(){
  const tabs=$('ribbonTabs'),body=$('ribbonBody');
  tabs.innerHTML='';body.innerHTML='';
  const grp=(parent,label,fn)=>{
    const g=document.createElement('div');g.className='rgroup';
    const it=document.createElement('div');it.className='rItems';g.appendChild(it);
    const lb=document.createElement('div');lb.className='rLabel';lb.textContent=label;g.appendChild(lb);
    parent.appendChild(g);fn(it);return it;
  };
  const btn=(parent,html,title,fn)=>{const b=document.createElement('button');b.className='tbtn';b.innerHTML=html;b.title=title;b.addEventListener('click',fn);parent.appendChild(b);return b};
  const colorIn=(parent,label,styleKey,title)=>{
    const l=document.createElement('label');l.className='tbtn';l.style.padding='0 2px';l.title=title;
    l.innerHTML=`<span style="font-size:11px">${label}</span><input type="color" class="tcol" value="#1a5fb4">`;
    l.querySelector('input').addEventListener('input',e=>selSetStyle(styleKey,e.target.value));
    parent.appendChild(l);
  };
  const selIn=(parent,html,width,fn)=>{
    const s=document.createElement('select');s.className='tsel';if(width)s.style.width=width;
    s.innerHTML=html;s.addEventListener('change',e=>fn(e.target.value));parent.appendChild(s);return s;
  };
  const mk=(name,build,first)=>{
    const tab=document.createElement('span');tab.className='rtab'+(first?' active':'');tab.textContent=name;
    const set=document.createElement('div');set.className='rgroupset';if(!first)set.style.display='none';
    build(set);
    tab.addEventListener('click',()=>{
      tabs.querySelectorAll('.rtab').forEach(x=>x.classList.remove('active'));
      tab.classList.add('active');
      body.querySelectorAll('.rgroupset').forEach(x=>x.style.display='none');
      set.style.display='flex';
      ribbonCollapsed=false;applyCollapse();
    });
    tab.addEventListener('dblclick',()=>{
      ribbonCollapsed=!ribbonCollapsed;applyCollapse();
      toast(ribbonCollapsed?'功能区已折叠（双击选项卡展开）':'功能区已展开');
    });
    tabs.appendChild(tab);body.appendChild(set);
  };

  /* ===== 文件 ===== */
  mk('文件',(it)=>{
    grp(it,'文档',g=>{
      btn(g,'新建','新建工作簿 Ctrl+N',()=>newWorkbook(true));
      btn(g,'打开','打开文件 Ctrl+O',openLocalXLSX);
      btn(g,'保存','保存为 xlsx Ctrl+S',saveXLSX);
      btn(g,'工程','保存工程文件(.json)',saveJSON);
    });
    grp(it,'导入导出',g=>{
      btn(g,'CSV↓','导出当前表为 CSV',()=>exportCSV());
      btn(g,'CSV↑','导入 CSV',()=>$('fileCSV').click());
      btn(g,'PDF','导出 PDF（含页码）',openPrint);
    });
  },true);
  /* ===== 开始 ===== */
  mk('开始',(it)=>{
    grp(it,'剪贴板',g=>{
      btn(g,'↶','撤销 Ctrl+Z',doUndo);
      btn(g,'↷','重做 Ctrl+Y',doRedo);
      const pb=btn(g,'🖌️','格式刷：拾取当前格格式→点击目标区域（双击=连续应用）',formatPainter);
      pb.addEventListener('dblclick',formatPainterSticky);
    });
    grp(it,'字体',g=>{
      [['𝐁','加粗 Ctrl+B','b'],['𝑰','斜体 Ctrl+I','i'],['𝐔','下划线 Ctrl+U','u'],['𝐒','删除线','st']]
        .forEach(([h,t,p])=>btn(g,h,t,()=>toggleStyle(p)));
      colorIn(g,'A','fc','字体颜色');colorIn(g,'◧','bg','填充颜色');
      selIn(g,'<option value="">字体</option>'+['微软雅黑','宋体','黑体','楷体','仿宋','Arial','Times New Roman','Consolas','Calibri','Segoe UI'].map(f=>`<option>${f}</option>`).join(''),null,v=>selSetStyle('ff',v||null));
      selIn(g,[9,10,11,12,13,14,16,18,20,22,24,28,32].map(n=>`<option ${n===13?'selected':''}>${n}</option>`).join(''),'52px',v=>selSetStyle('fs',+v||null));
    });
    grp(it,'对齐',g=>{
      [['⯇','left','左对齐'],['≡','center','居中'],['⯈','right','右对齐']].forEach(([s,v,t])=>btn(g,s,t,()=>selSetStyle('ha',v)));
      [['⤒','top','顶端对齐'],['⇔','middle','垂直居中'],['⤓','bottom','底端对齐']].forEach(([s,v,t])=>btn(g,s,t,()=>selSetStyle('va',v)));
      btn(g,'⏎','自动换行',()=>toggleStyle('wrap'));
    });
    grp(it,'数字',g=>{
      const nf=selIn(g,'<option value="">常规</option><option value="num:2">数值</option><option value="pct:1">百分比</option><option value="cur:¥:2">货币</option><option value="date">日期</option><option value="sci">科学计数</option><option value="text">文本</option>',null,v=>setNumFmt(v||''));
      nf.id='nfSel';
      btn(g,'.00+','增加小数位',()=>decShift(1));
      btn(g,'.00−','减少小数位',()=>decShift(-1));
    });
    grp(it,'样式',g=>{
      btn(g,'🎨 表格样式','一键套用表格样式（表头+斑马纹+边框）',applyTableStyle);
      btn(g,'⚙ 格式','单元格格式对话框 Ctrl+1',openFormatDialog);
    });
    grp(it,'单元格',g=>{
      btn(g,'◫','所有边框',()=>applyBorders('all'));
      btn(g,'⊞','合并/拆分',toggleMerge);
    });
    grp(it,'编辑',g=>{
      btn(g,'🔍','查找替换（跨表）Ctrl+F',()=>openModal('modalFind'));
    });
  });
  /* ===== 插入 ===== */
  mk('插入',(it)=>{
    grp(it,'图表',g=>{
      btn(g,'📊 图表','插入图表 Ctrl+Shift+V',openChartModal);
    });
    grp(it,'函数',g=>{
      btn(g,'ƒ 向导','函数向导 Ctrl+Shift+F',openFxWizard);
      btn(g,'Σ 自动求和','在选区下方插入 SUM 公式',autoSum);
      btn(g,'🔍 追踪引用','高亮当前格公式引用的单元格',toggleTrackRefs);
      btn(g,'🔍 追踪引用者','高亮引用当前格的公式',toggleTrackDependents);
    });
    grp(it,'行列',g=>{
      btn(g,'＋插行','插入行',()=>shiftRC('row',sel.r1,1));
      btn(g,'＋插列','插入列',()=>shiftRC('col',sel.c1,1));
      btn(g,'＋工作表','插入工作表',()=>insertSheetAt(-1));
    });
  });
  /* ===== 页面布局 ===== */
  mk('页面布局',(it)=>{
    grp(it,'打印',g=>{
      btn(g,'🖨 设置','打印设置与打印 Ctrl+P',openPrint);
      btn(g,'🧭 分页线','显示/隐藏 A4 分页参考线',togglePageGuide);
    });
    grp(it,'行列',g=>{
      btn(g,'👁 隐藏','隐藏选中行列',()=>{hideRows(true);hideCols(true)});
      btn(g,'👁 显示','取消隐藏选中行列',()=>{hideRows(false);hideCols(false)});
    });
  });
  /* ===== 数据 ===== */
  mk('数据',(it)=>{
    grp(it,'排序',g=>{
      btn(g,'⬆ 升序','按选区首列升序',()=>sortSel(1));
      btn(g,'⬇ 降序','按选区首列降序',()=>sortSel(-1));
    });
    grp(it,'分级显示',g=>{
      btn(g,'🗂️ 组合','组合选中行（折叠）',groupRows);
      btn(g,'🗂️ 取消','取消选区分组',ungroupRows);
      btn(g,'🗂️ 展开','展开全部分组',expandAllGroups);
    });
    grp(it,'工具',g=>{
      btn(g,'🧮 透视表','数据透视表 Ctrl+Alt+P',()=>window.openPivotDialog&&window.openPivotDialog());
      btn(g,'⚠ 错误检查','全簿扫描错误单元格',showErrors);
    });
  });
  /* ===== 审阅 ===== */
  mk('审阅',(it)=>{
    grp(it,'保护',g=>{
      btn(g,'🔒 保护','工作表保护',protectSheet);
      btn(g,'🔒 加密','工作簿加密导出',()=>window.exportEncrypted&&window.exportEncrypted());
      btn(g,'🔓 解密','解密导入工作簿',()=>window.importEncrypted&&window.importEncrypted());
    });
    grp(it,'检查',g=>{
      btn(g,'⚠ 错误检查','全簿扫描错误单元格',showErrors);
    });
  });
  /* ===== 视图 ===== */
  mk('视图',(it)=>{
    grp(it,'冻结窗格',g=>{
      btn(g,'🧊 行','冻结至当前行',()=>setFreeze('row'));
      btn(g,'🧊 列','冻结至当前列',()=>setFreeze('col'));
      btn(g,'🧊 格','冻结至当前格（行列）',()=>setFreeze('both'));
      btn(g,'🧊 ✕','取消冻结',()=>setFreeze('none'));
    });
    grp(it,'显示',g=>{
      btn(g,'# 网格线','切换网格线显示',()=>$('grid').classList.toggle('nogrid'));
      btn(g,'⛶ 全屏','切换全屏',()=>{document.fullscreenElement?document.exitFullscreen():document.documentElement.requestFullscreen()});
    });
    grp(it,'缩放',g=>{
      btn(g,'＋','放大',()=>zoomBy(1));
      btn(g,'−','缩小',()=>zoomBy(-1));
      btn(g,'100%','重置缩放',()=>{WB.zoom=1;gridInnerZoom()});
    });
  });
  /* 默认显示"开始"选项卡内容（first 已设 flex） */

  /* 编辑栏确认/取消按钮 */
  const okB=$('fxOk'),cxB=$('fxCancel');
  okB.addEventListener('click',()=>commitEdit('down'));
  cxB.addEventListener('click',cancelEdit);
  /* fx 绑定 */
  $('fxIcon').addEventListener('click',openFxWizard);
  $('fxIcon').style.cursor='pointer';
  $('fxIcon').title='函数向导：点击搜索并插入函数（Ctrl+Shift+F）';
  applyCollapse();
}

/* ================= Σ 自动求和（选区下方同列插入 SUM） ================= */
function autoSum(){
  if(isProtected()){toast('工作表已保护');return}
  const c1=sel.c1,nums=[];
  for(let r=sel.r1;r<=sel.r2;r++){const v=cellVal(r,c1);if(typeof v==='number')nums.push(v)}
  if(!nums.length){toast('选区列无数值可求和');return}
  pushUndo();
  const fr=refStr(sel.r1,c1),to=refStr(sel.r2,c1);
  const cell=ensureCell(sel.r2+1,c1);
  cell.v='=SUM('+fr+':'+to+')';
  hfUpdateCell(WB.active,sel.r2+1,c1,cell.v);
  setSel(sel.r2+1,c1,sel.r2+1,c1);
  refreshCell(sel.r2+1,c1);refreshDependents();autosave();
  toast('自动求和：=SUM('+fr+':'+to+') = '+cellVal(sel.r2+1,c1));
}
/* ================= 表格样式一键套用（Excel 蓝） ================= */
function applyTableStyle(){
  if(isProtected()){toast('工作表已保护');return}
  pushUndo();
  const HEADER='#4472c4',HEADER_FG='#ffffff',BAND='#d9e2f2';
  for(let r=sel.r1;r<=sel.r2;r++)for(let c=sel.c1;c<=sel.c2;c++){
    const cell=ensureCell(r,c);
    const s=cell.s=cell.s||{};
    s.bd={t:1,b:1,l:1,r:1};
    if(r===sel.r1){s.bg=HEADER;s.fc=HEADER_FG;s.b=1;s.ha='center'}
    else if((r-sel.r1)%2===0){s.bg=BAND}
  }
  recalcAll();autosave();
  toast('表格样式已套用（表头+斑马纹+边框）');
}
/* ================= 单元格格式对话框（Ctrl+1，应用到选区） ================= */
function openFormatDialog(){
  openModal('modalFormat');
  const cell=getCell(cur.r,cur.c);
  const s=(cell&&cell.s)||{};
  $('fmtNf').value=s.nf||'';
  $('fmtHa').value=s.ha||'left';
  $('fmtVa').value=s.va||'middle';
  $('fmtWrap').checked=!!s.wrap;
  $('fmtBold').checked=!!s.b;$('fmtItalic').checked=!!s.i;
  $('fmtUnderline').checked=!!s.u;$('fmtStrike').checked=!!s.st;
  $('fmtFont').value=s.ff||'';$('fmtSize').value=s.fs||13;
  $('fmtColor').value=s.fc||'#333333';$('fmtBg').value=s.bg||'#ffffff';
  $('fmtApply').onclick=()=>{
    if(isProtected()){toast('工作表已保护');return}
    pushUndo();
    selStyle(s2=>{
      s2.nf=$('fmtNf').value||undefined;
      s2.ha=$('fmtHa').value;s2.va=$('fmtVa').value;
      s2.wrap=$('fmtWrap').checked?1:undefined;
      s2.b=$('fmtBold').checked?1:undefined;
      s2.i=$('fmtItalic').checked?1:undefined;
      s2.u=$('fmtUnderline').checked?1:undefined;
      s2.st=$('fmtStrike').checked?1:undefined;
      s2.ff=$('fmtFont').value||undefined;
      s2.fs=+$('fmtSize').value||undefined;
      s2.fc=$('fmtColor').value;
      s2.bg=$('fmtBg').value;
    });
    closeModal('modalFormat');
    toast('单元格格式已应用');
  };
}

/* ================= 函数向导（搜索 + 说明 + 一键插入） =================
   清单来源：内置 40 高频函数（手写中文说明/模板）+ 82 扩展函数（15-functions 导出）
   全部 505 函数可直接输入（引擎均支持），向导解决"可发现性" */
const FX_HELP={
  /* 数学统计 */
  SUM:['数学','区域求和','=SUM(B2:B10)'],
  AVERAGE:['数学','算术平均值','=AVERAGE(B2:B10)'],
  COUNT:['统计','数值单元格计数','=COUNT(B2:B10)'],
  COUNTA:['统计','非空单元格计数','=COUNTA(A2:A10)'],
  MAX:['数学','最大值','=MAX(B2:B10)'],
  MIN:['数学','最小值','=MIN(B2:B10)'],
  ROUND:['数学','四舍五入到指定位数','=ROUND(A1,2)'],
  ABS:['数学','绝对值','=ABS(A1)'],
  SUMPRODUCT:['数学','对应元素乘积求和（加权/计数常用）','=SUMPRODUCT(A2:A10,B2:B10)'],
  SUBTOTAL:['扩展','分类小计（1-11 聚合代码）','=SUBTOTAL(9,B2:B10)'],
  /* 逻辑 */
  IF:['逻辑','条件判断','=IF(A1>=60,"及格","不及格")'],
  IFS:['逻辑','多条件顺序判断','=IFS(A1>=90,"优",A1>=60,"及格",TRUE(),"不及格")'],
  IFERROR:['逻辑','错误时返回备用值','=IFERROR(A1/B1,0)'],
  IFNA:['逻辑','#N/A 时返回备用值','=IFNA(VLOOKUP(...),"未找到")'],
  AND:['逻辑','全部条件为真','=AND(A1>0,B1>0)'],
  OR:['逻辑','任一条件为真','=OR(A1>0,B1>0)'],
  /* 查找引用 */
  VLOOKUP:['查找','垂直查找（末参数 FALSE() 为精确匹配）','=VLOOKUP("关键词",A2:C10,3,FALSE())'],
  XLOOKUP:['查找','现代查找（双向/未找到默认值）','=XLOOKUP("关键词",A2:A10,C2:C10,"未找到")'],
  INDEX:['查找','按位置取值','=INDEX(B2:B10,3)'],
  MATCH:['查找','定位首个匹配位置','=MATCH("关键词",A2:A10,0)'],
  INDIRECT:['查找','文本转单元格引用','=INDIRECT("B"&A1)'],
  ROW:['查找','返回行号','=ROW()'],
  COLUMN:['查找','返回列号','=COLUMN()'],
  /* 文本 */
  TEXTJOIN:['文本','分隔符合并（可忽略空值）','=TEXTJOIN(",",TRUE,A2:A10)'],
  CONCAT:['文本','连接多段文本','=CONCAT(A1,"-",B1)'],
  LEFT:['文本','左侧截取 N 字符','=LEFT(A1,3)'],
  RIGHT:['文本','右侧截取 N 字符','=RIGHT(A1,3)'],
  MID:['文本','中间截取','=MID(A1,2,5)'],
  LEN:['文本','文本长度','=LEN(A1)'],
  TRIM:['文本','去除首尾空格','=TRIM(A1)'],
  UPPER:['文本','转大写','=UPPER(A1)'],
  PROPER:['文本','首字母大写','=PROPER(A1)'],
  SUBSTITUTE:['文本','替换文本','=SUBSTITUTE(A1,"旧","新")'],
  FIND:['文本','查找位置（区分大小写）','=FIND("x",A1)'],
  TEXT:['文本','数值转指定格式文本','=TEXT(A1,"0.00")'],
  /* 日期时间 */
  TODAY:['日期','今天日期（序列号）','=TODAY()'],
  NOW:['日期','当前日期时间','=NOW()'],
  DATE:['日期','年月日构造日期','=DATE(2026,1,1)'],
  YEAR:['日期','提取年份','=YEAR(A1)'],
  MONTH:['日期','提取月份','=MONTH(A1)'],
  DAY:['日期','提取日','=DAY(A1)'],
  /* 财务 */
  PMT:['财务','贷款分期还款额','=PMT(利率/12,期数,-本金)'],
  FV:['财务','未来值','=FV(利率,期数,-每期,-现值)'],
  PV:['财务','现值','=PV(利率,期数,-每期)'],
  NPV:['财务','净现值','=NPV(利率,现金流区域)'],
  IRR:['财务','内部收益率','=IRR(B2:B10)'],
};
function openFxWizard(){
  openModal('modalFx');
  const list=$('fxList');
  const ext=(window.MX&&MX._extFns)||[];
  /* 内置说明字典 + 扩展函数（带类别标记） */
  const all=[];
  for(const n in FX_HELP)all.push({name:n,cat:FX_HELP[n][0],desc:FX_HELP[n][1],tpl:FX_HELP[n][2]});
  ext.forEach(n=>{if(!FX_HELP[n])all.push({name:n,cat:'扩展',desc:'扩展函数（金融债券/动态数组/统计桥接族）',tpl:'='+n+'(...)'});});
  all.sort((a,b)=>a.name.localeCompare(b.name));
  list.dataset.all=JSON.stringify(all);
  $('fxSearch').value='';
  renderFxList(all);
  $('fxSearch').oninput=()=>{
    const q=$('fxSearch').value.trim().toUpperCase();
    const hit=q?all.filter(x=>x.name.includes(q)||x.desc.toUpperCase().includes(q)||x.cat===q):all;
    renderFxList(hit);
  };
  $('fxInsert').disabled=true;
  let picked=null;
  list.onclick=e=>{
    const el=e.target.closest('.fxItem');
    if(!el)return;
    list.querySelectorAll('.fxItem').forEach(x=>x.style.background='');
    el.style.background='#d5e5f7';
    picked=all[+el.dataset.n];
    $('fxDesc').innerHTML='<b style="color:#1a5fb4">'+esc(picked.name)+'</b> <span style="color:#888">['+esc(picked.cat)+']</span><br>'+esc(picked.desc)+'<br><code style="background:#f0f3f6;padding:2px 6px;border-radius:4px">'+esc(picked.tpl)+'</code>';
    $('fxInsert').disabled=false;
  };
  list.ondblclick=e=>{
    const el=e.target.closest('.fxItem');
    if(el){picked=all[+el.dataset.n];insertFx(picked.tpl);}
  };
  $('fxInsert').onclick=()=>{if(picked)insertFx(picked.tpl)};
}
function renderFxList(items){
  $('fxList').innerHTML=items.map((x,i)=>
    '<div class="fxItem" data-n="'+i+'" style="padding:4px 10px;cursor:pointer;border-bottom:1px solid #f0f3f6">'+
    '<b>'+esc(x.name)+'</b> <span style="color:#888;font-size:11px">['+esc(x.cat)+'] '+esc(x.desc.slice(0,24))+'</span></div>').join('');
}
function insertFx(tpl){
  closeModal('modalFx');
  startEdit(tpl);   /* 覆盖式插入公式模板，用户补全参数 */
}
document.addEventListener('keydown',e=>{
  if((e.ctrlKey||e.metaKey)&&e.shiftKey&&e.key.toLowerCase()==='f'&&document.activeElement.tagName!=='INPUT'){
    e.preventDefault();openFxWizard();
  }
});
function setNumFmt(v){selStyle(s=>{if(v)s.nf=v;else delete s.nf});autosave()}
function decShift(d){
  pushUndo();
  for(let r=sel.r1;r<=sel.r2;r++)for(let c=sel.c1;c<=sel.c2;c++){
    const cell=getCell(r,c);if(!cell)continue;
    if(!cell.s)cell.s={};
    const curNf=cell.s.nf||'';
    let dec=2,type='num';
    if(curNf.startsWith('num:'))dec=+curNf.split(':')[1];
    else if(curNf.startsWith('pct:')){dec=+curNf.slice(4);type='pct'}
    else if(curNf.startsWith('cur:')){dec=+curNf.split(':')[2];type='cur'}
    else if(curNf==='')dec=0;
    dec=clamp(dec+d,0,8);
    cell.s.nf=type==='pct'?'pct:'+dec:type==='cur'?'cur:¥:'+dec:'num:'+dec;
  }
  recalcAll();autosave();
}
function zoomBy(dir){WB.zoom=clamp(WB.zoom*(dir>0?1.1:0.9),0.4,2.5);gridInnerZoom()}
function gridInnerZoom(){$('gridInner').style.zoom=WB.zoom;$('zoomVal').textContent=Math.round(WB.zoom*100)+'%';updateSelBox()}
$('zoomIn').addEventListener('click',()=>zoomBy(1));
$('zoomOut').addEventListener('click',()=>zoomBy(-1));

/* ================= 弹窗 ================= */
function modalOpen(){return!!document.querySelector('.modal[style*="flex"]')}
function openModal(id){closeModal();$(id).style.display='flex';const inp=$(id).querySelector('input[type=text],input[type=password]');if(inp){inp.focus();inp.select()}}
function closeModal(){document.querySelectorAll('.modal').forEach(m=>m.style.display='none')}
document.querySelectorAll('[data-close]').forEach(b=>b.addEventListener('click',closeModal));
document.querySelectorAll('.modal').forEach(m=>m.addEventListener('mousedown',e=>{if(e.target===m)closeModal()}));
$('btnFindNext').addEventListener('click',findNext);
$('btnRepAll').addEventListener('click',replaceAll);
$('findWhat').addEventListener('keydown',e=>{if(e.key==='Enter')findNext();e.stopPropagation()});
function toast(msg){const t=$('toast');t.textContent=msg;t.style.display='block';clearTimeout(t._t);t._t=setTimeout(()=>t.style.display='none',1600)}

/* ================= 应用内对话框（MX.ui） ================= */
function mxAsk(opt){
  return new Promise(res=>{
    let settled=false;
    const done=v=>{if(settled)return;settled=true;clearInterval(poll);closeModal();ok.onclick=null;inp.onkeydown=null;res(v)};
    $('mxAskTitle').textContent=opt.title||'提示';
    $('mxAskMsg').textContent=opt.msg||'';
    const row=$('mxAskInputRow'),inp=$('mxAskInput'),ok=$('mxAskOk');
    if(opt.input){row.style.display='flex';inp.value=opt.def!=null?String(opt.def):''}
    else{row.style.display='none';inp.value=''}
    openModal('mxAskModal');
    ok.onclick=()=>done(opt.input?inp.value:true);
    inp.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();ok.click()}if(e.key==='Escape')done(opt.input?null:false)};
    const poll=setInterval(()=>{const m=$('mxAskModal');if(m.style.display==='none'||!m.style.display)done(opt.input?null:false)},120);
  });
}
window.MX=window.MX||{};
MX.ui={
  confirm:(msg,title)=>mxAsk({title:title||'确认',msg}),
  prompt:(msg,def,title)=>mxAsk({title:title||'输入',msg,input:true,def}),
  alert:(msg,title)=>mxAsk({title:title||'提示',msg}),
};

/* ================= 缩放滚轮 ================= */
$('gridWrap').addEventListener('wheel',e=>{if(e.ctrlKey){e.preventDefault();zoomBy(e.deltaY<0?1:-1)}},{passive:false});

/* ================= Electron 桥 ================= */
function bindElectronBridge(){
  if(!window.excelmaster)return;
  window.excelmaster.onOpenFile(payload=>{
    if(!payload)return;
    openXLSXFromBuffer(new Uint8Array(payload.buf),payload.name);
  });
  window.excelmaster.onMenuAction(action=>{
    switch(action){
      case 'new':newWorkbook(true);break;
      case 'open':openLocalXLSX();break;
      case 'save':saveXLSX();break;
      case 'save-json':saveJSON();break;
      case 'export-csv':exportCSV();break;
      case 'import-csv':$('fileCSV').click();break;
      case 'export-pdf':openPrint();break;
      case 'print':openPrint();break;
      case 'undo':doUndo();break;
      case 'redo':doRedo();break;
      case 'cut':document.execCommand('cut');break;
      case 'copy':document.execCommand('copy');break;
      case 'paste':document.execCommand('paste');break;
      case 'format-painter':formatPainter();break;
      case 'find':openModal('modalFind');break;
      case 'selectall':setSel(0,0,SH().nr-1,SH().nc-1);break;
      case 'zoom-in':zoomBy(1);break;
      case 'zoom-out':zoomBy(-1);break;
      case 'zoom-reset':WB.zoom=1;gridInnerZoom();break;
      case 'freeze-row':setFreeze('row');break;
      case 'freeze-col':setFreeze('col');break;
      case 'freeze-none':setFreeze('none');break;
      case 'insert-chart':openChartModal();break;
      case 'insert-sheet':insertSheetAt(-1);break;
      case 'fx':openModal('modalHelp');break;
      case 'merge':toggleMerge();break;
      case 'bold':toggleStyle('b');break;
      case 'italic':toggleStyle('i');break;
      case 'underline':toggleStyle('u');break;
      case 'numfmt':setNumFmt('num:2');break;
      case 'hide-rows':hideRows(true);break;
      case 'unhide-rows':hideRows(false);break;
      case 'hide-cols':hideCols(true);break;
      case 'unhide-cols':hideCols(false);break;
      case 'sort-asc':sortSel(1);break;
      case 'sort-desc':sortSel(-1);break;
      case 'cf':window.openCFPanel&&window.openCFPanel();break;
      case 'dv':window.openDVPanel&&window.openDVPanel();break;
      case 'filter':window.toggleFilter&&window.toggleFilter();break;
      case 'protect':protectSheet();break;
      case 'encrypt':window.exportEncrypted&&window.exportEncrypted();break;
      case 'comments':window.viewAllNotes&&window.viewAllNotes();break;
      case 'about':case 'functions':case 'shortcuts':openModal('modalHelp');break;
    }
  });
}

/* ================= 新建/初始化 ================= */
async function newWorkbook(ask){
  if(ask&&!(await MX.ui.confirm('新建空白工作簿？当前内容将被替换（请先保存）。','新建工作簿')))return;
  WB={name:'工作簿1',sheets:[newSheet('Sheet1')],active:0,zoom:1};
  undoStack=[];redoStack=[];
  hfBuild();buildGrid();renderTabs();autosave();
  toast('已新建空白工作簿');
}
function loadDemo(){
  WB={name:'示例工作簿',sheets:[newSheet('Sheet1')],active:0,zoom:1};
  syncTitle();
  demoData();hfBuild();buildGrid();renderTabs();autosave();
  toast('已载入示例工作簿');
}
function demoData(){
  const s=WB.sheets[0];
  const put=(r,c,v,st)=>{const cell=ensureCell(r,c);cell.v=v;if(st)cell.s=st};
  const head={b:1,bg:'#1a5fb4',fc:'#ffffff',ha:'center'};
  put(0,0,'产品',head);put(0,1,'一月',head);put(0,2,'二月',head);put(0,3,'三月',head);put(0,4,'平均',head);put(0,5,'总计',head);
  const data=[['笔记本电脑',186,205,232],['智能手机',320,356,401],['平板电脑',142,128,167],['智能手表',98,121,144],['无线耳机',210,243,268]];
  data.forEach((row,i)=>{put(i+1,0,row[0]);put(i+1,1,row[1]);put(i+1,2,row[2]);put(i+1,3,row[3]);put(i+1,4,`=AVERAGE(B${i+2}:D${i+2})`);put(i+1,5,`=SUM(B${i+2}:D${i+2})`)});
  put(6,0,'合计');
  put(6,1,'=SUM(B2:B6)');put(6,2,'=SUM(C2:C6)');put(6,3,'=SUM(D2:D6)');
  put(6,4,'=AVERAGE(B7:D7)');put(6,5,'=SUM(B2:D6)');
  put(8,0,'综合指标');put(8,1,'最高月销');put(8,2,'=MAX(B2:D6)');
  put(9,0,'制表日期');put(9,1,'=TODAY()');
  put(10,0,'排名演示');put(10,1,'=RANK(B2,B$2:B$6,0)');
  put(11,0,'VLOOKUP');put(11,1,'=VLOOKUP("智能手机",A2:B6,2,FALSE)');
  put(12,0,'INDEX+MATCH');put(12,1,'=INDEX(B2:B6,MATCH("无线耳机",A2:A6,0))');
  put(13,0,'文本函数');put(13,1,'=PROPER("hello excelmaster")');
  put(14,0,'条件评级');put(14,1,'=IF(B2>=200,"热销","常规")');
  s.charts.push({id:'chdemo',type:'column',title:'季度销量对比',range:[0,5,0,3],x:580,y:60,w:480,h:300});
  s.colW[0]=110;s.colW[1]=90;s.colW[5]=90;
  s.freeze={r:0,c:-1};
}

/* ================= 注册插件 UI ================= */
function registerPluginUI(){
  if(!window.MX||!MX.plug)return;
  const items=MX.plug._ribbonItems||[];
  const rb=$('ribbonBody');
  if(rb&&items.length){
    /* 追加到最后一个选项卡集合末尾（"插件"组） */
    const sets=rb.querySelectorAll('.rgroupset');
    const last=sets[sets.length-1]||rb;
    const g=document.createElement('div');g.className='rgroup';
    const it=document.createElement('div');it.className='rItems';g.appendChild(it);
    const lb=document.createElement('div');lb.className='rLabel';lb.textContent='插件';g.appendChild(lb);
    items.forEach(it2=>{
      const b=document.createElement('button');b.className='tbtn';
      b.innerHTML=(it2.icon?it2.icon+' ':'')+esc(it2.label);
      b.title=it2.label+(it2.group?`（${it2.group}）`:'');
      b.onclick=it2.fn;it.appendChild(b);
    });
    last.appendChild(g);
    MENUS['插件']=items.map(it2=>({label:(it2.icon?it2.icon+' ':'')+it2.label,fn:it2.fn}));
    buildMenus();
  }
  const ctxList=MX.plug._ctxItems||[];
  window._pluginCtxItems=ctxList;
  try{if(MX.i18n)MX.i18n.apply();}catch(e){console.warn('i18n apply:',e);}
  for(const s of MX.plug._shortcuts||[]){
    document.addEventListener('keydown',e=>{
      const parts=s.key.toLowerCase().split('+');
      const wantCtrl=parts.includes('ctrl'),wantShift=parts.includes('shift'),wantAlt=parts.includes('alt');
      const k=parts[parts.length-1].toLowerCase();
      if(e.ctrlKey===wantCtrl&&e.shiftKey===wantShift&&e.altKey===wantAlt&&e.key.toLowerCase()===k){
        e.preventDefault();s.fn();
      }
    });
  }
}
async function startApp(){
  try{
    buildMenus();buildRibbon();
    const restored = loadAuto();
    if(!restored){
      WB={name:'工作簿1',sheets:[newSheet('Sheet1')],active:0,zoom:1};
    }
    syncTitle();
    if(!WB.sheets[WB.active].nc)WB.sheets[WB.active].nc=32;
    if(!WB.sheets[WB.active].nr)WB.sheets[WB.active].nr=120;
    WB.sheets.forEach(s=>{if(!s.rowHid)s.rowHid={};if(!s.colHid)s.colHid={};if(!s.freeze)s.freeze={r:-1,c:-1}});
    hfBuild();buildGrid();renderTabs();
    if(restored)toast('已恢复上次会话：'+(WB.name||'工作簿')+'（'+WB.sheets.length+' 个工作表）');
    window.addEventListener('beforeunload',()=>{try{localStorage.setItem('excelmaster-autosave',JSON.stringify(WB))}catch(_){}});
    document.addEventListener('contextmenu',e=>{if(!e.target.closest('#grid')&&!e.target.closest('.sTab'))e.preventDefault()});
    bindElectronBridge();
    if(window.MX&&MX.plug){
      try{
        await MX.plug.boot(WB);
      }catch(e){console.warn('plugin boot:',e);}
      if(MX._pendingHFFns&&window.HyperFormula&&HF.customFunctions){
        try{
          const cf={};
          for(const [name,fn] of Object.entries(MX._pendingHFFns))cf[name]=fn;
          HF.customFunctions(cf);
          hfBuild();
          refreshAll();
        }catch(e){console.warn('HF customFunctions:',e);}
      }
      try{registerPluginUI();}catch(e){console.warn('registerPluginUI:',e);}
    }
    const m=$('loadMask');m.classList.add('hide');setTimeout(()=>m.remove(),300);
    toast('已就绪 · 505 函数 · 13 种图表 · 冻结/格式刷/保护/透视表 · xlsx/xls/csv/pdf');
  }catch(e){
    document.getElementById('loadMask').innerHTML='<div style="color:#c0392b">初始化失败：'+(e.message||e)+'</div>';
  }
}
/* HF 就绪后启动 */
if(typeof HF!=='undefined'&&HF&&HF.version){
  startApp();
}else{
  window.addEventListener('load',startApp);
}
