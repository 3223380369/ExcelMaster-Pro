/*
 * 85-pivot.js — 数据透视表（对标 Excel 数据透视向导）
 *
 * 流程：选中含表头的数据区域 → 工具栏/右键「数据透视表…」→ 配置
 *       行字段 / 列字段 / 值字段 / 聚合方式 → 生成「透视表-N」新工作表。
 *
 * 聚合方式：SUM 求和 · COUNT 计数 · AVG 平均 · MAX 最大 · MIN 最小
 * 输出布局：
 *   有列字段：交叉表（行字段值 × 列字段值），含最右总计列 + 最底总计行
 *   无列字段：单列汇总（行字段 + 聚合值），含总计行
 *
 * 依赖主应用全局：WB/SH/newSheet/uniqueSheetName/getCell/cellVal/
 *   refStr/hfBuild/buildGrid/renderTabs/pushUndoWB/autosave/toast/esc/MX.ui
 */
MX.plug.register({
  name: 'pivot',
  version: '1.0.0',
  init(){
    const AGG = {
      SUM:   { label:'求和',  run:a => a.length ? a.reduce((x,y)=>x+y,0) : 0 },
      COUNT: { label:'计数',  run:a => a.length },
      AVG:   { label:'平均',  run:a => a.length ? a.reduce((x,y)=>x+y,0)/a.length : 0 },
      MAX:   { label:'最大',  run:a => a.length ? Math.max(...a) : '' },
      MIN:   { label:'最小',  run:a => a.length ? Math.min(...a) : '' }
    };

    /* ---------- 从选区/范围提取记录集（参数化以支持刷新） ---------- */
    function readRange(si, rg){
      const s=WB.sheets[si];
      if(!s) return null;
      const r1=rg[0],r2=rg[1],c1=rg[2],c2=rg[3];
      if(r1===r2&&c1===c2) return null;
      const header=[], rows=[];
      for(let c=c1;c<=c2;c++){
        let h=cellVal(r1,c,si);
        if(h===''||isErr(h)) h=colName(c);
        header.push(String(h));
      }
      for(let r=r1+1;r<=r2;r++){
        let has=false;
        const rec={};
        for(let c=c1;c<=c2;c++){
          let v=cellVal(r,c,si);
          if(isErr(v)) v='';
          if(v!=='') has=true;
          rec[c-c1]=v;
        }
        if(has) rows.push(rec);
      }
      return rows.length ? { header, rows } : null;
    }
    function readSelection(){
      return readRange(WB.active,[sel.r1,sel.r2,sel.c1,sel.c2]);
    }

    /* ---------- 聚合 ---------- */
    function aggregate(rows, rowField, colField, valField, aggKey){
      const num = v => typeof v==='number' ? v : (Number(String(v).replace(/[¥,]/g,''))||0);
      const rowKeys=[], colKeys=[];
      const seenRow=new Set(), seenCol=new Set();
      const cellMap=new Map();                                /* "rowKey|colKey" → 数组 */
      for(const rec of rows){
        const rk=String(rec[rowField]??'');
        const ck=colField===undefined ? '' : String(rec[colField]??'');
        if(!seenRow.has(rk)){ seenRow.add(rk); rowKeys.push(rk); }
        if(colField!==undefined && !seenCol.has(ck)){ seenCol.add(ck); colKeys.push(ck); }
        const k=rk+'\u0001'+ck;
        if(!cellMap.has(k)) cellMap.set(k, []);
        const v=rec[valField];
        cellMap.get(k).push(aggKey==='COUNT' ? 1 : (v===''||v===null||v===undefined ? 0 : (aggKey==='MAX'||aggKey==='MIN' ? (typeof v==='number'?v:Number(v)||num(v)) : num(v))));
      }
      const aggFn=AGG[aggKey].run;
      const data=new Map();
      for(const [k,arr] of cellMap) data.set(k, aggFn(arr));
      /* 总计：按行/列收集全部样本桶后再聚合（AVG 语义正确：总体平均而非平均的平均；
         修复原实现 Map 逐桶 set 覆盖导致总计变成最后一个桶的值） */
      const rowBuckets=new Map(), colBuckets=new Map();
      for(const [k,arr] of cellMap){
        const i=k.indexOf('\u0001');
        const rk=k.slice(0,i), ck=k.slice(i+1);
        if(!rowBuckets.has(rk)) rowBuckets.set(rk, []);
        rowBuckets.get(rk).push(...arr);
        if(ck!==''){
          if(!colBuckets.has(ck)) colBuckets.set(ck, []);
          colBuckets.get(ck).push(...arr);
        }
      }
      const rowTotal=new Map(), colTotal=new Map();
      for(const [rk,arr] of rowBuckets) rowTotal.set(rk, aggFn(arr));
      for(const [ck,arr] of colBuckets) colTotal.set(ck, aggFn(arr));
      const grand=aggFn(Array.from(cellMap.values()).flat());
      return { rowKeys, colKeys, data, rowTotal, colTotal, grand };
    }

    /* ---------- 渲染透视结果到指定工作表（直接操作 sh.cells，不依赖全局活动表） ---------- */
    function renderPivotInto(sh,res,meta){
      const put=(r,c,v,st)=>{
        const k=key(r,c);
        const cell=sh.cells[k]=sh.cells[k]||{v:''};
        cell.v=v;
        if(st) cell.s=st;
      };
      const head={b:1,bg:'#1a5fb4',fc:'#ffffff',ha:'center'};
      const subHead={b:1,bg:'#d5e5f7'};
      let r=0,c=0;
      put(r,c++,meta.rowField+' \\ '+(meta.colField!==undefined?meta.colField:'值'), head);
      for(const ck of res.colKeys) put(r,c++,ck, head);
      put(r,c++,'总计', head);
      r++;
      for(const rk of res.rowKeys){
        c=0;
        put(r,c++,rk, subHead);
        for(const ck of res.colKeys) put(r,c++, res.data.get(rk+'\u0001'+ck)??'', null);
        put(r,c++, res.rowTotal.get(rk)??'', subHead);
        r++;
      }
      c=0;
      put(r,c++,'总计', subHead);
      for(const ck of res.colKeys) put(r,c++, res.colTotal.get(ck)??'', subHead);
      put(r,c++, res.grand, {b:1});
      r+=2;
      put(r,0, meta.agg+'('+meta.valField+') · 行字段:'+meta.rowField+(meta.colField!==undefined?' · 列字段:'+meta.colField:''), {i:1,fc:'#888'});
      sh.colW[0]=120;
      for(let i=1;i<=res.colKeys.length+1;i++) sh.colW[i]=90;
    }
    function writePivot(res, meta, srcInfo){
      pushUndoWB();
      const name=uniqueSheetName('透视表');
      const sh=newSheet(name);
      renderPivotInto(sh,res,meta);
      sh.pivot=srcInfo;                                   /* 保存数据源元数据，支持刷新 */
      WB.sheets.push(sh);
      WB.active=WB.sheets.length-1;
      undoStack=[]; redoStack=[];
      hfBuild(); buildGrid(); renderTabs(); autosave();
      toast('透视表已生成：'+name+'（'+res.rowKeys.length+' 行 × '+res.colKeys.length+' 列）· 右键标签可刷新');
    }

    /* ---------- 刷新透视表（重新读取源范围聚合，供标签右键菜单调用） ---------- */
    MX._pivotRefresh=(idx)=>{
      const sh=WB.sheets[idx];
      if(!sh||!sh.pivot){ toast('此工作表不是透视表'); return; }
      const pv=sh.pivot;
      const src=readRange(pv.srcSheet,pv.src);
      if(!src){ toast('透视源数据为空，无法刷新'); return; }
      pushUndoWB();
      sh.cells={}; sh.merges=[]; sh.charts=[];
      const res=aggregate(src.rows,pv.rowIdx,pv.colIdx,pv.valIdx,pv.aggKey);
      renderPivotInto(sh,res,{
        rowField:pv.header[pv.rowIdx],
        colField:pv.colIdx===undefined?undefined:pv.header[pv.colIdx],
        valField:pv.header[pv.valIdx],
        agg:AGG[pv.aggKey].label
      });
      if(idx===WB.active){ hfBuild(); buildGrid(); }
      renderTabs(); autosave();
      toast('透视表已刷新（'+res.rowKeys.length+' 行 × '+res.colKeys.length+' 列）');
    };

    /* ---------- 配置弹窗（拖拽向导：字段拖入行/列/值区，点击 chip 默认进行区） ---------- */
    let pvMask=null;
    function ensureDialog(){
      if(pvMask) return pvMask;
      const css=document.createElement('style');
      css.textContent=[
        '#pvMask{position:fixed;inset:0;background:rgba(15,35,60,.45);z-index:4500;display:none;align-items:center;justify-content:center}',
        '#pvMask.open{display:flex}',
        '#pvBox{background:#fff;border-radius:10px;width:470px;box-shadow:0 20px 60px rgba(0,0,0,.35);overflow:hidden}',
        '#pvBox h3{padding:14px 20px;margin:0;font-size:15px;color:#1a5fb4;border-bottom:1px solid #e8ecef}',
        '#pvBox .pvBody{padding:14px 20px;display:flex;flex-direction:column;gap:10px}',
        '#pvFields{display:flex;flex-wrap:wrap;gap:6px;min-height:34px;padding:8px;background:#f4f7fa;border:1px dashed #b9c6d3;border-radius:6px}',
        '.pvChip{display:inline-block;padding:3px 10px;background:#fff;border:1px solid #9fb8cd;border-radius:12px;font-size:12px;cursor:grab;user-select:none}',
        '.pvChip:hover{background:#e8f1fb}',
        '.pvZoneRow{display:flex;align-items:center;gap:8px}',
        '.pvZoneRow>label{width:56px;text-align:right;color:#555;flex:none;font-size:13px}',
        '.pvZone{flex:1;min-height:34px;padding:5px 8px;background:#fbfcfe;border:1.5px dashed #b9c6d3;border-radius:6px;display:flex;flex-wrap:wrap;gap:6px;align-items:center;cursor:pointer;font-size:12px;color:#aaa}',
        '.pvZone.drag{border-color:#1a5fb4;background:#e8f1fb}',
        '.pvZone .pvChip{cursor:default}',
        '.pvZone .pvClear{margin-left:auto;color:#c0392b;cursor:pointer;padding:0 4px;font-weight:700}',
        '.pvZoneRow select{flex:1;height:30px;border:1px solid #cfd8e0;border-radius:5px;padding:0 6px;outline:none}',
        '#pvBox .pvHint{font-size:11px;color:#999}',
        '#pvBox .pvFoot{padding:12px 20px;border-top:1px solid #e8ecef;display:flex;gap:10px;justify-content:flex-end}',
        '#pvBox button{padding:7px 18px;border-radius:5px;border:1px solid #1a5fb4;cursor:pointer}',
        '#pvOk{background:#1a5fb4;color:#fff}',
        '#pvCancel{background:#fff;color:#1a5fb4}',
        '#pvMsg{color:#c0392b;font-size:12px;min-height:16px}'
      ].join('\n');
      document.head.appendChild(css);
      const mask=document.createElement('div'); mask.id='pvMask';
      mask.innerHTML=[
        '<div id="pvBox">',
        '<h3>数据透视表 · 拖拽字段配置</h3>',
        '<div class="pvBody">',
        '<div class="pvHint">拖拽下方字段到行/列/值区（点击字段默认放入行区；点区内的 ✕ 移除）</div>',
        '<div id="pvFields"></div>',
        '<div class="pvZoneRow"><label>行字段</label><div class="pvZone" id="pvRowZone" data-i="-1">拖入分类字段</div></div>',
        '<div class="pvZoneRow"><label>列字段</label><div class="pvZone" id="pvColZone" data-i="-1">拖入（可选）</div></div>',
        '<div class="pvZoneRow"><label>值字段</label><div class="pvZone" id="pvValZone" data-i="-1">拖入数值字段</div></div>',
        '<div class="pvZoneRow"><label>聚合</label><select id="pvAgg"></select></div>',
        '<div id="pvMsg"></div>',
        '</div>',
        '<div class="pvFoot"><button id="pvCancel">取消</button><button id="pvOk">生成透视表</button></div>',
        '</div>'
      ].join('');
      document.body.appendChild(mask);
      mask.addEventListener('mousedown', e=>{ if(e.target===mask) closeDialog(); });
      $('pvCancel').onclick=closeDialog;
      pvMask=mask;
      return mask;
    }
    function closeDialog(){ if(pvMask) pvMask.classList.remove('open'); }
    const ZONE_EMPTY={pvRowZone:'拖入分类字段',pvColZone:'拖入（可选）',pvValZone:'拖入数值字段'};
    function assignZone(zoneId,i,header){
      const zone=$(zoneId);
      zone.dataset.i=String(i);
      zone.innerHTML='<span class="pvChip">'+esc(header[i])+'</span><span class="pvClear" title="移除">✕</span>';
      zone.querySelector('.pvClear').addEventListener('click',e=>{
        e.stopPropagation();
        zone.dataset.i='-1';
        zone.innerHTML=ZONE_EMPTY[zoneId];
      });
    }

    function openPivotDialog(){
      const sel0=readSelection();
      if(!sel0){ toast('请先选中含表头的数据区域（至少 2 行 × 1 列）'); return; }
      ensureDialog();
      const { header, rows }=sel0;
      const fields=$('pvFields');
      fields.innerHTML=header.map((h,i)=>
        '<span class="pvChip" draggable="true" data-i="'+i+'" title="拖拽到行/列/值区；点击放入行区">'+esc(h)+'</span>').join('');
      ['pvRowZone','pvColZone','pvValZone'].forEach(id=>{
        const z=$(id);
        z.dataset.i='-1';
        z.innerHTML=ZONE_EMPTY[id];
        z.addEventListener('dragover',e=>{e.preventDefault();z.classList.add('drag')});
        z.addEventListener('dragleave',()=>z.classList.remove('drag'));
        z.addEventListener('drop',e=>{
          e.preventDefault();z.classList.remove('drag');
          const i=+e.dataTransfer.getData('text/plain');
          if(!isNaN(i)&&header[i]!==undefined)assignZone(z.id,i,header);
        });
      });
      fields.querySelectorAll('.pvChip').forEach(ch=>{
        ch.addEventListener('dragstart',e=>e.dataTransfer.setData('text/plain',ch.dataset.i));
        ch.addEventListener('click',()=>assignZone('pvRowZone',+ch.dataset.i,header));
      });
      $('pvAgg').innerHTML=Object.keys(AGG).map(k=>AGG[k].label+' ('+k+')').join('');
      $('pvAgg').value='0';
      $('pvMsg').textContent='';
      $('pvMask').classList.add('open');
      $('pvOk').onclick=()=>{
        const rowIdx=+$('pvRowZone').dataset.i;
        const valIdx=+$('pvValZone').dataset.i;
        const colIdxP=+$('pvColZone').dataset.i;
        if(rowIdx<0){$('pvMsg').textContent='请配置行字段';return}
        if(valIdx<0){$('pvMsg').textContent='请配置值字段';return}
        const aggKey=['SUM','COUNT','AVG','MAX','MIN'][+$('pvAgg').value];
        const colField=colIdxP<0?undefined:colIdxP;
        if(colField!==undefined&&(colField===rowIdx||colField===valIdx)){
          $('pvMsg').textContent='列字段不能与行/值字段相同';return;
        }
        const res=aggregate(rows, rowIdx, colField, valIdx, aggKey);
        closeDialog();
        writePivot(res, {
          rowField:header[rowIdx],
          colField:colField===undefined?undefined:header[colField],
          valField:header[valIdx],
          agg:AGG[aggKey].label
        },{
          src:[sel.r1,sel.r2,sel.c1,sel.c2],
          srcSheet:WB.active,
          header,
          rowIdx, colIdx:colField, valIdx, aggKey
        });
      };
    }

    /* ---------- 入口注册 ---------- */
    MX.plug.addRibbon({ group:'data', label:'透视表', icon:'🧮', fn:openPivotDialog });
    MX.plug.addContextMenu({ label:'数据透视表…', fn:openPivotDialog });
    MX.plug.addShortcut({ key:'Ctrl+Alt+P', fn:openPivotDialog });

    /* 编程接口（宏可用） */
    window.openPivotDialog=openPivotDialog;

    console.log('[pivot] 数据透视表就绪');
  }
});
