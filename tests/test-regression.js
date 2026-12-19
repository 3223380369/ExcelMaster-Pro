/* 回归测试：名称框导航 + 透视渲染 + 关键静态断言 */
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').join(__dirname, '..') + require('path').sep;
const SRC = ['01-core','02-undo','03-grid','04-edit','05-clipboard','06-charts','07-print','08-io','09-ui'].map(f=>fs.readFileSync(ROOT+'src/js/'+f+'.js','utf-8')).join('\n');
let pass = 0, fail = 0;
const t = (n, got, want) => {
  const ok = JSON.stringify(got) === JSON.stringify(want);
  console.log((ok ? 'PASS' : 'FAIL') + ' ' + n + ' → ' + String(JSON.stringify(got)).slice(0, 70) + (ok ? '' : ' 期望 ' + JSON.stringify(want)));
  ok ? pass++ : fail++;
};
const html = fs.readFileSync(ROOT+'index.html', 'utf-8');
const pj = fs.readFileSync(ROOT+'plugins/85-pivot.js', 'utf-8');
function extractBal(src, marker) {
  const i = src.indexOf(marker);
  let depth = 0, started = false;
  for (let j = i; j < src.length; j++) {
    if (src[j] === '{') { depth++; started = true; }
    else if (src[j] === '}') { depth--; if (started && depth === 0) return src.slice(i, j + 1); }
  }
}
/* N 组：parseNav */
const WB = { sheets: [{ name: 'Sheet1' }, { name: '销售数据' }], active: 0 };
const colIdx = s => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; };
const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
const ctx = { console, WB, colIdx, clamp };
ctx.globalThis = ctx;
vm.createContext(ctx);
vm.runInContext(extractBal(SRC, 'function parseNav('), ctx);
t('N1 A5', (() => { const r = ctx.parseNav('A5'); return [r && r.r1, r && r.c1, r && r.r2, r && r.c2, r && r.si]; })(), [4, 0, 4, 0, 0]);
t('N2 范围', (() => { const r = ctx.parseNav('A1:B10'); return [r && r.r1, r && r.r2, r && r.c2, r && r.si]; })(), [0, 9, 1, 0]);
t('N3 跨表', (() => { const r = ctx.parseNav('销售数据!C3'); return [r && r.r1, r && r.c1, r && r.si]; })(), [2, 2, 1]);
t('N4 未知名表→err', !!ctx.parseNav('不存在!A1').err, true);
t('N5 非法→null', ctx.parseNav('xyz') === null, true);
/* P 组：透视渲染（写入目标表，源表零污染） */
const AGG = `const AGG={SUM:{label:'求和',run:a=>a.length?a.reduce((x,y)=>x+y,0):0},COUNT:{label:'计数',run:a=>a.length},AVG:{label:'平均',run:a=>a.length?a.reduce((x,y)=>x+y,0)/a.length:0},MAX:{label:'最大',run:a=>a.length?Math.max(...a):''},MIN:{label:'最小',run:a=>a.length?Math.min(...a):''}};`;
const key = (r, c) => r + ',' + c;
const srcSh = { cells: {} };
const pivotSh = { cells: {}, colW: {} };
const c2 = { console, key, WB: { sheets: [pivotSh, srcSh] }, isErr: v => v && typeof v === 'object' && v.__err,
  colName: n => { let s = ''; n++; while (n > 0) { n--; s = String.fromCharCode(65 + n % 26) + s; n = Math.floor(n / 26); } return s; } };
c2.globalThis = c2;
vm.createContext(c2);
vm.runInContext(AGG, c2);
vm.runInContext(extractBal(pj, 'function aggregate('), c2);
vm.runInContext(extractBal(pj, 'function renderPivotInto('), c2);
const rows = [{ 0: '华东', 1: '笔记本', 2: 186 }, { 0: '华东', 1: '手机', 2: 320 }, { 0: '华南', 1: '笔记本', 2: 98 }, { 0: '华南', 1: '平板', 2: 243 }];
const res = c2.aggregate(rows, 0, 1, 2, 'SUM');
c2.renderPivotInto(pivotSh, res, { rowField: '区域', colField: '产品', valField: '销量', agg: '求和' });
t('P1 源表零污染', Object.keys(srcSh.cells).length, 0);
t('P2 透视表格子数', Object.keys(pivotSh.cells).length, 21);
t('P3 grand', pivotSh.cells['3,4'].v, 847);
/* D 组：关键静态断言（跨轮次回归） */
t('D1 图表 range 持久化', SRC.includes('range:[sel.r1,sel.r2,sel.c1,sel.c2]'), true);
t('D2 图表编辑模式', SRC.includes('chartEditId'), true);
t('D3 透视刷新', pj.includes('MX._pivotRefresh'), true);
t('D4 双级撤销快照', SRC.includes("undoStack.push({type:'sheet',idx:WB.active"), true);
t('D5 图表联动（本轮）', SRC.includes('scheduleChartUpdate'), true);
t('D6 Alt+Enter（本轮）', SRC.includes("e.key==='Enter'&&e.altKey"), true);
t('D7 打印预览（本轮）', SRC.includes("$('prPreview').addEventListener"), true);
console.log('\n=== 回归结果: ' + pass + ' PASS / ' + fail + ' FAIL ===');
process.exit(fail ? 1 : 0);
