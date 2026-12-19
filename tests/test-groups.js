/* 组合分级显示 + 公式追踪测试 */
const fs = require('fs'), vm = require('vm');
let pass = 0, fail = 0;
const J = v => JSON.stringify(v === undefined ? '<undefined>' : v);
const t = (n, got, want) => {
  const ok = J(got) === J(want);
  console.log((ok ? 'PASS' : 'FAIL') + ' ' + n + ' → ' + J(got).slice(0, 70) + (ok ? '' : ' 期望 ' + J(want)));
  ok ? pass++ : fail++;
};
function extractBal(src, marker) {
  const i = src.indexOf(marker);
  let depth = 0, started = false;
  for (let j = i; j < src.length; j++) {
    if (src[j] === '{') { depth++; started = true; }
    else if (src[j] === '}') { depth--; if (started && depth === 0) return src.slice(i, j + 1); }
  }
  throw new Error('未找到 ' + marker);
}
const ROOT = require('path').join(__dirname, '..') + require('path').sep;
const key = (r, c) => r + ',' + c;
const colName = n => { let s = ''; n++; while (n > 0) { n--; s = String.fromCharCode(65 + n % 26) + s; n = Math.floor(n / 26); } return s; };
const colIdx = s => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; };
const refStr = (r, c) => colName(c) + (r + 1);
const esc = s => String(s).replace(/&/g, '&amp;');
const gridSrc = fs.readFileSync(ROOT + 'src/js/03-grid.js', 'utf-8');
const ioSrc = fs.readFileSync(ROOT + 'src/js/08-io.js', 'utf-8');
const cells = {};
const mkSheet = (name, cells2) => ({ name, cells: cells2, colW: {}, rowH: {}, merges: [], charts: [], rowHid: {}, colHid: {}, rowGroups: [], freeze: { r: -1, c: -1 }, protect: null, print: {}, nc: 32, nr: 120 });
const sheet1 = mkSheet('S1', cells);
const WB = { name: 'W', sheets: [sheet1], active: 0, zoom: 1 };
const SH = () => WB.sheets[WB.active];
const isRowHidden = r => !!sheet1.rowHid[r];
const getCell = (r, c) => cells[key(r, c)];
const ensureCell = (r, c) => { const k = key(r, c); if (!cells[k]) cells[k] = { v: '' }; return cells[k]; };
const cellVal = (r, c) => { const c2 = cells[key(r, c)]; return c2 ? c2.v : ''; };
const isErr = v => v && typeof v === 'object' && v.__err;
const errStr = v => '#E';
const isProtected = () => false;
let undoN = 0;
const pushUndo = () => undoN++; const pushUndoWB = () => undoN++;
const refreshAll = () => { applyTrackMarks(); };   /* mock：真实 refreshAll 末尾挂 applyTrackMarks */
const buildGridCalls = [];
const buildGrid = () => buildGridCalls.push(1);
const autosave = () => {};
const gotoCell = () => {}; const openModal = () => {};
const refStr2 = refStr;
const toasts = []; const toast = m => toasts.push(m);
let cur = { r: 1, c: 0 };
let sel = { r1: 2, c1: 0, r2: 4, c2: 2 };
const tdMap = {};
const MAXR = 1000, MAXC = 200;
const ctx = { console, SH, isRowHidden, isRowInCollapsedGroup: null, getCell, ensureCell, cellVal, isErr, errStr, isProtected, pushUndo, pushUndoWB, buildGrid, autosave, gotoCell, openModal, refStr, esc, toast, sel, cur, tdMap, MAXR, MAXC, key, colIdx };
ctx.globalThis = ctx;
vm.createContext(ctx);
/* isRowInCollapsedGroup 单独提取（在 03-grid 定义） */
vm.runInContext(extractBal(gridSrc, 'function isRowInCollapsedGroup('), ctx);
/* 组合三函数（08-io） */
vm.runInContext(extractBal(ioSrc, 'function groupRows('), ctx);
vm.runInContext(extractBal(ioSrc, 'function ungroupRows('), ctx);
vm.runInContext(extractBal(ioSrc, 'function expandAllGroups('), ctx);
/* 追踪两函数（03-grid） */
vm.runInContext('let trackSet=null;', ctx);
vm.runInContext(extractBal(gridSrc, 'function clearTrackMarks('), ctx);
vm.runInContext(extractBal(gridSrc, 'function applyTrackMarks('), ctx);
vm.runInContext(extractBal(gridSrc, 'function collectRefs('), ctx);
vm.runInContext(extractBal(gridSrc, 'function toggleTrackRefs('), ctx);
/* G1：组合选中行（sel=2..4 行） */
ctx.groupRows();
t('G1 组合创建（3 行折叠）', JSON.stringify(sheet1.rowGroups), '[{"start":2,"end":4,"collapsed":true}]');
t('G2 组内行被过滤判定', [ctx.isRowInCollapsedGroup(2), ctx.isRowInCollapsedGroup(3), ctx.isRowInCollapsedGroup(5)], [true, true, false]);
/* G2：展开 */
ctx.expandAllGroups();
t('G3 展开全部（collapsed=false）', sheet1.rowGroups.every(g => !g.collapsed), true);
t('G4 展开后不过滤', ctx.isRowInCollapsedGroup(3), false);
/* G3：取消组合（初始 sel 2..4 恰为组范围） */
ctx.ungroupRows();
t('G5 取消组合（组清空）', sheet1.rowGroups.length, 0);
/* T1：追踪引用解析 */
put(1, 0, '=B2+C5');
put(2, 1, '=A2:D2');
function put(r, c, v) { cells[key(r, c)] = { v }; }
put(1, 0, '=B2+C5');
put(3, 0, '=SUM(A2:D2)');
ctx.cur = { r: 1, c: 0 };
ctx.toggleTrackRefs();
const tracked = [...(ctx.trackSet || [])].sort();
t('T1 引用解析含 B2/C5', tracked.includes(key(1, 1)) && tracked.includes(key(4, 2)), true);
t('T2 公式自身不在引用集', !tracked.includes(key(1, 0)), true);
t('T2b 区域引用 A2:D2 展开', [tracked.includes(key(1,0)),tracked.includes(key(1,3))].every(x=>x), true);
/* T3：引用者追踪（B2 被 =B2+C5 引用） */
ctx.trackSet = null;
vm.runInContext('cur={r:1,c:1}', ctx);   /* B2 */
ctx.toggleTrackDependents();
const deps = [...(ctx.trackSet || [])].sort();
t('T3 引用者含 A2(=B2+C5)', deps.includes(key(1, 0)), true);
console.log('\n=== 组合+追踪测试: ' + pass + ' PASS / ' + fail + ' FAIL ===');
process.exit(fail ? 1 : 0);
