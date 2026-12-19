/* 选择性粘贴三件套测试 */
const fs = require('fs'), vm = require('vm');
let pass = 0, fail = 0;
const J = v => JSON.stringify(v === undefined ? '<undefined>' : v);
const t = (n, got, want) => {
  const ok = J(got) === J(want);
  console.log((ok ? 'PASS' : 'FAIL') + ' ' + n + ' → ' + J(got).slice(0, 80) + (ok ? '' : ' 期望 ' + J(want)));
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
const cells = {};
const put = (r, c, v, st) => { cells[key(r, c)] = { v }; if (st) cells[key(r, c)].s = st; };
put(0, 0, '=1+1', { b: 1 }); put(0, 1, '文本', { fc: '#f00' });
put(1, 0, 42); put(1, 1, '');
const WB = { name: 'W', sheets: [{ name: 'S1', cells, colW: {}, rowH: {}, merges: [], charts: [], rowHid: {}, colHid: {}, freeze: { r: -1, c: -1 }, protect: null, print: {}, nc: 32, nr: 120, fg: '#333' }], active: 0, zoom: 1 };
const SH = () => WB.sheets[WB.active];
const getCell = (r, c) => cells[key(r, c)];
const ensureCell = (r, c) => { const k = key(r, c); if (!cells[k]) cells[k] = { v: '' }; return cells[k]; };
const cellVal = (r, c) => { const cell = cells[key(r, c)]; if (!cell) return '';
  if (typeof cell.v === 'string' && cell.v.startsWith('=')) return 2;   /* mock: =1+1 → 2 */
  return cell.v; };
const isErr = v => v && typeof v === 'object' && v.__err;
const errStr = v => v && v.__err ? v.__err : '#ERROR!';
const isProtected = () => false;
let undoN = 0;
const pushUndo = () => undoN++;
const setSel = () => {};
const hfBuild = () => {}; const recalcAll = () => {}; const autosave = () => {};
const toasts = []; const toast = m => toasts.push(m);
let clip = { r1: 0, c1: 0, r2: 1, c2: 1, tsv: 'x' };
let sel = { r1: 5, c1: 0, r2: 5, c2: 0 };
const ctx = { console, clip, WB, SH, getCell, ensureCell, cellVal, isErr, errStr, isProtected, pushUndo, setSel, hfBuild, recalcAll, autosave, toast, sel };
ctx.globalThis = ctx;
vm.createContext(ctx);
vm.runInContext(extractBal(fs.readFileSync(ROOT + 'src/js/05-clipboard.js', 'utf-8'), 'function pasteValues('), ctx);
vm.runInContext(extractBal(fs.readFileSync(ROOT + 'src/js/05-clipboard.js', 'utf-8'), 'function pasteFormats('), ctx);
vm.runInContext(extractBal(fs.readFileSync(ROOT + 'src/js/05-clipboard.js', 'utf-8'), 'function pasteTranspose('), ctx);
/* T1：粘贴为数值 */
ctx.pasteValues();
t('P1 公式格→计算值 2', cells[key(5, 0)].v, 2);
t('P2 样式被清除', cells[key(5, 0)].s, undefined);
t('P3 文本格保留', cells[key(5, 1)].v, '文本');
/* T2：粘贴为格式 */
vm.runInContext('sel={r1:7,c1:0,r2:7,c2:0}', ctx);
put(7, 0, '原值', { fc: '#0f0' });
console.log('[trace] pasteFormats 类型:', typeof ctx.pasteFormats);
console.log('[trace] vm内 sel:', vm.runInContext('JSON.stringify(sel)', ctx));
console.log('[trace] vm内 clip:', vm.runInContext('JSON.stringify(clip)', ctx));
console.log('[trace] 执行前 cells[7,0]:', JSON.stringify(cells[key(7,0)]));
ctx.pasteFormats();
console.log('[trace] 执行后 cells[7,0]:', JSON.stringify(cells[key(7,0)]));
t('P4 值不变', cells[key(7, 0)].v, '原值');
t('P5 样式带入', cells[key(7, 0)].s.b, 1);
/* T3：转置（1×2 → 2×1） */
vm.runInContext('clip={r1:0,c1:0,r2:0,c2:1,tsv:"x"}', ctx);
vm.runInContext('sel={r1:9,c1:0,r2:9,c2:0}', ctx);
ctx.pasteTranspose();
t('P6 转置 (9,0)=A1计算值', cells[key(9, 0)].v, 2);
t('P7 转置 (10,0)=B1文本', cells[key(10, 0)].v, '文本');
t('P8 行列互换无越界写入', cells[key(9, 1)] === undefined && cells[key(10, 0)] !== undefined, true);
/* T4：空剪贴板 */
vm.runInContext('clip=null', ctx);
const tn = toasts.length;
ctx.pasteValues();
t('P9 空剪贴板提示', toasts.length > tn, true);
/* T5：静态断言（菜单/快捷键落位） */
const io = fs.readFileSync(ROOT + 'src/js/08-io.js', 'utf-8');
const ed = fs.readFileSync(ROOT + 'src/js/04-edit.js', 'utf-8');
t('D1 粘贴为数值菜单', io.includes('pasteValues') && io.includes('📋 粘贴为数值'), true);
t('D2 粘贴为格式菜单', io.includes('🎨 粘贴为格式'), true);
t('D3 转置菜单', io.includes('🔁 粘贴并转置'), true);
t('D4 导出选区 CSV', io.includes('exportCSV({r1:sel.r1') && /function exportCSV\(range\)/.test(io), true);
t('D5 Ctrl+; 日期', ed.includes("e.key===';'") && /function insertTodayDate\(\)/.test(ed), true);
console.log('\n=== 选择性粘贴测试: ' + pass + ' PASS / ' + fail + ' FAIL ===');
process.exit(fail ? 1 : 0);
