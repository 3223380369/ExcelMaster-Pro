/* 错误检查面板 + 标签移动测试 */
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
/* mock：S1 含 2 处错误（A1=#REF!、B2=#DIV0!），S2 含 1 处（#NAME?） */
const cells1 = { '0,0': { v: '=REF()' }, '1,1': { v: '=1/0' }, '2,2': { v: '正常' } };
const cells2 = { '3,3': { v: '=未知函数()' } };
const mkSheet = (name, cells) => ({ name, cells, colW: {}, rowH: {}, merges: [], charts: [], rowHid: {}, colHid: {}, freeze: { r: -1, c: -1 }, protect: null, print: {}, nc: 32, nr: 120, tabColor: null });
const WB = { name: 'W', sheets: [mkSheet('S1', cells1), mkSheet('S2', cells2)], active: 0, zoom: 1 };
const SH = () => WB.sheets[WB.active];
const getCell = (r, c) => cells1[key(r, c)];
const ensureCell = (r, c) => { const k = key(r, c); if (!cells1[k]) cells1[k] = { v: '' }; return cells1[k]; };
const cellVal = (r, c, si) => {
  const cells = WB.sheets[si === undefined ? WB.active : si].cells;
  const cell = cells[key(r, c)];
  if (!cell) return '';
  const v = cell.v;
  /* 极简错误 mock：按公式内容返回错误对象 */
  if (v === '=REF()') return { __err: '#REF!' };
  if (v === '=1/0') return { __err: '#DIV/0!' };
  if (v === '=未知函数()') return { __err: '#NAME?' };
  return v;
};
const isErr = v => v && typeof v === 'object' && v.__err;
const errStr = v => v && v.__err ? v.__err : '';
const isProtected = () => false;
const pushUndoWB = () => {};
const renderTabs = () => {};
const autosave = () => {};
const gotoCell = () => {};
const buildGrid = () => {};
const openModal = () => {};
const refStr = (r, c) => 'R' + (r + 1) + 'C' + (c + 1);
const esc = s => String(s).replace(/&/g, '&amp;');
const $ = id => { const el = { dataset: {}, innerHTML: '', textContent: '', style: {}, querySelectorAll: () => [] }; elmap[id] = el; return el; };
const elmap = {};
const elements = {};
const ctx = { console, WB, SH, getCell, ensureCell, cellVal, isErr, errStr, isProtected, pushUndoWB, renderTabs, autosave, gotoCell, buildGrid, openModal, refStr, esc, $: id => { if (id === 'errMsg') return { textContent: '' }; if (id === 'errList') return { innerHTML: '', querySelectorAll: () => [] }; return {}; }, document: { getElementById: () => ({ innerHTML: '', querySelectorAll: () => [] }) } };
ctx.globalThis = ctx;
vm.createContext(ctx);
const ioSrc = fs.readFileSync(ROOT + 'src/js/08-io.js', 'utf-8');
vm.runInContext(extractBal(ioSrc, 'function scanErrors('), ctx);
vm.runInContext(extractBal(ioSrc, 'function showErrors('), ctx);
/* E1：跨表扫描收集 */
const results = ctx.scanErrors();
t('E1 错误总数（跨 2 表）', results.length, 3);
t('E2 S1 A1 #REF!', [results[0].name, results[0].err, results[0].r, results[0].c], ['S1', '#REF!', 0, 0]);
t('E3 S1 B2 #DIV/0!', [results[1].name, results[1].err], ['S1', '#DIV/0!']);
t('E4 S2 #NAME?（跨表）', [results[2].name, results[2].err, results[2].si], ['S2', '#NAME?', 1]);
/* E2：无错误表 */
WB.sheets.push(mkSheet('干净表', {}));
t('E5 干净表不产生错误项', ctx.scanErrors().length, 3);
/* E6：300 上限 */
const bigCells = {};
for (let i = 0; i < 350; i++) bigCells[key(i, 0)] = { v: '=REF()' };
WB.sheets.push(mkSheet('大错表', bigCells));
t('E6 上限 300 截断', ctx.scanErrors().length, 300);
/* E7：标签移动静态断言（左移交换+活动索引保持） */
const io = fs.readFileSync(ROOT + 'src/js/08-io.js', 'utf-8');
t('D1 左移交换实现', io.includes('[WB.sheets[i-1],WB.sheets[i]]=[WB.sheets[i],WB.sheets[i-1]]'), true);
t('D2 右移交换实现', io.includes('[WB.sheets[i+1],WB.sheets[i]]=[WB.sheets[i],WB.sheets[i+1]]'), true);
t('D3 活动索引跟随', io.includes('if(WB.active===i)WB.active=i-1') && io.includes('if(WB.active===i)WB.active=i+1'), true);
t('D4 边界提示（首/尾）', io.includes("toast('已在最左侧')") && io.includes("toast('已在最右侧')"), true);
/* E8：showErrors 渲染路径（mock DOM） */
const htmlSrc = fs.readFileSync(ROOT + 'index.html', 'utf-8');
t('D5 modalErrors 弹窗', htmlSrc.includes('id="modalErrors"') && htmlSrc.includes('id="errList"'), true);
t('D6 审阅菜单入口', fs.readFileSync(ROOT + 'src/js/09-ui.js', 'utf-8').includes('错误检查面板…'), true);
t('D7 工具栏入口', fs.readFileSync(ROOT + 'src/js/09-ui.js', 'utf-8').includes('⚠ 错误'), true);
console.log('\n=== 错误检查+标签移动测试: ' + pass + ' PASS / ' + fail + ' FAIL ===');
process.exit(fail ? 1 : 0);
