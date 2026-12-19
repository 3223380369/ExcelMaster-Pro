/* 函数向导测试（$ 定义置于 ctx 前） */
const fs = require('fs'), vm = require('vm');
let pass = 0, fail = 0;
const J = v => JSON.stringify(v === undefined ? '<undefined>' : v);
const t = (n, got, want) => {
  const ok = J(got) === J(want);
  console.log((ok ? 'PASS' : 'FAIL') + ' ' + n + ' → ' + J(got).slice(0, 70) + (ok ? '' : ' 期望 ' + J(want)));
  ok ? pass++ : fail++;
};
const ROOT = require('path').join(__dirname, '..') + require('path').sep;
const ui = fs.readFileSync(ROOT + 'src/js/09-ui.js', 'utf-8');
function extractBetween(src, a, b) { const i = src.indexOf(a); const j = src.indexOf(b, i); return src.slice(i, j); }
function extractBal(src, marker) {
  const i = src.indexOf(marker); let d = 0, st = false;
  for (let j = i; j < src.length; j++) {
    if (src[j] === '{') { d++; st = true; }
    if (src[j] === '}') { d--; if (st && d === 0) return src.slice(i, j + 1); }
  }
}
const elmap = {};
const mkEl = id => elmap[id] || (elmap[id] = { id, dataset: {}, innerHTML: '', value: '', textContent: '', style: {}, disabled: false, onclick: null, oninput: null, querySelectorAll: () => [], addEventListener() {}, closest() { return null; } });
const esc = s => String(s).replace(/&/g, '&amp;');
const $ = id => mkEl(id);                       /* ← 定义在 ctx 前 */
const toasts = []; const toast = m => toasts.push(m);
let editTpl = null;
const startEdit = t2 => { editTpl = t2; };
const openModal = () => {}; const closeModal = () => {};
const MX = { _extFns: ['PRICE', 'TAKE', 'SUBTOTAL2'] };
const windowObj = { MX };
const ctx = { console, esc, MX, toast, startEdit, openModal, closeModal, $, window: windowObj };
ctx.globalThis = ctx;
windowObj.window = ctx;
vm.createContext(ctx);
const code = extractBetween(ui, 'const FX_HELP={', 'function insertFx(tpl){');
vm.runInContext(code + extractBal(ui, 'function insertFx('), ctx);
/* W1-W3：清单构建 */
ctx.openFxWizard();
const all = JSON.parse(mkEl('fxList').dataset.all);
t('W1 清单含 PRICE(扩展)', all.some(x => x.name === 'PRICE' && x.cat === '扩展'), true);
t('W2 清单含 SUM(内置)', all.some(x => x.name === 'SUM' && x.cat === '数学'), true);
t('W3 清单规模(46 内置+2 新扩展≈48+)', all.length >= 48, true);
/* W4：搜索过滤 */
mkEl('fxSearch').value = '查';
ctx.$('fxSearch').oninput();
const listHtml = mkEl('fxList').innerHTML;
t('W4 搜索命中', listHtml.length > 0 && (listHtml.includes('VLOOKUP') || listHtml.includes('XLOOKUP') || listHtml.includes('查找')), true);
/* W5：插入 */
ctx.insertFx('=SUM(B2:B10)');
t('W5 插入写入编辑器', editTpl, '=SUM(B2:B10)');
/* D 组：静态断言 */
t('D1 fxIcon 绑定', ui.includes("fxIcon').addEventListener('click',openFxWizard)"), true);
t('D2 菜单入口', ui.includes('函数向导…'), true);
t('D3 _extFns 导出', fs.readFileSync(ROOT + 'plugins/15-functions.js', 'utf-8').includes('window.MX._extFns = Object.keys(IF_)'), true);
t('D4 modalFx 元素', ['id="modalFx"', 'id="fxSearch"', 'id="fxList"', 'id="fxInsert"'].every(k => fs.readFileSync(ROOT + 'index.html', 'utf-8').includes(k)), true);
console.log('\n=== 函数向导测试: ' + pass + ' PASS / ' + fail + ' FAIL ===');
process.exit(fail ? 1 : 0);
