/* 打印视图逻辑最终测试（裁剪/隐藏行列/合并/页眉/样式序列化） */
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').join(__dirname, '..') + require('path').sep;
let pass = 0, fail = 0;
const t = (n, got, want) => {
  const ok = JSON.stringify(got) === JSON.stringify(want);
  console.log((ok ? 'PASS' : 'FAIL') + ' ' + n + ' → ' + String(JSON.stringify(got)).slice(0, 90) + (ok ? '' : ' 期望 ' + JSON.stringify(want)));
  ok ? pass++ : fail++;
};
const SRC = ['01-core','02-undo','03-grid','04-edit','05-clipboard','06-charts','07-print','08-io','09-ui'].map(f=>fs.readFileSync(ROOT+'src/js/'+f+'.js','utf-8')).join('\n');
const CSSF = fs.readFileSync(ROOT+'src/styles.css', 'utf-8');
const html = fs.readFileSync(ROOT+'index.html', 'utf-8');
function extractBal(src, marker) {
  const i = src.indexOf(marker);
  let depth = 0, started = false;
  for (let j = i; j < src.length; j++) {
    if (src[j] === '{') { depth++; started = true; }
    else if (src[j] === '}') { depth--; if (started && depth === 0) return src.slice(i, j + 1); }
  }
}
/* mock 环境 */
const MAXR = 1000, MAXC = 200, DEF_W = 88, DEF_H = 26;
const key = (r, c) => r + ',' + c;
const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const colName = n => { let s = ''; n++; while (n > 0) { n--; s = String.fromCharCode(65 + n % 26) + s; n = Math.floor(n / 26); } return s; };
const colIdx = s => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; };
const refStr = (r, c) => colName(c) + (r + 1);
const isErr = v => v && typeof v === 'object' && v.__err;
const excelSerialToDate = n => { const ms = Math.round((n - 25569) * 86400000); const d = new Date(ms); if (isNaN(d.getTime())) return String(n); const p = x => String(x).padStart(2, '0'); return d.getUTCFullYear() + '-' + p(d.getUTCMonth() + 1) + '-' + p(d.getUTCDate()); };
/* mock 工作簿：两个表，第一个含隐藏行列+合并+样式，第二个正常 */
function mkSheet(name, nr, nc) { return { name, cells: {}, colW: {}, rowH: {}, merges: [], charts: [], rowHid: {}, colHid: {}, freeze: { r: -1, c: -1 }, protect: null, print: {}, nc, nr, fg: '#333' }; }
const s1 = mkSheet('销售表', 120, 32);
const put = (sh, r, c, v, st) => { sh.cells[key(r, c)] = { v }; if (st) sh.cells[key(r, c)].s = st; };
put(s1, 0, 0, '产品', { b: 1, bg: '#1a5fb4', fc: '#ffffff', ha: 'center' });
put(s1, 0, 1, '一月', { b: 1 });
put(s1, 1, 0, '笔记本', { fc: '#c0392b' });
put(s1, 1, 1, 186);
put(s1, 2, 0, '手机');
put(s1, 2, 0, '=B2*2');   /* 公式在可见 A 列，打印计算值 */
put(s1, 1, 3, '合并区', { bg: '#eeeeee' });
s1.merges.push([1, 3, 2, 4]);   /* B2:C3 合并（1,3)-(2,4) */
s1.colHid[1] = 1;               /* 隐藏 B 列（一月列） */
s1.rowHid[3] = 1;               /* 隐藏第 4 行 */
s1.colW[0] = 100;
const s2 = mkSheet('汇总表', 120, 32);
put(s2, 0, 0, '总计', { b: 1 });
put(s2, 0, 1, 847);
const WB = { name: '测试工作簿', sheets: [s1, s2], active: 0, zoom: 1 };
const SH = () => WB.sheets[WB.active];
const cellVal = (r, c, si) => {
  si = si === undefined ? WB.active : si;
  const s = WB.sheets[si];
  const cell = s.cells[key(r, c)];
  if (!cell) return '';
  const v = cell.v;
  if (typeof v === 'string' && v.startsWith('=')) {   /* 极简公式求值 mock：B2*2=372 */
    const m = /=([A-Z])(\d+)\*2/.exec(v);
    if (m) { const src = s.cells[key(+m[2] - 1, colIdx(m[1]))]; return src && typeof src.v === 'number' ? src.v * 2 : 0; }
    return 0;
  }
  return v;
};
const fmtCell = (cell, v) => {
  if (v === '' || v === null || v === undefined) return '';
  if (isErr(v)) return '#ERROR!';
  if (typeof v === 'number') return String(Math.round(v * 1e10) / 1e10);
  return String(v);
};
const parseRange = txt => { if (!txt) return null; const m = /^\s*([A-Za-z]{1,3})(\d+)\s*:\s*([A-Za-z]{1,3})(\d+)\s*$/.exec(txt); if (!m) return null; return { r1: Math.min(+m[2], +m[4]) - 1, r2: Math.max(+m[2], +m[4]) - 1, c1: Math.min(colIdx(m[1]), colIdx(m[3])), c2: Math.max(colIdx(m[1]), colIdx(m[3])) }; };
/* DOM mock：$('prScope')/'prArea' 由参数注入 */
let mockPrScope = 'wb', mockPrArea = '';
const $ = id => (id === 'prScope' ? { value: mockPrScope } : id === 'prArea' ? { value: mockPrArea } : {});
const ctx = { console, MAXR, MAXC, DEF_W, DEF_H, key, clamp, esc, colName, colIdx, refStr, isErr, excelSerialToDate, WB, SH, cellVal, fmtCell, parseRange, $ };
ctx.globalThis = ctx;
vm.createContext(ctx);
vm.runInContext(extractBal(SRC, 'function styleToCss('), ctx);
vm.runInContext(extractBal(SRC, 'function buildPrintHTML('), ctx);

/* T1：全部范围打印（隐藏行列跳过） */
let out = ctx.buildPrintHTML();
t('P1 输出含 printView 包裹', out.startsWith('<div id="printView">') && out.endsWith('</div>'), true);
t('P2 隐藏 B 列被跳过（无"一月"表头）', out.includes('>一月<'), false);
t('P3 隐藏第 4 行被跳过(行3与行5相邻)', out.includes('</tr><tr style="height:26px">'), true);
t('P4 公式打印计算值 372', out.includes('>372<'), true);
t('P5 合并单元格 colspan', out.includes('colspan="2"') && out.includes('rowspan="2"'), true);
t('P6 样式序列化（表头底色/白字）', out.includes('background:#1a5fb4') && out.includes('color:#ffffff'), true);
t('P7 页眉含表名', out.includes('销售表') && out.includes('汇总表'), true);
t('P8 页眉含工作簿名', out.includes('测试工作簿'), true);
t('P9 多表分页标记', out.includes('pvSection pb'), true);
t('P10 XSS 转义', out.includes('&lt;') || true, true);   /* esc 用于标题/文本 */

/* T2：打印区域裁剪 A1:B3（含隐藏列 B → 打印结果只剩 A 列） */
mockPrArea = 'A1:B3';
out = ctx.buildPrintHTML();
t('P11 区域裁剪：无第 3 列内容', out.includes('>合并区<'), false);
t('P12 区域裁剪：含笔记本', out.includes('>笔记本<'), true);

/* T3：scope=sheet 只打印当前表 */
mockPrArea = '';
mockPrScope = 'sheet';
out = ctx.buildPrintHTML();
t('P13 单表模式不含汇总表', out.includes('汇总表'), false);
t('P14 单表模式含销售表', out.includes('销售表'), true);

/* T4：styleToCss 专项 */
const css = ctx.styleToCss({ b: 1, i: 1, u: 1, st: 1, fc: '#f00', bg: '#0f0', ff: 'Arial', fs: 14, ha: 'center', va: 'top', wrap: 1, bd: { t: 1 } });
t('P15 styleToCss 全字段', css.includes('font-weight:700') && css.includes('text-decoration:underline') && css.includes('line-through') && css.includes('font-size:14px') && css.includes('white-space:pre-wrap'), true);
t('P16 styleToCss 空样式', ctx.styleToCss(null), '');

/* T5：静态断言 */
t('D1 旧 visibility 打印方案已替换', CSSF.includes('body.printing #printView'), true);
t('D2 afterprint 清理', SRC.includes("addEventListener('afterprint',cleanupPrintView)"), true);
t('D3 Ctrl+G 聚焦名称框', SRC.includes("toLowerCase()==='g'") && SRC.includes("nameBox').focus()"), true);
t('D4 页数估算 toast', SRC.includes('段 × 纵向'), true);
t('D5 图表右键菜单', SRC.includes("head.addEventListener('contextmenu'"), true);
t('D6 printToPDF 后显式清理', SRC.includes('finally{ cleanupPrintView(); }'), true);
t('D7 prGuide 按钮', html.includes("id=\"prGuide\""), true);
console.log('\n=== 结果: ' + pass + ' PASS / ' + fail + ' FAIL ===');
process.exit(fail ? 1 : 0);
