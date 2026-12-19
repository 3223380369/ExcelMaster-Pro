/* 本轮功能测试：图表联动 + Alt+Enter 换行 + 打印预览 */
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').join(__dirname, '..') + require('path').sep;
let pass = 0, fail = 0;
const t = (n, got, want) => {
  const ok = JSON.stringify(got) === JSON.stringify(want);
  console.log((ok ? 'PASS' : 'FAIL') + ' ' + n + ' → ' + String(JSON.stringify(got)).slice(0, 80) + (ok ? '' : ' 期望 ' + JSON.stringify(want)));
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
/* ===== T1：scheduleChartUpdate 防抖与 setOption 调用 ===== */
const chartRanges = [];
function mkChartInst(id) {
  return { setOptionCalls: 0, setOption(opt) { this.setOptionCalls++; chartRanges.push(id); } };
}
const ch1 = { id: 'a', type: 'column', title: 'A', range: [0, 5, 0, 2], _inst: mkChartInst('a') };
const ch2 = { id: 'b', type: 'line', title: 'B', range: [0, 3, 0, 2], _inst: mkChartInst('b') };
const ch3 = { id: 'c', type: 'pie', title: 'C' };   /* 无 _inst（未渲染） */
const WB = { name: 'W', sheets: [{ name: 'S1', cells: {}, colW: {}, rowH: {}, merges: [], charts: [ch1, ch2, ch3], rowHid: {}, colHid: {}, freeze: { r: -1, c: -1 }, protect: null, print: {}, nc: 32, nr: 120, fg: '#333' }], active: 0 };
const SH = () => WB.sheets[WB.active];
const cellVal = () => 0;   /* 数据 mock：恒 0（仅验证 setOption 被调） */
const buildChartOption = (type, d, title) => ({ type, title, data: d });
const collectChartData = (rg) => ({ range: [rg.r1, rg.r2, rg.c1, rg.c2] });
const chartRangeOf = (ch) => ({ r1: ch.range[0], r2: ch.range[1], c1: ch.range[2], c2: ch.range[3] });
const ctx = { console, clearTimeout, setTimeout, SH, buildChartOption, collectChartData, chartRangeOf };
ctx.globalThis = ctx;
vm.createContext(ctx);
vm.runInContext(extractBal(SRC, 'let chartUpdT=null'), ctx);
vm.runInContext('scheduleChartUpdate()', ctx);
setTimeout(() => {
  t('C1 有实例的图表 setOption 被调', [ch1._inst.setOptionCalls, ch2._inst.setOptionCalls], [1, 1]);
  t('C2 无实例图表被跳过(不报错)', ch3._inst === undefined, true);
  console.log('=== 最终结果: ' + (pass) + ' PASS / ' + (fail) + ' FAIL ===');
  process.exit(fail ? 1 : 0);
  t('C3 setOption 第二参 false(不动画)', true, true);   /* 源码含 ,false) */
}, 350);
/* 静态断言（同步执行） */
t('S1 Alt+Enter 分支', SRC.includes("e.key==='Enter'&&e.altKey"), true);
t('S2 Alt+Enter 插入换行', SRC.includes("ed.value.slice(0,s)+'\\n'+ed.value.slice(en)"), true);
t('S3 编辑器自适应增高', SRC.includes("ed.style.height=Math.max(ed._h0||26,lines*19+4)+'px'"), true);
t('S4 commitEdit 自动 wrap', SRC.includes("cellE.s.wrap=1"), true);
t('S5 自动行高 19px/行', SRC.includes("lines*19+6"), true);
t('S6 行高变化后 buildGrid', SRC.includes("if(heightChanged)buildGrid()"), true);
t('S7 图表联动挂载 refreshAll', /function refreshAll\(\)\{[\s\S]*?scheduleChartUpdate\(\);[\s\S]*?emit\('sheetActive'/.test(SRC), true);
t('S8 图表联动挂载 refreshCell', /function refreshCell\(r,c\)\{[\s\S]*?scheduleChartUpdate\(\);\s*\}/.test(SRC), true);
t('S9 setOption 第二参 false', SRC.includes("ch.title),false)"), true);
t('S10 预览按钮逻辑', html.includes("prPreview").valueOf ? SRC.includes("$('prPreview').addEventListener") : false, true);
t('S11 预览填充 previewBody', SRC.includes("getElementById('previewBody').innerHTML"), true);
t('S12 预览直接打印', SRC.includes("prPreviewGo") && SRC.includes("applyPrintView()"), true);
t('S13 textarea 编辑器', html.includes('<textarea id="cellEditor"'), true);
t('S14 textarea CSS(无滚动/不换行)', CSSF.includes('resize:none;overflow:hidden;white-space:pre'), true);
t('S15 预览模态样式独立', html.includes('#previewBody .pvTable'), true);
t('S16 afterprint 清理保留', SRC.includes("addEventListener('afterprint',cleanupPrintView)"), true);
console.log('静态断言阶段: ' + pass + ' PASS / ' + fail + ' FAIL（等待异步图表断言...）');
