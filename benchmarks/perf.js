#!/usr/bin/env node
/*
 * benchmarks/perf.js — 引擎级性能基准（Node 环境，无 DOM）
 *
 * 基线项：
 *   B1  hfBuild 大数据量构建（500 行 × 10 列，含 100 个公式）
 *   B2  hfUpdateCell 单格编辑 × 200（传递依赖刷新路径）
 *   B3  cellVal 计算值采样 × 500
 *   B4  SUBTOTAL 聚合（2000 数值）
 *   B5  VLOOKUP 线性扫描（1000 行查找表）
 *   B6  多表构建（20 张工作表）
 *
 * 用法：npm run bench  （结果为开发机基线，仅用于回归对比）
 */
'use strict';
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').join(__dirname, '..');

/* 加载 HyperFormula（与 index.html 相同的 lib 文件） */
const ctx = { console, performance: { now: () => Date.now() } };
ctx.window = ctx; ctx.globalThis = ctx;
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(ROOT + '/lib/hyperformula.min.js', 'utf-8'), ctx);
const HF = ctx.window.HyperFormula;

/* 通用计时器 */
function bench(name, fn, times = 1) {
  const t0 = Date.now();
  let last;
  for (let i = 0; i < times; i++) last = fn(i);
  const dt = Date.now() - t0;
  console.log(`${name}: ${dt}ms 总耗时 / ${times} 次 = ${(dt / times).toFixed(1)}ms 每次`);
  return { dt, last };
}

console.log('====== ExcelMaster 性能基准 ======');
console.log('HyperFormula:', HF.version, '| Node', process.version, '\n');

/* B1：hfBuild 大数据量构建 */
const buildData = {};
{
  const m = [];
  for (let r = 0; r < 500; r++) {
    const row = [];
    for (let c = 0; c < 10; c++) {
      if (r === 0) row.push('列' + c);
      else if (c === 0) row.push('项目' + r);
      else if (c === 9 && r % 5 === 0) row.push('=SUM(B' + (r + 1) + ':I' + (r + 1) + ')');
      else row.push(Math.round(Math.random() * 1000) / 10);
    }
    m.push(row);
  }
  buildData[0] = m;
}
const b1 = bench('B1 hfBuild 500×10（含 100 公式）', () => {
  const hf = HF.buildFromSheets(JSON.parse(JSON.stringify(buildData)), { licenseKey: 'gpl-v3', maxRows: 1048576, maxColumns: 16384 });
  hf.destroy();
  return hf;
});

/* B2：单格编辑（传递依赖刷新路径） */
const hf2 = HF.buildFromSheets({
  0: (() => { const m = [['基数', '翻倍', '三次方']]; for (let r = 1; r <= 100; r++) m.push([r, '=A' + (r + 1) + '*2', '=A' + (r + 1) + '*3']); return m; })()
}, { licenseKey: 'gpl-v3' });
bench('B2 hfUpdateCell 单格编辑 ×200', () => {
  for (let i = 0; i < 200; i++) {
    hf2.setCellContents({ sheet: 0, row: 1 + (i % 100), col: 0 }, i + 1);
  }
}, 1);

/* B3：cellVal 采样 */
bench('B3 getCellValue 采样 ×500', () => {
  for (let i = 0; i < 500; i++) hf2.getCellValue({ sheet: 0, row: i % 101, col: 1 });
}, 1);

/* B4：SUBTOTAL 聚合 */
const hf3 = HF.buildFromArray([['v', ...Array.from({ length: 2000 }, (_, i) => i + 1)]], { licenseKey: 'gpl-v3' });
bench('B4 SUBTOTAL(9) 聚合 2000 数值 ×50', () => {
  hf3.setCellContents({ sheet: 0, row: 1, col: 0 }, '=SUBTOTAL(9,B1:UX1)');
  hf3.getCellValue({ sheet: 0, row: 1, col: 0 });
}, 50);

/* B5：VLOOKUP 线性扫描（1000 行） */
const lookRows = [['k', 'v']];
for (let r = 1; r <= 1000; r++) lookRows.push(['k' + r, r * 2]);
const hf4 = HF.buildFromArray(lookRows, { licenseKey: 'gpl-v3' });
bench('B5 VLOOKUP 1000 行精确查找 ×100', () => {
  hf4.setCellContents({ sheet: 0, row: 0, col: 2 }, '=VLOOKUP("k750",A:B,2,FALSE())');
  hf4.getCellValue({ sheet: 0, row: 0, col: 2 });
}, 100);

/* B6：多表构建（20 张 × 100 行） */
const multi = {};
for (let s = 0; s < 20; s++) {
  multi[s] = Array.from({ length: 100 }, (_, r) => Array.from({ length: 8 }, (_, c) => (r === 0 ? 'S' + s + '列' + c : (r * 10 + c) + (c === 7 ? '' : ''))));
}
const b6 = bench('B6 多表构建 20×100×8', () => HF.buildFromSheets(JSON.parse(JSON.stringify(multi)), { licenseKey: 'gpl-v3' }));

hf2.destroy(); hf3.destroy(); hf4.destroy();
if (b1.last && b1.last.destroy) b1.last.destroy();
if (b6.last && b6.last.destroy) b6.last.destroy();
console.log('\n====== 基准完成（数值为开发机基线，供回归对比）======');
