#!/usr/bin/env node
/*
 * tests/run-all.js — 测试套件汇总执行器
 * 依次运行 6 套测试，汇总通过/失败，任何失败则以非零码退出。
 * 用法：npm test  （或 node tests/run-all.js）
 */
'use strict';
const { spawnSync } = require('child_process');
const path = require('path');
const ROOT = path.join(__dirname, '..');

const SUITES = [
  'test-regression.js',  // 回归：名称框导航/透视渲染/关键静态断言（15）
  'test-print.js',       // 打印视图：裁剪/隐藏行列/合并/页眉（23）
  'test-round5.js',      // 功能：图表联动/Alt+Enter/打印预览（18）
  'test-paste.js',       // 选择性粘贴：仅数值/仅格式/转置（14）
  'test-errors.js',      // 错误检查面板 + 标签移动（13）
  'test-fx.js',          // 函数向导：清单/搜索/插入（9）
];

let failed = 0, total = 0;
console.log('====== ExcelMaster 测试套件 ======');
for (const f of SUITES) {
  const p = path.join(__dirname, f);
  const r = spawnSync('node', [p], { cwd: ROOT, encoding: 'utf-8' });
  const out = (r.stdout || '') + (r.stderr || '');
  const m = out.match(/(\d+) PASS \/ (\d+) FAIL/) || out.match(/(\d+) PASS \/ (\d+) FAIL/);
  const passed = r.status === 0;
  if (m) total += Number(m[1]) + Number(m[2]);
  console.log((passed ? '✓ ' : '✗ ') + f + (m ? `（${m[1]} PASS / ${m[2]} FAIL）` : '') );
  if (!passed) {
    failed++;
    console.log('  └─ 失败详情：');
    out.split('\n').filter(l => l.startsWith('FAIL') || l.startsWith('Error') || /期望/.test(l)).slice(0, 10)
       .forEach(l => console.log('     ' + l));
  }
}
console.log('====== 汇总：套件 ' + (SUITES.length - failed) + '/' + SUITES.length + ' 通过，断言共 ' + total + ' 项 ======');
process.exit(failed ? 1 : 0);
