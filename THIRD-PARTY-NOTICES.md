# 第三方组件许可清单（Third-Party Notices）

本项目（GPL-3.0）引用的第三方库及其许可。各库许可以其**发布包内随附的 LICENSE/README 声明为准**，本表供快速参考。

| 库文件 | 用途 | 许可 |
|---|---|---|
| `lib/hyperformula.min.js` | 公式引擎（423 内置函数） | GPL-3.0（Handsontable）· 与本项目许可一致 |
| `lib/xlsx.full.min.js` | xlsx/xls/xlsm/xlsb 读写 | Apache-2.0（SheetJS 社区版） |
| `lib/echarts.min.js` | 13 种图表渲染 | Apache-2.0 |
| `lib/jspdf.umd.min.js` | PDF 生成 | MIT |
| `lib/html2canvas.min.js` | PDF 截图备援 | MIT |
| `lib/papaparse.min.js` | CSV 解析 | MIT |
| `lib/dayjs.min.js` | 日期工具 | MIT |
| `lib/purify.min.js` | DOMPurify HTML 净化 | Apache-2.0 / MPL-2.0 双许可 |
| `lib/qrcode-generator.js` | 二维码生成 | MIT |
| `lib/qrious.min.js` | 二维码渲染 | GPL-3.0 |
| `lib/JsBarcode.all.min.js` | 条码生成 | MIT |
| `lib/marked.min.js` | Markdown 解析 | MIT |
| `lib/lodash.min.js` | 工具函数 | MIT |
| `lib/diff_match_patch.js` | 版本历史差异对比 | Apache-2.0 |
| `lib/numeric.min.js` | 统计矩阵计算 | LGPL-3.0 / MIT 双许可 |
| `lib/jstat.min.js` | 统计分布 | MIT |
| `lib/numeral.js` | 数字格式化 | MIT |
| `lib/formula.min.js` | formulajs 统计/文本函数桥 | MIT |
| `lib/diff2html.min.js` | 差异 HTML 渲染 | MIT |

## 许可兼容性说明

- 本项目主许可为 **GPL-3.0**，与 GPL-3.0（HyperFormula、qrious）一致；
- MIT / Apache-2.0 / BSD 类宽松许可可并入 GPL-3.0 项目（保留各自版权声明即可）；
- **LGPL-3.0**（numeric.js）以动态引用方式（前端 script 加载、未修改库本体）使用，符合 LGPL 的库分离要求；
- 如需以非 GPL 条款再分发本项目，需替换 HyperFormula（商业许可可向 Handsontable 采购）与 qrious 组件。

## 安全审计记录

- 2026-12-19 全仓库安全扫描（双模式 293 项发现）已处置：CSV 公式注入防护落地、formulajs eval 威胁模型已披露（README 已知限制）、lib 规则告警归类为第三方依赖版本跟踪项。
