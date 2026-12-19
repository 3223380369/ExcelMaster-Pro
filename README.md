# 卓越表格 ExcelMaster · Pro

[![Build Windows EXE](https://github.com/3223380369/ExcelMaster-Pro/actions/workflows/build-exe.yml/badge.svg)](https://github.com/3223380369/ExcelMaster-Pro/actions/workflows/build-exe.yml)
[![Release](https://img.shields.io/github/v/release/3223380369/ExcelMaster-Pro)](https://github.com/3223380369/ExcelMaster-Pro/releases)
[![License](https://img.shields.io/badge/License-GPL--3.0-blue)](LICENSE.txt)

开源免费的 **Excel / WPS 桌面级替代品** — 纯 HTML + JavaScript 打造，由 **HyperFormula（505 函数）** 与 **SheetJS（xlsx 读写）** 驱动，可打包为单文件 EXE，双击即用、无需安装、完全离线。

---

## 🆚 竞品对比

| 能力 | ExcelMaster Pro | MS Excel | WPS 表格 |
|---|---|---|---|
| 安装体积 | ~69MB（便携单文件） | ~3GB | ~600MB |
| 完全离线 | ✓ | ✓ | 部分功能需联网 |
| 价格 | 免费（GPL-3.0） | 订阅制 | 免费+广告/会员 |
| 函数数量 | 505 | 470+ | 500 左右 |
| 图表 | 13 种 | 20+ | 20+ |
| 数据透视 | 基础（5 种聚合） | 完整 | 完整 |
| 宏 | JavaScript 沙箱 | VBA | VBA / JS |
| 源码开放 | ✓ | ✗ | ✗ |
| 单文件便携 | ✓ | ✗ | ✗ |

> 适用场景：轻量离线表格处理、数据快速整理与可视化、源码可审计环境。重量级需求（宏工作簿、大数据透视）请使用 Excel/WPS。

## ✨ 核心特性（对标 Excel/WPS）

### 桌面级界面（Excel 范式）
- **Ribbon 功能区**：8 个选项卡（文件/开始/插入/页面布局/数据/审阅/视图/公式），功能分组展示，双击选项卡折叠展开
- **单元格格式对话框**：Ctrl+1 一站式设置数字/对齐/字体/填充（应用到选区）
- **编辑栏确认按钮**（✓/✕，编辑态显示）、**Σ 自动求和**（选区下方插入 SUM）、**表格样式一键套用**（表头+斑马纹+边框，Excel 蓝）

### 表格基础
- 多工作表、单元格编辑、合并、列宽行高、字体/字号/颜色、底色、边框、数字格式（数值/百分比/货币/日期/科学计数/文本）、自动填充（等差 + 公式引用偏移）
- **冻结窗格**：冻结首行/首列/任意行列（视图 → 冻结）
- **行列隐藏**：右键或菜单隐藏/取消隐藏行与列
- **格式刷**：拾取当前格格式 → 点击目标区域批量应用
- **工作表保护**：密码保护后禁止编辑，标签显示 🔒

### 公式与数据
- **505 个函数**：HyperFormula 内置 423 个 + 扩展 82 个
  - 金融债券族：PRICE / YIELD / DURATION / MDURATION / TBILL 系列 / COUP 系列（含无效日期 #NUM! 防御）
  - 小计与日期：SUBTOTAL（1-11 聚合）/ WEEKDAY / WEEKNUM / ISOWEEKNUM / YEARFRAC
  - 动态数组族：XMATCH / SORTBY / RANDARRAY / TAKE / DROP / TOROW / TOCOL / WRAPROWS / WRAPCOLS / TEXTSPLIT / TEXTBEFORE / TEXTAFTER
  - 统计矩阵：LINEST / LOGEST / MINVERSE / MDETERM / FREQUENCY / GROWTH（formulajs 桥接）
- **数据透视表**（🧮 插件 / Ctrl+Alt+P）：**拖拽字段向导**——字段 chip 拖入行/列/值区（点击 chip 默认行区，区内 ✕ 移除）+ 求和/计数/平均/最大/最小 → 生成「透视表-N」新工作表，含行列总计（总体均值语义正确）；**支持刷新联动**——右键透视表标签「🔄 刷新透视表」按源数据重新聚合
- **格式刷**：单击拾取→点击应用；**双击按钮进入连续应用模式**（刷多个区域，Esc 退出）
- **名称框导航**：输入 `A5` / `A1:B10` / `销售数据!C3` 回车直达（Excel"转到"语义，**Ctrl+G 聚焦名称框**）
- **查找全部结果列表**：查找弹窗一键列出全部匹配（跨表可选），点击即跳转
- xlsx 双向兼容：打开 Excel 完整还原数据/公式/样式/合并/列宽/冻结/**富文本（runs 只读渲染）**；保存后 Excel 打开公式依然工作
- CSV 导入导出（PapaParse 自动分隔符）、JSON 工程文件、**真实打印视图系统**：打印区域裁剪真实生效、跳过隐藏行列、多工作表自动分页（page-break）、页眉（工作簿/表名/时间）、**打印预览模态** + **原生 PDF 导出**（printToPDF 矢量输出）+ **A4 分页参考线与页数估算**（横向段 × 纵向段）+ **打印方向智能建议**（列宽合计超 A4 纵向宽自动建议横向）
- **单元格内换行**：Alt+Enter 插入换行（编辑器自适应增高），自动开启换行样式并按行数增高行高（Excel 行为）
- **跨工作表查找替换**（含查找全部结果列表）+ **多级排序**（选区各列从左到右为主键到次键，公式预计算键无错位）

### 可视化与安全
- **13 种 ECharts 图表**（柱/条/折/面积/饼/环/雷达/散点/极坐标柱/热力/漏斗/仪表盘/桑基），实时预览后插入工作表；**拖拽移动 + 右下角拖拽调整尺寸 + 双击标题重新编辑 + 📥 一键导出 PNG + 右键菜单 + 数据变化自动联动刷新**（200ms 防抖 setOption）；完整数据范围随图表持久化，不截断
- **JavaScript 宏系统**（VBA 替代）：宏管理器（Ctrl+Alt+M）、`$` 沙箱 API、自动运行、逐宏快捷键、JSON 导入导出、黑名单静态安全检查
- **工作簿加密**：Web Crypto AES-256-GCM + PBKDF2（10 万次迭代）
- **恶意文件防护**：DDE/CVE-2018-10561 载荷扫描、公式注入告警、DOMPurify 净化
- 21 个功能插件：数据透视表（可刷新联动）、条件格式、数据验证、筛选、批注、超链接、二维码/条码/迷你图/图片/Markdown、i18n 中英切换、三套主题、模板、版本历史

## 📦 下载安装

到 [Releases 页面](https://github.com/3223380369/ExcelMaster-Pro/releases) 下载（推送自动构建发布）：

| 文件 | 说明 |
|---|---|
| `ExcelMaster-1.0.0-portable.exe` | **绿色便携版**，双击即运行，设置保存在 EXE 同目录 `userData\` |
| `ExcelMaster-Setup-1.0.0.exe` | 安装版（NSIS），自动关联 .xlsx / .csv 文件 |

> ⚠️ 更新版本时请先卸载/删除旧版再安装。

## 🚀 快速开始

**方式一：直接运行（零依赖）**

纯前端应用，双击 `index.html` 即可在浏览器中运行。

**方式二：本地开发 / 打包 EXE**

```powershell
npm install
npm start                # 本地运行（等同 EXE 内部体验）
npm run build:portable   # 构建单文件便携 EXE → dist\
npm run build:installer  # 构建 NSIS 安装器 → dist\
```

## 📁 项目结构

```
excel-master/
├── index.html              # 主应用骨架（HTML + link stylesheet + 按依赖序 script 标签，168 行）
├── src/                    # 模块化源码（scripts/build-split.py 拆分生成，等价性自检）
│   ├── styles.css          # 全部样式（132 行）
│   └── js/                 # 9 个职责模块（共享 window 全局，按序加载）
│       ├── 01-core.js      # 常量/工作簿模型/HyperFormula 引擎桥
│       ├── 02-undo.js      # 双级撤销快照（表级+全簿级）
│       ├── 03-grid.js      # 网格渲染/选区/名称框导航/富文本
│       ├── 04-edit.js      # 编辑/键盘/鼠标/自动填充/行列宽高
│       ├── 05-clipboard.js # 复制粘贴/格式刷/样式/行列操作/排序/查找
│       ├── 06-charts.js    # 13 种图表/联动/冻结/隐藏/保护
│       ├── 07-print.js     # 打印分页参考线/真实打印视图
│       ├── 08-io.js        # 工作表管理/右键菜单/文件IO/自动保存
│       └── 09-ui.js        # 菜单栏/工具栏/弹窗/MX.ui/Electron桥/启动
├── scripts/
│   └── build-split.py      # 拆分构建脚本（拼接与单文件字符级一致自检）
├── CHANGELOG.md            # 更新日志（Keep a Changelog 规范）
├── main.js                 # Electron 主进程（菜单/IPC/printToPDF/文件关联）
├── preload.js              # contextIsolation 最小桥
├── package.json            # npm + electron-builder 配置
├── lib/                    # 21 个第三方库（本地离线）
│   ├── hyperformula.min.js # 公式引擎（GPL-v3）
│   ├── xlsx.full.min.js    # xlsx 读写
│   ├── echarts.min.js      # 图表
│   └── ...                 # jspdf/papaparse/qrcode/marked/dayjs/diff 等
├── plugins/                # 21 个功能插件
│   ├── 00-core.js          # 插件框架（事件/UI 贡献/8s 超时隔离）
│   ├── 15-functions.js     # 82 个扩展函数（HF 423 → 505）
│   ├── 85-pivot.js         # 数据透视表（拖拽向导/5 种聚合/刷新联动）
│   ├── 89-macro.js         # JavaScript 宏系统
│   └── 99-security.js      # 安全加固（净化/加密/恶意扫描）
└── .github/workflows/      # CI：语法/模块校验 → 打包 EXE → asar 校验 → 发布 Release
```

## 🔄 持续集成

推送到 `main` 后 GitHub Actions 自动：语法检查 → electron-builder 打包便携版+安装版 → **asar 内容校验**（插件/引擎缺失即失败）→ 发布 Release。

## ⚠️ 已知限制

- **规模**：单页最大 1000 行 × 200 列（DOM 全渲染架构的权衡），更大工作簿请分 Sheet
- **图表类型**：13 种（选区数据天然匹配的类型）；K线/箱型/旭日/树图/关系图/词云需专用数据布局（OHLC/树形/节点边），未纳入
- **自动保存**：浏览器 localStorage 约 5MB 上限（超限会明确告警提示导出），EXE 版设置可存 EXE 同目录
- **VBA**：不兼容 `.xlsm` 二进制宏，请使用内置 JavaScript 宏系统
- **VLOOKUP 大表**：HyperFormula 3.x 为线性扫描（10 万行约 0.9s），建议改用 INDEX+MATCH
- **性能基线**：`npm run bench` 可复现引擎级基线——hfBuild 500×10 含公式 143ms · 单格编辑×200 共 11ms（传递依赖优化）· SUBTOTAL 2000 数值 1.6ms · 多表 20×100 构建 113ms
- **formulajs 统计桥的安全边界**：`lib/formula.min.js`（SUMIFS/COUNTIF/DSUM 等条件函数实现）内部使用 eval 构造条件表达式——威胁模型为**本地单机应用，公式作者即使用者**（无跨用户数据流，自担自输入）；已通过引擎隔离将公式执行限定为计算语义。对外发布环境中处理不可信来源的公式数据前，请先审阅该库实现
- **第三方许可**：19 个依赖库许可清单见 [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md)
- **CSV 导入防护**：DDE/远程加载类危险公式载荷（`=cmd|`/`=powershell|`/`HYPERLINK(`/`WEBSERVICE(` 等）会被拦截并转为文本（保留原值可查看）

## 📄 许可证

[GPL-3.0](LICENSE.txt) · Copyright © 2026 ExcelMaster

## 🙏 技术栈致谢

[HyperFormula](https://hyperformula.handsontable.com/) · [SheetJS](https://sheetjs.com/) · [ECharts](https://echarts.apache.org/) · [Electron](https://www.electronjs.org/) · jsPDF · PapaParse · dayjs · marked · DOMPurify 等
