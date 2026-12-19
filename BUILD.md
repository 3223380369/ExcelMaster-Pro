# 卓越表格 ExcelMaster · 打包为单文件 EXE

本应用是纯前端 HTML/JavaScript，可直接双击 `index.html` 运行。要打成独立 EXE 分发，使用 Electron + electron-builder。

## 1. 准备工作 (Windows)

需要 Node.js 18/20 LTS：

```powershell
node -v   # v18 或 v20
npm -v
```

## 2. 一键构建

```powershell
npm install
npm run build:portable
```

产物在 `dist\` 下：

```
dist\
└── win-unpacked\                      (解压运行版)
└── ExcelMaster-1.0.0-portable.exe     ← ★ 单文件便携 EXE
└── ExcelMaster-Setup-1.0.0.exe        ← ★ NSIS 安装器（npm run build:installer）
```

- **portable**：双击自解压运行，无需安装；设置保存在 EXE 同目录 `userData\`（可移植）
- **nsis**：可选安装路径、桌面/开始菜单快捷方式、**自动关联 .xlsx/.csv**

## 3. 打包前验证

```powershell
npm start        # 本地 Electron 加载 index.html，等同 EXE 内部体验
node --check main.js && node --check preload.js   # 语法检查
```

## 4. 验证 xlsx 兼容性

1. 在 Excel/WPS 里建一个带公式（VLOOKUP/XLOOKUP/IFS）和样式的工作簿，保存 `test.xlsx`
2. 双击 `index.html`（或 `npm start`），菜单 `文件` → `打开…`
3. 应完整还原：数据、公式、合并、列宽、字体、底色、边框、数字格式、冻结窗格

反向：在卓越表格编辑 → Ctrl+S 保存 xlsx → Excel 打开公式依然工作。

## 5. 自定义图标

1. 准备 256×256 PNG，用 ICO 转换工具生成多尺寸 ICO
2. 替换根目录 `icon.ico`
3. 重新执行 `npm run build:portable`

## 6. 已知限制

- 单页 1000 行 × 200 列（DOM 全渲染权衡；更大工作簿分 Sheet）
- 数据透视表暂未实现
- VBA 不兼容（用内置 JS 宏系统替代）
