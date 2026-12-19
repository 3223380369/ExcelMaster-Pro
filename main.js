/*
 * 卓越表格 ExcelMaster — Electron 主进程
 * 职责：
 *   1. 创建 BrowserWindow 加载 index.html
 *   2. 注册原生菜单（文件/编辑/视图/插入/格式/数据/帮助）
 *   3. 拦截 xlsx/CSV 打开请求，转发给渲染层处理
 *   4. 原生打印、导出 PDF、文件管理器集成
 *
 * 安全：
 *   - contextIsolation + 最小 preload API；nodeIntegration 关闭
 *   - 外链一律走系统默认浏览器；窗口内禁导航到任意外部站点
 */
'use strict';

const { app, BrowserWindow, Menu, dialog, shell, ipcMain } = require('electron');
const path = require('path');
const fs = require('fs');

/* 单实例锁：二次启动时唤起已有窗口（模块顶层不用 return，避免非标准写法） */
const gotLock = app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  /* 让 userData 可移植到 EXE 同目录，避免解压临时目录导致设置丢失 */
  if (process.platform === 'win32' && process.env.PORTABLE_EXECUTABLE_DIR) {
    app.setPath('userData', path.join(process.env.PORTABLE_EXECUTABLE_DIR, 'userData'));
  }

  let win = null;
  let pendingOpenFile = null;

  function createWindow() {
    win = new BrowserWindow({
      width: 1440,
      height: 920,
      minWidth: 900,
      minHeight: 600,
      backgroundColor: '#f5f6f7',
      title: '卓越表格 ExcelMaster',
      icon: path.join(__dirname, 'icon.ico'),
      show: false,
      webPreferences: {
        preload: path.join(__dirname, 'preload.js'),
        contextIsolation: true,
        nodeIntegration: false,
        sandbox: false,
        webSecurity: true,
        spellcheck: false,
        defaultEncoding: 'utf-8'
      }
    });

    win.loadFile('index.html');
    win.once('ready-to-show', () => { win.show(); });

    /* 外链走默认浏览器；禁止窗口内跳转外部站点 */
    win.webContents.setWindowOpenHandler(({ url }) => { shell.openExternal(url); return { action: 'deny' }; });
    win.webContents.on('will-navigate', (e, url) => {
      if (!url.startsWith('file://')) { e.preventDefault(); shell.openExternal(url); }
    });

    win.on('closed', () => { win = null; });

    if (pendingOpenFile) {
      win.webContents.once('did-finish-load', () => sendOpenFile(pendingOpenFile));
    }
  }

  function sendOpenFile(absPath) {
    if (!win) return;
    try {
      const buf = fs.readFileSync(absPath);
      const name = path.basename(absPath);
      win.webContents.send('excelmaster:open-file', {
        name,
        buf: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength)
      });
    } catch (e) { dialog.showErrorBox('打开失败', String(e && e.message || e)); }
  }

  /* ------------------ IPC ------------------ */
  ipcMain.handle('excelmaster:save-dialog', async (_e, { defaultName, filters }) => {
    const r = await dialog.showSaveDialog(win, {
      title: '保存文件',
      defaultPath: defaultName || '工作簿.xlsx',
      filters: filters || [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
    });
    if (r.canceled || !r.filePath) return null;
    return r.filePath;
  });

  ipcMain.handle('excelmaster:save-file', async (_e, { filePath, bytes }) => {
    try { fs.writeFileSync(filePath, Buffer.from(bytes)); return { ok: true }; }
    catch (e) { return { ok: false, err: String(e && e.message || e) }; }
  });

  ipcMain.handle('excelmaster:open-dialog', async (_e, { filters, title }) => {
    const r = await dialog.showOpenDialog(win, {
      title: title || '打开文件',
      properties: ['openFile'],
      filters: filters || [{ name: '表格文件', extensions: ['xlsx', 'xls', 'xlsm', 'xlsb', 'csv'] }]
    });
    if (r.canceled || !r.filePaths || !r.filePaths.length) return null;
    const p = r.filePaths[0];
    try {
      const buf = fs.readFileSync(p);
      return { name: path.basename(p), buf: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) };
    } catch (e) { dialog.showErrorBox('读取失败', String(e && e.message || e)); return null; }
  });

  ipcMain.handle('excelmaster:open-folder', async () => {
    const r = await dialog.showOpenDialog(win, { title: '选择数据文件夹', properties: ['openDirectory'] });
    if (r.canceled || !r.filePaths.length) return null;
    shell.openPath(r.filePaths[0]);
    return r.filePaths[0];
  });

  /* 导出 PDF：webContents.printToPDF（真实矢量输出，优于截图方案） */
  ipcMain.handle('excelmaster:export-pdf', async (_e, { landscape }) => {
    try {
      const pdf = await win.webContents.printToPDF({
        landscape: !!landscape,
        printBackground: true,
        pageSize: 'A4',
        displayHeaderFooter: true,
        headerTemplate: '<div style="font-size:8px;width:100%;text-align:center;color:#888;">卓越表格 ExcelMaster</div>',
        footerTemplate: '<div style="font-size:8px;width:100%;text-align:center;color:#888;">第 <span class="pageNumber"></span> 页 / 共 <span class="totalPages"></span> 页</div>',
        margins: { top: 0.5, bottom: 0.5, left: 0.4, right: 0.4 }
      });
      const r = await dialog.showSaveDialog(win, {
        title: '导出 PDF',
        defaultPath: (win.getTitle().replace(/ - /, '-') || '工作簿') + '.pdf',
        filters: [{ name: 'PDF 文档', extensions: ['pdf'] }]
      });
      if (r.canceled || !r.filePath) return { ok: false, canceled: true };
      fs.writeFileSync(r.filePath, pdf);
      return { ok: true, path: r.filePath };
    } catch (e) { return { ok: false, err: String(e && e.message || e) }; }
  });

  ipcMain.handle('excelmaster:print', async () => {
    try { win.webContents.print({ silent: false, printBackground: true }); return { ok: true }; }
    catch (e) { return { ok: false, err: String(e && e.message || e) }; }
  });

  ipcMain.on('excelmaster:menu-action', (_e, action) => {
    if (win) win.webContents.send('excelmaster:menu-action', action);
  });

  /* ------------------ 原生菜单 ------------------ */
  function send(action) { return () => win && win.webContents.send('excelmaster:menu-action', action); }

  function buildMenu() {
    const isMac = process.platform === 'darwin';
    const tmpl = [
      {
        label: '文件(&F)',
        submenu: [
          { label: '新建工作簿\tCtrl+N', click: send('new') },
          { label: '打开…\tCtrl+O', click: send('open') },
          { type: 'separator' },
          { label: '保存为 xlsx…\tCtrl+S', click: send('save') },
          { label: '保存为工程文件(.json)', click: send('save-json') },
          { label: '导入 CSV…', click: send('import-csv') },
          { label: '导出当前表为 CSV', click: send('export-csv') },
          { label: '导出 PDF…', click: send('export-pdf') },
          { type: 'separator' },
          { label: '打印…\tCtrl+P', click: send('print') },
          isMac ? { role: 'close' } : { role: 'quit' }
        ]
      },
      {
        label: '编辑(&E)',
        submenu: [
          { label: '撤销\tCtrl+Z', click: send('undo') },
          { label: '重做\tCtrl+Y', click: send('redo') },
          { type: 'separator' },
          { label: '剪切\tCtrl+X', click: send('cut') },
          { label: '复制\tCtrl+C', click: send('copy') },
          { label: '粘贴\tCtrl+V', click: send('paste') },
          { label: '格式刷', click: send('format-painter') },
          { type: 'separator' },
          { label: '查找/替换\tCtrl+F', click: send('find') },
          { label: '全选\tCtrl+A', click: send('selectall') }
        ]
      },
      {
        label: '视图(&V)',
        submenu: [
          { label: '放大\tCtrl+=', accelerator: 'CmdOrCtrl+=', click: send('zoom-in') },
          { label: '缩小\tCtrl+-', accelerator: 'CmdOrCtrl+-', click: send('zoom-out') },
          { label: '重置缩放 100%', click: send('zoom-reset') },
          { type: 'separator' },
          { label: '冻结首行', click: send('freeze-row') },
          { label: '冻结首列', click: send('freeze-col') },
          { label: '取消冻结', click: send('freeze-none') },
          { type: 'separator' },
          { role: 'reload' },
          { role: 'togglefullscreen' },
          { role: 'toggleDevTools' }
        ]
      },
      {
        label: '插入(&I)',
        submenu: [
          { label: '图表…\tCtrl+Shift+V', click: send('insert-chart') },
          { label: '插入工作表', click: send('insert-sheet') },
          { label: '函数向导…', click: send('fx') }
        ]
      },
      {
        label: '格式(&O)',
        submenu: [
          { label: '粗体\tCtrl+B', click: send('bold') },
          { label: '斜体\tCtrl+I', click: send('italic') },
          { label: '下划线\tCtrl+U', click: send('underline') },
          { type: 'separator' },
          { label: '合并单元格', click: send('merge') },
          { label: '数字格式…', click: send('numfmt') },
          { label: '隐藏行', click: send('hide-rows') },
          { label: '取消隐藏行', click: send('unhide-rows') },
          { label: '隐藏列', click: send('hide-cols') },
          { label: '取消隐藏列', click: send('unhide-cols') }
        ]
      },
      {
        label: '数据(&D)',
        submenu: [
          { label: '升序排序', click: send('sort-asc') },
          { label: '降序排序', click: send('sort-desc') },
          { type: 'separator' },
          { label: '条件格式…', click: send('cf') },
          { label: '数据验证…', click: send('dv') },
          { label: '自动筛选', click: send('filter') }
        ]
      },
      {
        label: '审阅(&R)',
        submenu: [
          { label: '保护工作表…', click: send('protect') },
          { label: '工作簿加密导出…', click: send('encrypt') },
          { type: 'separator' },
          { label: '所有批注…', click: send('comments') }
        ]
      },
      {
        label: '帮助(&H)',
        submenu: [
          { label: '关于卓越表格', click: send('about') },
          { label: '函数列表 (500+)', click: send('functions') },
          { label: '快捷键', click: send('shortcuts') }
        ]
      }
    ];
    if (isMac) tmpl.unshift({ role: 'appMenu' });
    Menu.setApplicationMenu(Menu.buildFromTemplate(tmpl));
  }

  /* ------------------ 启动 ------------------ */
  app.whenReady().then(() => {
    const argv = process.argv.slice(1);
    const fileArg = argv.find(a => /\.(xlsx|xls|xlsm|xlsb|csv)$/i.test(a));
    if (fileArg) pendingOpenFile = path.resolve(fileArg);

    buildMenu();
    createWindow();

    app.on('activate', () => { if (BrowserWindow.getAllWindows().length === 0) createWindow(); });
  });

  app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });

  /* macOS 拖放/双击文件 */
  app.on('open-file', (event, p) => {
    event.preventDefault();
    if (win && !win.webContents.isLoading()) sendOpenFile(p);
    else pendingOpenFile = p;
  });
}
