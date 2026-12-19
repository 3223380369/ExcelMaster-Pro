/*
 * 卓越表格 ExcelMaster — Preload 桥
 * 只暴露经过审批的最小 API；不暴露 Node.js 全局。
 */
'use strict';

const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('excelmaster', {
  /** 弹窗选择保存路径，返回完整路径或 null */
  saveDialog: (defaultName, filters) => ipcRenderer.invoke('excelmaster:save-dialog', { defaultName, filters }),

  /** 把 Uint8Array 写入指定文件路径 */
  saveToFile: (filePath, bytes) => ipcRenderer.invoke('excelmaster:save-file', { filePath, bytes }),

  /** 弹窗选择本地文件并读取为字节 */
  openDialog: (filters, title) => ipcRenderer.invoke('excelmaster:open-dialog', { filters, title }),

  /** 选择文件夹并用资源管理器打开 */
  openFolder: () => ipcRenderer.invoke('excelmaster:open-folder'),

  /** 原生导出 PDF（printToPDF 矢量输出） */
  exportPDF: (landscape) => ipcRenderer.invoke('excelmaster:export-pdf', { landscape }),

  /** 调起系统打印对话框 */
  print: () => ipcRenderer.invoke('excelmaster:print'),

  /** 启动后 / 拖放 / 命令行传入的待打开文件 */
  onOpenFile: (cb) => ipcRenderer.on('excelmaster:open-file', (_e, payload) => cb(payload)),

  /** 主进程菜单触发的动作 */
  onMenuAction: (cb) => ipcRenderer.on('excelmaster:menu-action', (_e, action) => cb(action)),

  /** 平台信息 */
  platform: process.platform
});
