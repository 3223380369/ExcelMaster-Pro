@echo off
chcp 65001 >nul
title 卓越表格 ExcelMaster
echo 正在启动卓越表格...
where electron >nul 2>nul
if %errorlevel%==0 (
  electron .
) else if exist node_modules\electron\dist\electron.exe (
  node_modules\electron\dist\electron.exe .
) else (
  echo 未检测到 Electron，将用默认浏览器打开 index.html...
  start "" "%~dp0index.html"
)
