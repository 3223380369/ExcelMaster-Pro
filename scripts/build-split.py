#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build-split.py — 工程化拆分构建：index.html 巨型单文件 → 模块化源码

职责：
  1. 从 index.html 提取 <style> → src/styles.css
  2. 从 index.html 提取内联 <script> → 按区段标记切割为 src/js/NN-*.js（9 个模块）
  3. 重建 index.html（HTML 骨架 + link stylesheet + 按依赖序 script 标签）
  4. 等价性自检：拼接 9 模块（去模块头）与原内联 JS 字符级一致

设计原则：
  - 无构建器多 script 标签（file:// 与 Electron file:// 均可加载，规避 ES modules CORS）
  - 模块共享 window 全局（function 声明 + 顶层 let），加载顺序即依赖顺序
"""
import io, re, sys, os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HTML = os.path.join(ROOT, 'index.html')

# 模块定义：(文件名, 模块注释, 起始区段标记, 结束区段标记[含])
MODULES = [
    ('01-core.js',     '核心：文件头/HyperFormula 引擎桥/工作簿模型', None,               '撤销/重做'),  # None = 从内联脚本起始（含文件头注释）
    ('02-undo.js',     '撤销与重做（双级快照：表级+全簿级）',        '撤销/重做',        '网格渲染'),
    ('03-grid.js',     '网格渲染/选区/状态栏/名称框导航/富文本',     '网格渲染',         '编辑（含工作表保护拦截）'),
    ('04-edit.js',     '编辑/键盘导航/鼠标交互/自动填充/行列宽高',   '编辑（含工作表保护拦截）', '复制/剪切/粘贴'),
    ('05-clipboard.js','复制粘贴/格式刷/样式/行列操作/排序/查找替换','复制/剪切/粘贴',   '图表（统一'),
    ('06-charts.js',   '图表/数据联动/冻结窗格/行列隐藏/工作表保护', '图表（统一',       '打印分页参考线'),
    ('07-print.js',    '打印分页参考线/真实打印视图',                '打印分页参考线',   '工作表管理'),
    ('08-io.js',       '工作表管理/右键菜单/文件IO/自动保存',        '工作表管理',       '菜单栏'),
    ('09-ui.js',       '菜单栏/工具栏/弹窗/MX.ui/Electron桥/启动',   '菜单栏',           None),  # None = 到内联脚本末尾
]

def read(p):
    with io.open(p, encoding='utf-8') as f:
        return f.read()

def write(p, s):
    with io.open(p, 'w', encoding='utf-8') as f:
        f.write(s)

def main():
    html = read(HTML)

    # ---- 已迁移状态检测：src/js 完整则提示并做完整性检查后退出（脚本为单向迁移工具） ----
    if 'src/js/01-core.js' in html and '<script>\n"use strict";' not in html:
        print('[info] index.html 已完成模块化迁移（src/js 为源文件，本脚本不再重跑）')
        missing = [f for f, _, _, _ in MODULES if not os.path.exists(os.path.join(ROOT, 'src', 'js', f))]
        assert not missing, 'src/js 缺失模块: ' + str(missing)
        n = html.count('<script src="src/js/')
        print(f'[verify] 9 个模块文件完整，index.html 引用 {n} 个标签')
        return

    # ---- 提取 CSS ----
    m = re.search(r'<style>\n?([\s\S]*?)</style>', html)
    assert m, '未找到 <style>'
    css = m.group(1).strip() + '\n'
    os.makedirs(os.path.join(ROOT, 'src', 'js'), exist_ok=True)
    write(os.path.join(ROOT, 'src', 'styles.css'), css)
    print(f'[css] src/styles.css {len(css.splitlines())} 行')

    # ---- 提取内联 JS ----
    m = re.search(r'<script>\n([\s\S]*?)\n</script>\n</body>', html)
    assert m, '未找到内联 <script>'
    js = m.group(1)
    lines = js.split('\n')
    # 内联脚本首行是 "use strict"; —— 模块文件不需要（挂全局），记录后剥离
    body = '\n'.join(lines[1:]) if lines[0].strip().startswith('"use strict"') else js
    print(f'[js] 内联脚本 {len(js.splitlines())} 行')

    # ---- 定位区段行号 ----
    def find(marker):
        if marker is None:
            return None
        for i, ln in enumerate(blines):
            if ('================= ' + marker) in ln or ('================ ' + marker) in ln:
                return i
        raise AssertionError('区段标记未找到: ' + marker)

    blines = body.split('\n')
    spans = []
    for fname, comment, start_marker, end_marker in MODULES:
        s = 0 if start_marker is None else find(start_marker)
        e = find(end_marker) if end_marker else len(blines)
        spans.append((fname, comment, s, e))
    # 校验：区间连续无缝、有序
    for k in range(len(spans) - 1):
        assert spans[k][3] == spans[k + 1][2], f'区间不连续: {spans[k][0]} 结束 {spans[k][3]} != {spans[k+1][0]} 起点 {spans[k+1][2]}'
    assert spans[0][2] == 0 and spans[-1][3] == len(blines), '首尾未覆盖全部内容'

    # ---- 写模块文件 ----
    rebuilt = []
    for fname, comment, s, e in spans:
        seg = '\n'.join(blines[s:e])
        header = f'/* ================================================================\n   ExcelMaster · {fname} — {comment}\n   （由 build-split.py 从 index.html 拆分生成，勿手改行序；改 index.html 后重跑脚本）\n   ================================================================ */\n"use strict";\n'
        write(os.path.join(ROOT, 'src', 'js', fname), header + seg + '\n')
        rebuilt.append(seg)
        print(f'[js] src/js/{fname} {e - s} 行（区段 {comment[:14]}…）')

    # ---- 等价性自检：拼接（去 "use strict"; 行）== 原内联体 ----
    joined = '\n'.join(rebuilt)
    assert joined == body, '等价性自检失败：拼接结果与原内联脚本不一致！'
    print(f'[verify] 等价性自检通过：{len(joined.splitlines())} 行 字符级一致')

    # ---- 重建 index.html ----
    tags = '\n'.join(f'<script src="src/js/{f}"></script>' for f, _, _, _ in MODULES)
    new_html = html
    # 1) style → link
    new_html = re.sub(r'<style>[\s\S]*?</style>',
                      '<link rel="stylesheet" href="src/styles.css">', new_html, count=1)
    # 2) 内联 script → 9 个模块标签
    new_html = re.sub(r'<script>\n[\s\S]*?\n</script>\n</body>',
                      tags + '\n</body>', new_html, count=1)
    assert '<script src="src/js/01-core.js">' in new_html and 'styles.css' in new_html
    assert new_html.count('<script src="src/js/') == len(MODULES)
    write(HTML, new_html)
    print(f'[html] index.html 重建完成 {len(new_html.splitlines())} 行（内联 JS 已模块化）')

if __name__ == '__main__':
    main()
