# -*- coding: utf-8 -*-
"""把 deliverables/ 下的交付文档导出为 PDF（可选步骤：需要本机安装 Microsoft Word）。

用法： python src/04_文档/导出PDF.py
没有安装 Word 时该步骤可跳过，提交 Word 版即可（或手动用 Word「另存为 PDF」）。
"""
import os, sys, glob

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config

sys.stdout.reconfigure(encoding='utf-8')

try:
    import win32com.client as win32
except ImportError:
    print('未安装 pywin32，跳过 PDF 导出（不影响 Word 交付）')
    sys.exit(0)

pattern = os.path.join(config.DELIVERABLES, '**', '*.docx')
files = []
for f in glob.glob(pattern, recursive=True):
    norm = f.replace(os.sep, '/')
    if os.path.basename(f).startswith('~$'):
        continue
    if '/templates/' in norm:          # 模板不导出
        continue
    files.append(f)

if not files:
    print('deliverables/ 下没有 docx')
    sys.exit(0)

app = win32.DispatchEx('Word.Application')   # 独立实例，不碰用户正在编辑的 Word
app.Visible = False
app.DisplayAlerts = False
try:
    for f in files:
        pdf = os.path.splitext(f)[0] + '.pdf'
        if os.path.exists(pdf):
            os.remove(pdf)
        doc = app.Documents.Open(f, ReadOnly=True, AddToRecentFiles=False)
        doc.ExportAsFixedFormat(pdf, 17)     # 17 = wdExportFormatPDF
        doc.Close(SaveChanges=0)
        print('pdf:', os.path.relpath(pdf, ROOT), os.path.getsize(pdf), 'bytes')
finally:
    app.Quit()
    del app
print('done')
