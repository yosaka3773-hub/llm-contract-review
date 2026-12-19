# -*- coding: utf-8 -*-
"""文档生成公共工具：按模板标题插入正文 / 图片（图题在下）/ 表格（表题在上）。

与 M1—M3 文档排版约定一致：宋体小四、1.5 倍行距、首行缩进 2 字符；
表题在表上方、图题在图下方、按章编号；每张图表都在正文中先引用后出现。
"""
import os
import copy
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


def _add_runs(p, text, size=12, font='宋体', bold=False):
    """往段落里写文字，支持 **加粗** 标记。"""
    if '**' not in text:
        run = p.add_run(text)
        run.font.size = Pt(size)
        run.font.name = font
        run.bold = bold
        run._element.rPr.rFonts.set(qn('w:eastAsia'), font)
        return
    for i, seg in enumerate(text.split('**')):
        if not seg:
            continue
        run = p.add_run(seg)
        run.font.size = Pt(size)
        run.font.name = font
        run.bold = bold or (i % 2 == 1)
        run._element.rPr.rFonts.set(qn('w:eastAsia'), font)


def _borders(table):
    tbl = table._tbl
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement('w:%s' % edge)
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), '4')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), '808080')
        borders.append(el)
    tbl.tblPr.append(borders)


class DocBuilder:
    def __init__(self, template_path):
        self.d = Document(template_path)
        self.snapshot = list(self.d.paragraphs)

    # ---------- 基础排版 ----------
    def clone_after(self, anchor, text='', size=12, indent=True, center=False, font='宋体',
                    space_after=4, bold=False):
        new_el = copy.deepcopy(anchor._p)
        for r in new_el.findall(qn('w:r')):
            new_el.remove(r)
        for h in new_el.findall(qn('w:hyperlink')):
            new_el.remove(h)
        anchor._p.addnext(new_el)
        p = Paragraph(new_el, anchor._parent)
        try:
            p.style = self.d.styles['Normal']
        except Exception:                                            # noqa: BLE001
            pass
        pf = p.paragraph_format
        pf.line_spacing = 1.5
        pf.space_after = Pt(space_after)
        pf.first_line_indent = Pt(size * 2) if (indent and text and not center) else Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.JUSTIFY
        if text:
            _add_runs(p, text, size=size, font=font, bold=bold)
        return p

    def add_pic(self, anchor, path, cap, width=14.0):
        pic_p = self.clone_after(anchor, center=True, indent=False)
        run = pic_p.add_run()
        run.add_picture(path, width=Cm(width))
        return self.clone_after(pic_p, cap, size=10.5, center=True, indent=False)

    def add_table(self, anchor, header, rows, widths=None, size=9.5):
        size = min(11.5, round(size * 1.25, 1))
        t = self.d.add_table(rows=1 + len(rows), cols=len(header))
        try:
            t.style = self.d.styles['Table Grid']
        except KeyError:
            t.style = self.d.styles['Normal Table']
            _borders(t)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        anchor._p.addnext(t._tbl)
        data = [header] + rows
        for i, row in enumerate(data):
            for j, val in enumerate(row):
                cell = t.cell(i, j)
                cell.text = ''
                p = cell.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.0
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (i == 0 or j == 0) else WD_ALIGN_PARAGRAPH.LEFT
                _add_runs(p, '' if val is None else str(val), size=size, font='宋体')
                if i == 0:
                    for r in p.runs:
                        r.bold = True
        t.autofit = False
        if widths:
            total = sum(widths)
            if total > 14.6:
                widths = [w * 14.6 / total for w in widths]
            for j, w in enumerate(widths):
                for row in t.rows:
                    row.cells[j].width = Cm(w)
        new_el = copy.deepcopy(anchor._p)
        for r in new_el.findall(qn('w:r')):
            new_el.remove(r)
        t._tbl.addnext(new_el)
        return Paragraph(new_el, anchor._parent)

    # ---------- 查找 / 替换 ----------
    def find(self, text, exact=True):
        for p in self.snapshot:
            t = p.text.strip()
            if (t == text) or (not exact and text in t):
                return p
        return None

    def replace_text(self, old, new):
        """把标题/占位段落里的文字整体替换为 new（保留段落样式）。"""
        p = self.find(old)
        if p is None:
            print('WARN replace_text not found:', old[:30])
            return None
        for r in list(p.runs):
            r._element.getparent().remove(r._element)
        _add_runs(p, new, size=12)
        return p

    def delete(self, text, contains=False):
        for p in list(self.d.paragraphs):
            if (p.text.strip() == text) or (contains and text in p.text.strip()):
                p._p.getparent().remove(p._p)

    def put(self, head_text, blocks, exact=True):
        """在标题段落后依次插入 blocks：
        ('p', text) 正文段落
        ('tbl', caption, header, rows, widths) 表题在上、表格在下
        ('img', path, caption, width) 图片、图题在下
        ('code', text) 等宽小字代码块
        """
        anchor = self.find(head_text, exact=exact)
        if anchor is None:
            print('WARN head not found:', head_text[:40])
            return None
        cur = anchor
        for b in blocks:
            kind = b[0]
            if kind == 'p':
                cur = self.clone_after(cur, b[1])
            elif kind == 'tbl':
                _, cap, header, rows, widths = b
                cur = self.clone_after(cur, cap, size=10.5, center=True, indent=False, space_after=2)
                cur = self.add_table(cur, header, rows, widths, size=9.5)
            elif kind == 'img':
                _, path, cap, width = b
                if os.path.exists(path):
                    cur = self.add_pic(cur, path, cap, width=width)
                else:
                    print('WARN image not found:', path)
            elif kind == 'code':
                cur = self.clone_after(cur, b[1], size=8.5, indent=False, font='Consolas', space_after=2)
        return cur

    def save(self, out_path):
        os.makedirs(os.path.dirname(out_path), exist_ok=True)
        self.d.save(out_path)
        return out_path
