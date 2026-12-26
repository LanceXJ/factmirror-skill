#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
md_to_docx.py — 综述 Markdown → Word 终稿转换器（survey-self-audit Skill 组件）

功能：
  将带【来源，位置】标注的综述 Markdown 转换为格式规范的 .docx：
  标题层级 / 段落首行缩进 / 列表 / 表格 / 加粗 / 引用块
  中文正文宋体、标题黑体，自动设置字号行距。

用法：
  python md_to_docx.py <draft.md> [--out 综述终稿.docx] [--title 文档标题]

依赖：python-docx
"""
import argparse
import os
import re
import sys

def add_runs(par, text, base_bold=False):
    """处理 **加粗** 行内格式"""
    pos = 0
    for m in re.finditer(r'\*\*(.+?)\*\*', text):
        if m.start() > pos:
            r = par.add_run(text[pos:m.start()])
            r.bold = base_bold
        r = par.add_run(m.group(1))
        r.bold = True
        pos = m.end()
    if pos < len(text):
        r = par.add_run(text[pos:])
        r.bold = base_bold

def set_cjk(run, font_cn='宋体', font_en='Times New Roman'):
    run.font.name = font_en
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(
        '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts')
    if rFonts is None:
        rFonts = rPr.makeelement(
            '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts', {})
        rPr.append(rFonts)
    rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia',
               font_cn)

def main():
    ap = argparse.ArgumentParser(description='Markdown → docx')
    ap.add_argument('md', help='综述 Markdown 文件')
    ap.add_argument('--out', default=None, help='输出 .docx 路径')
    ap.add_argument('--title', default=None, help='封面/文档标题')
    args = ap.parse_args()

    try:
        from docx import Document
        from docx.shared import Pt, Cm, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
        from docx.enum.table import WD_TABLE_ALIGNMENT
    except ImportError:
        print('[ERROR] 缺少依赖 python-docx（pip install python-docx）', file=sys.stderr)
        sys.exit(2)

    with open(args.md, 'r', encoding='utf-8') as f:
        lines = f.read().splitlines()

    out = args.out or os.path.splitext(args.md)[0] + '.docx'
    doc = Document()

    # 页面与默认样式
    for sec in doc.sections:
        sec.top_margin, sec.bottom_margin = Cm(2.54), Cm(2.54)
        sec.left_margin, sec.right_margin = Cm(3.0), Cm(3.0)
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)
    style.element.rPr.rFonts.set(
        '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia', '宋体')

    heading_cfg = {1: ('黑体', 16, True), 2: ('黑体', 14, True),
                   3: ('黑体', 13, True), 4: ('黑体', 12, True)}

    i = 0
    n = len(lines)
    first_h1 = True
    while i < n:
        line = lines[i].rstrip()
        s = line.strip()
        if not s:
            i += 1
            continue
        # 表格
        if s.startswith('|') and i + 1 < n and re.match(r'^\|[\s\-:|]+\|$', lines[i + 1].strip()):
            header = [c.strip() for c in s.strip('|').split('|')]
            rows = []
            j = i + 2
            while j < n and lines[j].strip().startswith('|'):
                rows.append([c.strip() for c in lines[j].strip().strip('|').split('|')])
                j += 1
            table = doc.add_table(rows=1 + len(rows), cols=len(header))
            table.style = 'Table Grid'
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            for ci, h in enumerate(header):
                cell = table.rows[0].cells[ci]
                cell.text = ''
                p = cell.paragraphs[0]
                r = p.add_run(re.sub(r'\*\*', '', h))
                r.bold = True
                set_cjk(r, '黑体')
                r.font.size = Pt(10.5)
            for ri, row in enumerate(rows, start=1):
                for ci in range(len(header)):
                    val = row[ci] if ci < len(row) else ''
                    cell = table.rows[ri].cells[ci]
                    cell.text = ''
                    p = cell.paragraphs[0]
                    r = p.add_run(re.sub(r'\*\*', '', val))
                    set_cjk(r, '宋体')
                    r.font.size = Pt(10.5)
            i = j
            continue
        # 标题
        m = re.match(r'^(#{1,4})\s+(.*)$', s)
        if m:
            level = len(m.group(1))
            text = m.group(2).strip()
            if level == 1 and first_h1 and args.title is None:
                # 第一个 H1 作为文档大标题居中
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(text)
                r.bold = True
                r.font.size = Pt(18)
                set_cjk(r, '黑体')
                first_h1 = False
            else:
                h = doc.add_heading('', level=level)
                r = h.add_run(text)
                font_cn, size, bold = heading_cfg.get(level, ('黑体', 12, True))
                set_cjk(r, font_cn)
                r.font.size = Pt(size)
                r.bold = bold
                r.font.color.rgb = RGBColor(0, 0, 0)
            i += 1
            continue
        # 引用块
        if s.startswith('>'):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.75)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
            add_runs(p, s.lstrip('> ').strip())
            for r in p.runs:
                set_cjk(r, '楷体')
                r.font.size = Pt(10.5)
            i += 1
            continue
        # 列表
        m = re.match(r'^[-*]\s+(.*)$', s)
        if m:
            p = doc.add_paragraph(style='List Bullet')
            add_runs(p, m.group(1))
            for r in p.runs:
                set_cjk(r)
                r.font.size = Pt(12)
            i += 1
            continue
        m = re.match(r'^(\d+)[.、]\s+(.*)$', s)
        if m:
            p = doc.add_paragraph(style='List Number')
            add_runs(p, m.group(2))
            for r in p.runs:
                set_cjk(r)
                r.font.size = Pt(12)
            i += 1
            continue
        # 普通段落：首行缩进两字符，1.5倍行距
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(24)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        add_runs(p, s)
        for r in p.runs:
            set_cjk(r)
            r.font.size = Pt(12)
        i += 1

    doc.save(out)
    print(f'[OK] Word 终稿已生成: {os.path.abspath(out)}')

if __name__ == '__main__':
    main()
