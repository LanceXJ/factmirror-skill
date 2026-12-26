#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""make_reading_copy.py — 从已通过验收的终稿生成“无标注阅读版”（Markdown + Word）。

规则：
- 仅移除正文与表格中的【来源，位置】标注，不改写其余文字；
- 输出 `<名称>-无标注阅读版.md` 与同名 .docx；
- 该版本仅供阅读，不替代带来源标注的审计终稿，也不作为校验或举证依据。
"""
from __future__ import annotations

import argparse
import re
import subprocess
import sys
from pathlib import Path

CITATION_RE = re.compile(r'【[^【】\n]*】')


def strip_citations(text: str) -> tuple[str, int]:
    removed = 0
    while True:
        text, n = CITATION_RE.subn('', text)
        removed += n
        if n == 0:
            break
    return text, removed


def main() -> int:
    ap = argparse.ArgumentParser(description='终稿 Markdown → 无标注阅读版（md + docx）')
    ap.add_argument('md', help='已通过验收的终稿 Markdown')
    ap.add_argument('--out-md', default=None, help='输出 .md 路径')
    ap.add_argument('--out-docx', default=None, help='输出 .docx 路径')
    ap.add_argument('--title', default=None, help='文档标题')
    args = ap.parse_args()

    src = Path(args.md)
    if not src.is_file():
        print(f'[ERROR] 终稿不存在: {src}', file=sys.stderr)
        return 2
    stem = src.stem.replace('-无标注阅读版', '') + '-无标注阅读版'
    out_md = Path(args.out_md) if args.out_md else src.with_name(stem + '.md')
    out_docx = Path(args.out_docx) if args.out_docx else src.with_name(stem + '.docx')

    clean, removed = strip_citations(src.read_text(encoding='utf-8'))
    out_md.parent.mkdir(parents=True, exist_ok=True)
    out_md.write_text(clean, encoding='utf-8')

    docx_script = Path(__file__).resolve().parent / 'md_to_docx.py'
    cmd = [sys.executable, '-B', str(docx_script), str(out_md), '--out', str(out_docx)]
    if args.title:
        cmd += ['--title', args.title]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
    if proc.returncode != 0 or not out_docx.is_file():
        print(f'[ERROR] Word 阅读版生成失败: {(proc.stderr or proc.stdout or "")[:300]}', file=sys.stderr)
        return proc.returncode or 3

    remaining = len(CITATION_RE.findall(out_md.read_text(encoding='utf-8')))
    print(f'[OK] 无标注阅读版已生成（移除 {removed} 处标注，残留 {remaining}）；'
          '仅供阅读，不替代带标注审计终稿')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
