#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
check_annotations.py — 来源标注校验器（survey-self-audit Skill 组件）

功能：
  校验综述草稿中的【来源材料名称，具体位置】标注：
  1. 标注格式合法性（成对【】、含位置分隔）
  2. 来源材料名是否存在（与 evidence.json 的材料名精确/模糊匹配）
  3. 具体位置是否真实存在（该材料下是否有对应章节/编号/表行/页码）
  4. 疑似事实性陈述缺标注扫描（含数字/日期/百分比/具体指标词但无标注的句子）

用法：
  python check_annotations.py <草稿.md|txt|docx> --evidence evidence.json [--report report.md]
"""
import argparse
import difflib
import json
import os
import re
import sys

# 便携运行时（python311._pth）会固定 sys.path，不会自动加入脚本所在目录；
# 显式补上，保证从任意 cwd 启动都能引用同目录模块。
_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from report_safe import md_safe

def read_draft(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == '.docx':
        import docx
        d = docx.Document(path)
        parts = [p.text for p in d.paragraphs]
        for tb in d.tables:
            for r in tb.rows:
                parts.append(' | '.join(c.text for c in r.cells))
        return '\n'.join(parts)
    for enc in ('utf-8', 'gbk'):
        try:
            with open(path, 'r', encoding=enc) as f:
                return f.read()
        except UnicodeDecodeError:
            continue
    with open(path, 'r', encoding='utf-8', errors='ignore') as f:
        return f.read()

def norm_name(s):
    """归一化材料名/位置：去扩展名、空格、括号、书名号、标点与层级分隔符
    （兼容"工作表[X]第N行"与证据库"工作表[X] > 第N行"两种写法）"""
    s = os.path.splitext(s)[0] if ('.' in s[-6:]) else s
    return re.sub(r'[\s《》〈〉\.。_\-—（）()·\[\]【】>＞/]', '', s)

def split_sentences(text):
    text = re.sub(r'\s+', ' ', text)
    parts = re.split(r'(?<=[。！？!?；;])', text)
    return [p.strip() for p in parts if p.strip()]

FACT_SIGNAL_RE = re.compile(
    r'\d+(?:\.\d+)?(?:万亿|亿|万|%|％|倍|元|美元|项|家|起|个|次|人|ms|GB|TB|nm|TOPS/W)'
    r'|20\d{2}\s*年|19\d{2}\s*年'
)

def main():
    ap = argparse.ArgumentParser(description='来源标注校验')
    ap.add_argument('draft', help='综述草稿文件')
    ap.add_argument('--evidence', default='evidence.json')
    ap.add_argument('--report', default=None)
    args = ap.parse_args()

    # ---- 输入前置校验（与 verify_claims.py 保持一致）----
    if not os.path.isfile(args.draft):
        print(f'[ERROR] 草稿文件不存在: {args.draft}', file=sys.stderr)
        sys.exit(2)
    if not os.path.isfile(args.evidence):
        print(f'[ERROR] 证据库不存在: {args.evidence}（先运行 parse_materials.py）',
              file=sys.stderr)
        sys.exit(2)
    try:
        with open(args.evidence, 'r', encoding='utf-8') as f:
            store = json.load(f)
    except json.JSONDecodeError as e:
        print(f'[ERROR] 证据库 JSON 解析失败: {args.evidence}', file=sys.stderr)
        print(f'  {e}', file=sys.stderr)
        print('  该文件可能已损坏，或不是 parse_materials.py 的产出，请重新生成。',
              file=sys.stderr)
        sys.exit(2)
    if 'materials' not in store:
        print(f'[ERROR] 证据库结构异常（缺少 materials 字段）: {args.evidence}',
              file=sys.stderr)
        sys.exit(2)
    sources = {m['source']: m for m in store['materials']}
    norm_sources = {norm_name(s): s for s in sources}

    draft = read_draft(args.draft)
    # 与 verify_claims.py 保持一致的草稿剥离：Markdown 标题行、独立小节编号行（1.4 / 3.2.1）、
    # 平台 AIGC 水印行（仅从扫描缓冲排除，不修改原文件）。
    # 原因：docx/txt 草稿的标题无 # 前缀，split_sentences 会把标题行与正文首句合并成假句，
    # 产生"标题句缺标注"误报；剥离后 md/txt/docx 三类草稿行为一致。
    draft = re.sub(r'^#{1,6}\s*.*$', '', draft, flags=re.M)
    draft = re.sub(r'^\s*\d+(?:\.\d+)+\s+\S.*$', '', draft, flags=re.M)
    draft = re.sub(r'^.*AIGC标识.*$', '', draft, flags=re.M)
    sentences = split_sentences(draft)

    # ---------- 1-3. 标注校验 ----------
    ann_re = re.compile(r'【([^【】]*)】')
    valid, invalid = [], []
    total_ann = 0
    for sent in sentences:
        for am in ann_re.finditer(sent):
            total_ann += 1
            inner = am.group(1).strip()
            # 分隔符兼容：，, ：:
            parts = re.split(r'[，,：:]', inner, maxsplit=1)
            src = parts[0].strip()
            loc = parts[1].strip() if len(parts) > 1 else ''
            problems = []
            # 来源匹配
            matched_src = None
            if src in sources:
                matched_src = src
            elif norm_name(src) in norm_sources:
                matched_src = norm_sources[norm_name(src)]
            else:
                # 模糊匹配
                cand = difflib.get_close_matches(norm_name(src), list(norm_sources), n=1, cutoff=0.6)
                if cand:
                    matched_src = norm_sources[cand[0]]
                    problems.append(f'来源名写法与材料名不一致，应为「{matched_src}」')
            if matched_src is None:
                problems.append(f'来源「{src}」不在材料包中（可用：{"、".join(sources)}）')
                invalid.append({'annotation': am.group(0), 'sentence': sent[:200], 'problems': problems})
                continue
            # 位置匹配
            if not loc:
                problems.append('缺少具体位置（格式：【来源材料名称，具体位置】）')
            else:
                mat = sources[matched_src]
                loc_norm = norm_name(loc)
                # 范围位置支持：如"第2-201行"，校验首尾端点均存在
                rng = re.match(r'^第\s*(\d+)\s*[-—~至到]\s*(\d+)\s*行$', loc.strip())
                hit = None
                if rng:
                    a, b = int(rng.group(1)), int(rng.group(2))
                    ok_a = any(f'第{a}行' in e['location'] for e in mat['entries'])
                    ok_b = any(f'第{b}行' in e['location'] for e in mat['entries'])
                    if not (ok_a and ok_b):
                        problems.append(f'范围位置「{loc}」端点（第{a}行/第{b}行）'
                                        f'在该材料中未找到')
                else:
                    for e in mat['entries']:
                        if loc_norm and (loc_norm in norm_name(e['location']) or loc_norm in norm_name(e['text'])[:80]):
                            hit = e
                            break
                    if hit is None:
                        problems.append(f'位置「{loc}」在该材料中未找到，可用位置示例：'
                                        f'{sample_locations(mat)}')
            if problems:
                invalid.append({'annotation': am.group(0), 'sentence': sent[:200], 'problems': problems})
            else:
                valid.append({'annotation': am.group(0), 'sentence': sent[:120]})

    # ---------- 4. 缺标注扫描 ----------
    # 表格盲区防护：split_sentences 会把无句号的表格压平成一个长句，
    # 句中若含任何【】单元格，旧逻辑整句跳过 → 未标注单元格逃逸。
    # 修复：含表格分隔符 | 且含标注的句子，剥离【…】后对残留复检事实信号。
    ann_strip_re = re.compile(r'【[^【】]*】')
    missing = []
    for sent in sentences:
        has_ann = ('【' in sent or '】' in sent)
        # 表格行：去掉已标注部分后若仍有事实信号，说明存在未标注的数值
        if has_ann and '|' in sent:
            residue = ann_strip_re.sub('', sent)
            if FACT_SIGNAL_RE.search(residue):
                missing.append('[表格行存在未标注数值] ' + residue.strip()[:200])
            continue
        if has_ann:
            continue
        # 跳过标题/目录行
        if sent.startswith('#') or len(sent) < 15:
            continue
        if FACT_SIGNAL_RE.search(sent):
            missing.append(sent[:200])

    # ---------- 报告 ----------
    lines = []
    lines.append('# 来源标注校验报告')
    lines.append('')
    lines.append(f'- 标注总数：{total_ann} | ✅ 有效 {len(valid)} | ❌ 无效 {len(invalid)}')
    lines.append(f'- 疑似事实性陈述缺标注：{len(missing)} 句（含数字/日期等事实信号但无【】）')
    lines.append('')
    lines.append('## ❌ 无效标注')
    lines.append('')
    if not invalid:
        lines.append('（无）')
    for it in invalid:
        lines.append(f"- {md_safe(it['annotation'])}")
        lines.append(f"  - 句子：{md_safe(it['sentence'])}")
        for p in it['problems']:
            lines.append(f'  - 问题：{md_safe(p)}')
    lines.append('')
    lines.append('## ⚠️ 疑似缺标注（需人工/审计确认：是事实句则补标注，是分析句则确认无夹带新事实）')
    lines.append('')
    if not missing:
        lines.append('（无）')
    for i, s in enumerate(missing, 1):
        lines.append(f'{i}. {md_safe(s)}')
    lines.append('')
    lines.append('> 处置：无效标注 → 修正来源名/位置；缺标注 → 补【来源，位置】或改写为不依赖新事实的分析句。')

    report = '\n'.join(lines)
    if args.report:
        with open(args.report, 'w', encoding='utf-8') as f:
            f.write(report)
        print(f'[OK] 报告已写入: {os.path.abspath(args.report)}')
    print(f'[OK] 标注校验完成：✅{len(valid)} ❌{len(invalid)}，疑似缺标注 {len(missing)} 句')
    if invalid or missing:
        print('[!] 存在需处置项，详见报告。')

def sample_locations(mat, n=5):
    """给出该材料可用的位置示例"""
    seen, out = set(), []
    for e in mat['entries']:
        loc = e['location'].split(' > ')[0] if ' > ' in e['location'] else e['location']
        if loc and loc not in seen:
            seen.add(loc)
            out.append(loc)
        if len(out) >= n:
            break
    return '、'.join(f'「{o}」' for o in out) or '（无）'

if __name__ == '__main__':
    main()
