#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
verify_claims.py — 综述草稿数值一致性校验器（survey-self-audit Skill 组件）

功能：
  从综述草稿中抽取全部数值，与证据库（evidence.json，由 parse_materials.py 生成）
  中的原文数值逐个比对，输出三类结果：
    ✅ VERIFIED    草稿数值在材料原文中存在（列出出处）
    ⚠️ NEAR_MISS   与材料中某数值数字相同但量级/小数位不同 → 疑似转述失真
    ❌ NOT_FOUND   材料中不存在（编造值 / 抄写错误 / 未声明的派生值）→ 必须逐条处置

  另做草稿内部一致性检查：同一数字串在草稿中出现多种写法。

用法：
  python verify_claims.py <草稿.md|txt|docx> --evidence evidence.json [--report report.md]

处置规则见 SKILL.md Phase 5。
"""
import argparse
import json
import os
import re
import sys

# 便携运行时（python311._pth）会固定 sys.path，不会自动加入脚本所在目录；
# 显式补上，保证从任意 cwd 启动都能引用同目录模块。
_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from parse_materials import NUM_RE, MAG_FACTOR, RANGE_TAIL_RE
from report_safe import md_safe

ANNOTATION_RE = re.compile(r'【[^】]*】')

# ---------- 单位类别（防止 50倍 ↔ 50% 之类的假阳性匹配） ----------
UNIT_CLASS = {
    '%': 'pct', '％': 'pct',
    '倍': 'mult', 'x': 'mult', 'X': 'mult',
    '美元': 'usd', '元': 'cny',
    'ms': 'ms', 'us': 'us', 'ns': 'ns', 's': 'sec', '秒': 'sec',
    'GB': 'GB', 'TB': 'TB', 'MB': 'MB', 'KB': 'KB',
    'nm': 'nm', 'μm': 'um', 'TOPS/W': 'topsw',
    'token': 'tok', 'tokens': 'tok', '词符': 'tok',
    '项': 'u项', '家': 'u家', '起': 'u起', '个': 'u个', '次': 'u次',
    '人': 'u人', '张': 'u张', '条': 'u条', '款': 'u款', '台': 'u台',
    '名': 'u名', '份': 'u份', '字': 'u字',
}

def unit_class(u):
    return UNIT_CLASS.get(u, 'any' if not u else 'other:' + u)

def unit_compatible(u1, u2):
    """单位兼容：同类、或一方为空（any）、或互为别名（pct/mult/tok 内部已归并）"""
    c1, c2 = unit_class(u1), unit_class(u2)
    return c1 == c2 or c1 == 'any' or c2 == 'any'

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

def split_sentences(text):
    """粗粒度分句（中文句号/问叹号/换行）"""
    text = re.sub(r'\s+', ' ', text)
    parts = re.split(r'(?<=[。！？!?；;])', text)
    return [p.strip() for p in parts if p.strip()]

def main():
    ap = argparse.ArgumentParser(description='草稿数值一致性校验')
    ap.add_argument('draft', help='综述草稿文件（.md/.txt/.docx）')
    ap.add_argument('--evidence', default='evidence.json', help='证据库 JSON')
    ap.add_argument('--report', default=None, help='报告输出路径（默认打印到stdout）')
    args = ap.parse_args()

    # ---- 输入前置校验（与 check_annotations.py 保持一致）----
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
    mat_nums = store.get('numbers', [])

    draft = read_draft(args.draft)
    # 去掉标注内部文本（位置引用中的数字不算主张）
    draft_scrub = ANNOTATION_RE.sub('【…】', draft)
    # 去掉 Markdown 标题行与独立的小节编号行（1.4 / 3.2.1 等）——
    # docx/txt 草稿的标题无 # 前缀，须按编号形态剥离，对三类草稿一致生效
    draft_scrub = re.sub(r'^#{1,6}\s*.*$', '', draft_scrub, flags=re.M)
    draft_scrub = re.sub(r'^\s*\d+(?:\.\d+)+\s+\S.*$', '', draft_scrub, flags=re.M)
    # 去掉平台 AIGC 水印行（仅从扫描缓冲排除，不修改文件；水印 UUID 含大量数字会污染校验）
    draft_scrub = re.sub(r'^.*AIGC标识.*$', '', draft_scrub, flags=re.M)

    # 建立材料数值索引：digit_key → [occurrences]，norm → [occurrences]
    by_digit = {}
    by_norm = {}
    for n in mat_nums:
        by_digit.setdefault(n['digit_key'], []).append(n)
        by_norm.setdefault(round(n['norm'], 6), []).append(n)

    results = []  # {status, raw, num, mag, unit, sentence, matches}
    seen = {}     # 草稿内部写法一致性
    for sent in split_sentences(draft_scrub):
        for m in NUM_RE.finditer(sent):
            num_s = m.group('num')
            mag = m.group('mag') or ''
            unit = m.group('unit') or ''
            if unit in ('亿', '万') and not mag:
                mag, unit = unit, ''
            # 范围表达量级继承（与 parse_materials.extract_numbers 保持一致）：
            # 「X到Y亿」中前半数字 X 须继承量级，否则草稿侧与材料侧归一化口径
            # 不对称——材料侧已继承而草稿侧未继承，会导致正确引用被误判。
            if not mag:
                tail = RANGE_TAIL_RE.match(sent[m.end():])
                if tail and tail.group(1):
                    mag = tail.group(1)
            try:
                num = float(num_s)
            except ValueError:
                continue
            raw = m.group(0).strip()
            norm = num * MAG_FACTOR.get(mag, 1)
            digit_key = num_s.replace('.', '')
            low_risk = bool(re.match(r'^(19|20)\d{2}$', num_s)) or \
                       (num < 31 and not mag and not unit)

            # 1) 精确匹配：norm 相等 且 单位兼容（同值同量级同类单位）
            exact = [o for o in by_norm.get(round(norm, 6), [])
                     if unit_compatible(unit, o['unit'])]
            # 数字串相同（兼容数值与量级词间带空格的写法变体）
            same_digits = by_digit.get(digit_key, [])
            # 近似数字串：等长且恰好差 1 个字符（如同量级两位数互换尾位）
            # 门槛（多轮实测迭代定）：数字串长度 ≥4 且量级与单位严格相等。
            # ① 长度门槛：三位数串的 1 位差区分度不足——会与材料中的裸数字、序号、
            #    含字母的型号编号大量误配；且追加"草稿侧带单位"条件亦不足以消除：
            #    与材料中同量级同单位的相近值仍会误配。
            #    四位以上数字串的 1 位差才具备区分度。
            # ② 严格相等：近似匹配会驱动修正动作，宁可漏报不可误报；
            #    量级错配（无单位裸数 vs 带量级数）必须排除。精确匹配路径仍用宽松兼容。
            # 三位数抄写错误落 NOT_FOUND，由其处置文案兜底（高度接近应改回原文而非删除）。
            near = []
            if len(digit_key) >= 4:
                for dk, occ in by_digit.items():
                    if dk == digit_key or len(dk) != len(digit_key):
                        continue
                    if edit_distance_1(dk, digit_key):
                        near.extend(o for o in occ
                                    if o['mag'] == mag and o['unit'] == unit)
            if near:
                near = uniq_src(near)

            item = {'raw': raw, 'num': num_s, 'mag': mag, 'unit': unit,
                    'norm': norm, 'low_risk': low_risk, 'sentence': sent[:200],
                    'matches': [], 'status': None, 'reason': ''}
            if exact:
                item['status'] = 'VERIFIED'
                item['matches'] = uniq_src(exact[:6])
                # 草稿带单位但原文匹配项均为无单位数字 → 语境待确认
                if unit and all(not o['unit'] for o in exact):
                    item['reason'] = '原文匹配项为无单位数字，请人工确认语境（指标/对象是否一致）'
            elif same_digits:
                # 数字串相同但 norm 或单位不同 → 转述失真
                if any(abs(o['norm'] - norm) > max(abs(norm), 1e-9) * 0.01
                       for o in same_digits):
                    item['status'] = 'NEAR_MISS'
                    item['reason'] = '量级/小数位与原文不一致'
                elif not any(unit_compatible(unit, o['unit']) for o in same_digits):
                    item['status'] = 'NEAR_MISS'
                    src_units = '、'.join(sorted(set(o['unit'] or '无单位'
                                                    for o in same_digits)))
                    item['reason'] = (f'单位不匹配（草稿「{unit or "无单位"}」'
                                      f'vs 原文「{src_units}」）')
                else:
                    item['status'] = 'VERIFIED'
                    item['matches'] = uniq_src(same_digits[:6])
                if item['status'] == 'NEAR_MISS':
                    item['matches'] = uniq_src(same_digits[:6])
            elif near:
                item['status'] = 'NEAR_MISS'
                item['reason'] = '数字串与原文近似（疑似抄写错误，如 294↔290）'
                item['matches'] = uniq_src(near[:6])
            else:
                # 材料中找不到的数值一律标记，不做任何自动分类——
                # 是否属编造 / 抄写错误 / 已声明的派生值，由执行者逐条判断（见处置指引）。
                # 取消自动分类是为了消除"预筛后即放行"的通道。
                item['status'] = 'NOT_FOUND'
            results.append(item)
            seen.setdefault(digit_key, set()).add(f'{num_s}{mag}{unit}')

    # 草稿内部一致性：同一数字多种写法
    internal = {k: sorted(v) for k, v in seen.items() if len(v) > 1}

    # 生成报告
    order = {'NOT_FOUND': 0, 'NEAR_MISS': 1, 'VERIFIED': 2}
    results.sort(key=lambda r: (order[r['status']], r['low_risk']))
    lines = []
    lines.append('# 数值一致性校验报告')
    lines.append('')
    lines.append(f'- 草稿文件：{md_safe(os.path.abspath(args.draft))}')
    lines.append(f'- 证据库：{md_safe(os.path.abspath(args.evidence))}'
                 f'（{store["stats"]["n_entries"]} 条证据 / {len(mat_nums)} 个原文数值）')
    n_v = sum(1 for r in results if r['status'] == 'VERIFIED')
    n_n = sum(1 for r in results if r['status'] == 'NEAR_MISS')
    n_f = sum(1 for r in results if r['status'] == 'NOT_FOUND')
    lines.append(f'- 草稿数值总数：{len(results)} | ✅ 已验证 {n_v} | '
                 f'⚠️ 近似失真 {n_n} | ❌ 未找到 {n_f}')
    lines.append('')

    for status, icon, title, action in [
        ('NOT_FOUND', '❌', '未在材料中找到（必须逐条处置）',
         '处置：逐条判断属于下列哪一类——\n'
         '  ① **编造值**：删除该句，或改写为不依赖该数值的分析性表述；\n'
         '  ② **抄写错误**：数值与材料某处高度接近者，改回材料原文写法并补标注；\n'
         '  ③ **已声明的派生计算值**：若正文已写明计算过程与源数据来源'
         '（如"由【源A，位置】与【源B，位置】的数据计算所得"），可保留，\n'
         '     并须在审计总结的「NOT_FOUND 处置台账」中写明**可验算的运算式**；\n'
         '     无法给出可复核计算过程的，一律按第 ① 类处理。\n'
         '  **三类均须逐条记录处置结论，不得整段跳过。**'),
        ('NEAR_MISS', '⚠️', '疑似转述失真（数字近似但量级/小数位不同）',
         '处置：逐字回查原文，改回原文精确写法'),
        ('VERIFIED', '✅', '已验证（材料原文存在）', '无需处置，确认语境一致即可'),
    ]:
        group = [r for r in results if r['status'] == status]
        lines.append(f'## {icon} {title}（{len(group)}）')
        lines.append('')
        if not group:
            lines.append('（无）')
        else:
            low = [r for r in group if r['low_risk']]
            high = [r for r in group if not r['low_risk']]
            for r in high:
                lines.append(f"- **{md_safe(r['raw'])}**"
                             + (f"（{md_safe(r['reason'])}）" if r.get('reason') else '')
                             + f" {md_safe(r['sentence'])}")
                for mt in r['matches']:
                    lines.append(f"  - 原文：{md_safe(mt['source'])}，{md_safe(mt['location'])}："
                                 f"{md_safe(mt['raw'])}「{md_safe(mt['sentence'], 60)}…」")
                if not r['matches']:
                    lines.append('  - 原文：无匹配')
            if low:
                lines.append(f'- （另有 {len(low)} 处低风险数字——年份/小整数——'
                             f'已验证存在，不逐一列出）'
                             if status == 'VERIFIED' else
                             f'- ⚠️ 另有 {len(low)} 处低风险数字（年份/小整数）'
                             f'属于本类，见下：')
                if status != 'VERIFIED':
                    for r in low:
                        lines.append(f"- {md_safe(r['raw'])} {md_safe(r['sentence'])}")
        lines.append(f'> {action}')
        lines.append('')

    if internal:
        lines.append('## ⚠️ 草稿内部写法不一致')
        lines.append('')
        for k, v in internal.items():
            lines.append(f'- 数字串 {md_safe(k)} 出现多种写法：{md_safe(" / ".join(v))}')
        lines.append('')

    report = '\n'.join(lines)
    if args.report:
        with open(args.report, 'w', encoding='utf-8') as f:
            f.write(report)
        print(f'[OK] 报告已写入: {os.path.abspath(args.report)}')
    print(f'[OK] 数值校验完成：✅{n_v} ⚠️{n_n} ❌{n_f}'
          f'（共 {len(results)} 个数值）')
    if n_f or n_n:
        print('[!] 存在需处置项，详见报告。')

def edit_distance_1(a, b):
    """判断两个等长数字串是否恰好差 1 个字符"""
    if len(a) != len(b):
        return False
    return sum(1 for x, y in zip(a, b) if x != y) == 1

def uniq_src(occurrences):
    seen, out = set(), []
    for o in occurrences:
        key = (o['source'], o['location'], o['raw'])
        if key not in seen:
            seen.add(key)
            out.append(o)
    return out

if __name__ == '__main__':
    main()
