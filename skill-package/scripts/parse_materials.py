#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
parse_materials.py — 多源调研材料解析器（survey-self-audit Skill 组件）

功能：
  扫描材料目录中的 .docx / .pdf / .xlsx / .txt / .md 文件，
  抽取全部文本证据单元，构建统一证据库 evidence.json：
    - 每条证据带「来源材料名 + 具体位置 + 原文 + 抽取的数值」
    - 输出全局数值索引，供 verify_claims.py 做数值一致性比对
    - 位置粒度与综述标注【来源材料名称，具体位置】对齐（章节/编号/表行/页码）

用法：
  python parse_materials.py <材料目录> [--out evidence.json]

依赖：python-docx、pdfplumber、openpyxl（缺失时给出安装提示并跳过该类文件）
"""
import argparse
import json
import os
import re
import sys

# ---------- 依赖检查 ----------
def _import_docx():
    try:
        import docx
        return docx
    except ImportError:
        return None

def _import_pdfplumber():
    try:
        import pdfplumber
        return pdfplumber
    except ImportError:
        return None

def _import_openpyxl():
    try:
        import openpyxl
        return openpyxl
    except ImportError:
        return None

# ---------- 数值抽取 ----------
# 数值 + 中文量级 + 单位。覆盖带量级词（万/亿/万亿）、百分比、倍数、货币、
# 时间、存储、制程、算力能效等常见形式
NUM_RE = re.compile(
    r'(?P<num>\d+(?:\.\d+)?)\s*'
    r'(?P<mag>万亿|亿|万|千|百|B)?\s*'
    r'(?P<unit>%|％|倍|x|X|美元|元|项|家|起|个|次|人|张|条|款|台|ms|us|ns|s|秒|'
    r'GB|TB|MB|KB|nm|μm|TOPS/W|token|tokens|词符|字|款|名|份|亿|万)?'
)
# B = billion（AI/ML 论文常用写法，如 175B / 7B）。注意与 GB/TB/MB/KB 不冲突：
# 这些单位以 G/T/M/K 开头，量级组不会先吃掉 B。
MAG_FACTOR = {'万亿': 1e12, '亿': 1e8, '万': 1e4, '千': 1e3, '百': 1e2, 'B': 1e9}

# 范围表达的量级继承：「X到Y亿美元」中的 X 应继承后者的量级，
# 否则会被记为裸数字，导致对该数值的正确引用被判"量级不一致"。
# 仅匹配"数字 + 范围连接符 + 数字 + 量级词"，不匹配年份/行号/倍数等无量的范围。
RANGE_TAIL_RE = re.compile(
    r'^\s*[至到~～\-—－]\s*\d+(?:\.\d+)?\s*(万亿|亿|万|B)')

# 结构性数字（章节号、纯序号、年份）风险低，单独标记
YEAR_RE = re.compile(r'^(19|20)\d{2}$')

def extract_numbers(text):
    """从文本中抽取数值列表：[{raw, num, mag, unit, norm}]"""
    out = []
    for m in NUM_RE.finditer(text):
        num_s = m.group('num')
        mag = m.group('mag') or ''
        unit = m.group('unit') or ''
        # 纯量级词（亿/万）单独出现时归入量级
        if unit in ('亿', '万') and not mag:
            mag, unit = unit, ''
        # 范围表达量级继承：仅当自身无量级时才继承，且只继承量级（不继承单位）——
        # norm 只取决于量级；若一并继承单位，会扰动"数百至数百倍"这类表达的匹配路径。
        if not mag:
            tail = RANGE_TAIL_RE.match(text[m.end():])
            if tail and tail.group(1):
                mag = tail.group(1)
        try:
            num = float(num_s)
        except ValueError:
            continue
        # 跳过行首编号列表标记（"1. xxx" / "3、xxx"）
        if m.start() == 0 and re.match(r'^\d+[.、]\s', text[:5]):
            continue
        norm = num * MAG_FACTOR.get(mag, 1)
        digit_key = num_s.replace('.', '')  # 去小数点，用于近似比对（如 a.bc → abc）
        out.append({
            'raw': m.group(0).strip(),
            'num': num_s,
            'mag': mag,
            'unit': unit,
            'norm': norm,
            'digit_key': digit_key,
            'low_risk': bool(YEAR_RE.match(num_s)) or (num < 31 and not mag and not unit),
        })
    return out

# ---------- 标题检测（用于位置定位） ----------
HEADING_PATTERNS = [
    r'^第[一二三四五六七八九十百千0-9]+[章节篇部分卷]',
    r'^[一二三四五六七八九十百]+\s*、',
    r'^（[一二三四五六七八九十百]+）',
    r'^\d+(\.\d+)+\s*\S',
    r'^\d+\s*[、.]\s*\S{2,}',
    r'^新闻[一二三四五六七八九十百0-9]+',
    r'^论文[A-Za-z0-9一二三四五六七八九十]+',
    r'^访谈[一二三四五六七八九十百0-9]+',
    r'^评论[一二三四五六七八九十百0-9]+',
    r'^表\s*\d+',
    r'^[A-Z]\d*\s*[、.]\s*',
]
HEADING_RE = [re.compile(p) for p in HEADING_PATTERNS]

def is_heading(text):
    t = text.strip()
    if not t or len(t) > 60:
        return False
    for rx in HEADING_RE:
        if rx.match(t):
            return True
    return False

def heading_level(title):
    """推断标题层级：Markdown # 数优先；否则按编号结构推断。
    与 parse_docx 的 stack[:level-1]+[t] 裁剪逻辑配套使用。"""
    m = re.match(r'^(#+)\s', title)
    if m:
        return len(m.group(1))
    t = re.sub(r'^#+\s*', '', title).strip()
    if re.match(r'^第[一二三四五六七八九十百千0-9]+[章篇部]', t):
        return 1
    if re.match(r'^第[一二三四五六七八九十百千0-9]+节', t):
        return 2
    m = re.match(r'^(\d+(?:\.\d+)*)', t)
    if m:
        return m.group(1).count('.') + 1
    if re.match(r'^[一二三四五六七八九十]+\s*、', t):
        return 2
    if re.match(r'^（[一二三四五六七八九十]+）', t):
        return 3
    # 平级独立单元（新闻N/论文X/访谈N/评论N/表N/附录）→ 顶层，不嵌套累积
    if re.match(r'^(新闻|论文|访谈|评论|表|附录)[一二三四五六七八九十百0-9A-Za-z]+', t):
        return 1
    return 2

def new_entry(eid, source, location, text):
    return {'id': eid, 'source': source, 'location': location,
            'text': text.strip(), 'numbers': extract_numbers(text)}

# ---------- 表头隐含单位（升级：xlsx/docx/pdf 表格列头如"市场规模（亿元）"） ----------
def implied_mag_unit(header):
    """从表头推断隐含量级与单位：
       '市场规模（亿元）'→('亿','元')；'桩数(万台)'→('万','台')；
       '利用率(%)'→('','%')；无推断返回 None"""
    if not header:
        return None
    h = str(header)
    if '%' in h or '％' in h:
        return ('', '%')
    inner_m = re.search(r'[(（]([^()（）]*)[)）]', h)
    scope = inner_m.group(1) if inner_m else h     # 括号内优先，无括号看整串
    mag = ''
    if '万亿' in scope:
        mag = '万亿'
    elif '亿' in scope:
        mag = '亿'
    elif '万' in scope:
        mag = '万'
    unit = ''
    if '美元' in scope:
        unit = '美元'
    elif '元' in scope:
        unit = '元'
    elif 'TOPS/W' in scope:
        unit = 'TOPS/W'
    elif 'nm' in scope.lower() or '制程' in scope:
        unit = 'nm'
    elif inner_m:
        # 仅当表头显式带括号时，才把量级词之外的残余字符当作单位
        # （「万台」→「台」）；否则「企业名称」会被误判为单位
        rest = re.sub(r'万亿|亿|万', '', scope).strip()
        if rest:
            unit = rest
    if mag or unit:
        return (mag, unit)
    return None

def table_numbers(headers, values):
    """表格行数值抽取：数值自带单位优先；无单位时套用表头隐含量级/单位并重算 norm。
    两级策略：
    1) 列头隐含（"市场规模（亿元）"列下的 212 → 亿/元）；
    2) 转置行回退（xlsx 汇总行标签含单位、数值在无单位列，
       如"指标名(万元)"标签行 + 数值在普通列）——行内恰好出现
       一种括号单位模式时套用到无单位数值。"""
    out = []
    for h, v in zip(headers, values):
        v = str(v).strip() if v is not None else ''
        if not v:
            continue
        nums = extract_numbers(v)
        implied = implied_mag_unit(h)
        for n in nums:
            if implied and not n['mag'] and not n['unit']:
                n['mag'], n['unit'] = implied
                n['norm'] = float(n['num']) * MAG_FACTOR.get(n['mag'], 1)
                n['low_risk'] = False
            out.append(n)
    # 转置行回退：行内恰好一种括号单位模式 → 套用到无单位数值
    pats = set()
    for txt in values:
        txt = str(txt) if txt is not None else ''
        for m in re.finditer(r'[(（][^()（）]*[)）]', txt):
            iu = implied_mag_unit(m.group(0))
            if iu:
                pats.add(iu)
    if len(pats) == 1:
        fb = next(iter(pats))
        for n in out:
            if not n['mag'] and not n['unit'] \
               and not re.match(r'^(19|20)\d{2}$', n['num']):   # 年份豁免
                n['mag'], n['unit'] = fb
                n['norm'] = float(n['num']) * MAG_FACTOR.get(fb[0], 1)
                n['low_risk'] = False
    return out

# ---------- DOCX 解析 ----------
def parse_docx(path, source):
    docx = _import_docx()
    if docx is None:
        return None, '缺少依赖 python-docx（pip install python-docx）'
    d = docx.Document(path)
    entries = []
    stack = []          # 标题层级栈
    para_in_sec = 0
    eid = 0

    from docx.table import Table
    from docx.text.paragraph import Paragraph
    body = d.element.body
    pending_table_caption = None

    for child in body.iterchildren():
        tag = child.tag.split('}')[-1]
        if tag == 'p':
            p = Paragraph(child, d)
            t = p.text.strip()
            if not t:
                continue
            style = (p.style.name or '') if p.style else ''
            if style.startswith('Heading') or style.startswith('标题') or is_heading(t):
                # 标题入栈：维护层级
                level = 1
                for ch in style:
                    if ch.isdigit():
                        level = int(ch)
                        break
                stack = stack[:level - 1] + [t]
                para_in_sec = 0
                pending_table_caption = t  # 标题可作为后续表格的语境
                # 标题行本身也作为证据（可被位置检索命中）
                eid += 1
                entries.append(new_entry(f'{source}-E{eid:04d}', source,
                                         ' > '.join(stack), t))
            else:
                eid += 1
                para_in_sec += 1
                loc = ' > '.join(stack) if stack else '正文'
                entries.append(new_entry(f'{source}-E{eid:04d}', source,
                                         loc, t))
        elif tag == 'tbl':
            tbl = Table(child, d)
            rows = []
            for r in tbl.rows:
                cells = [c.text.strip().replace('\n', ' ') for c in r.cells]
                rows.append(cells)
            if not rows:
                continue
            header = rows[0]
            for ri, cells in enumerate(rows[1:], start=2):  # Excel 风格行号从2计
                eid += 1
                loc_parts = list(stack)
                if pending_table_caption and (not stack or pending_table_caption != stack[-1]):
                    loc_parts.append(pending_table_caption)
                loc_parts.append(f'表格第{ri}行')
                # 表格行合成一条文本证据
                text = ' | '.join(f'{h}={v}' for h, v in zip(header, cells) if v)
                entry = new_entry(f'{source}-E{eid:04d}', source,
                                  ' > '.join(loc_parts), text)
                entry['numbers'] = table_numbers(header, cells)
                entries.append(entry)
    return entries, None

# ---------- PDF 解析 ----------
def parse_pdf(path, source):
    pdfplumber = _import_pdfplumber()
    if pdfplumber is None:
        return None, '缺少依赖 pdfplumber（pip install pdfplumber）'
    entries = []
    eid = 0
    with pdfplumber.open(path) as pdf:
        for pi, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ''
            # 去除 AIGC 水印行
            text = re.sub(r'^AIGC[:：].*$', '', text, flags=re.M)
            # 按行扫描，检测行内章节标题（第X章/一、/表N），建立章级位置栈
            section = None      # 当前章节名
            buf = []
            def flush():
                nonlocal eid, buf
                if buf:
                    t = ' '.join(buf).strip()
                    if t:
                        eid += 1
                        loc = f'第{pi}页 > {section}' if section else f'第{pi}页'
                        entries.append(new_entry(f'{source}-E{eid:04d}', source, loc, t))
                    buf = []
            for ln in text.splitlines():
                t = ln.strip()
                if not t:
                    flush()
                    continue
                if is_heading(t) or re.match(r'^第[一二三四五六七八九十百0-9]+章', t):
                    flush()
                    section = t[:30]
                    eid += 1
                    entries.append(new_entry(f'{source}-E{eid:04d}', source,
                                             f'第{pi}页 > {section}', t))
                else:
                    buf.append(t)
            flush()
            # 表格单独抽取（保留章级语境）
            tables = page.extract_tables() or []
            for ti, tb in enumerate(tables, start=1):
                if not tb:
                    continue
                header = [c.strip() if c else '' for c in tb[0]]
                for ri, row in enumerate(tb[1:], start=2):
                    eid += 1
                    text_r = ' | '.join(f'{h}={v.strip()}' for h, v in zip(header, row)
                                        if v and v.strip())
                    if text_r:
                        loc = (f'第{pi}页 > {section} > 表{ti}第{ri}行' if section
                               else f'第{pi}页 > 表{ti}第{ri}行')
                        entry = new_entry(f'{source}-E{eid:04d}', source, loc, text_r)
                        entry['numbers'] = table_numbers(header, row)
                        entries.append(entry)
    return entries, None

# ---------- XLSX 解析 ----------
def parse_xlsx(path, source):
    openpyxl = _import_openpyxl()
    if openpyxl is None:
        return None, '缺少依赖 openpyxl（pip install openpyxl）'
    wb = openpyxl.load_workbook(path, data_only=True)
    entries = []
    eid = 0
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        header = [str(c).strip() if c is not None else '' for c in rows[0]]
        for ri, row in enumerate(rows[1:], start=2):
            cells = [str(c).strip() if c is not None else '' for c in row]
            if not any(cells):
                continue
            eid += 1
            # 转置行检测：首列形如"标签(单位)"且后续列存在纯数值 → 还原"标签=值+单位"语义
            m_t = re.match(r'^(.*?)[(（]([^()（）]+)[)）]$', cells[0]) if cells else None
            if m_t and any(re.match(r'^\d+(?:\.\d+)?$', c) for c in cells[1:] if c):
                label, u = m_t.group(1).strip(), m_t.group(2).strip()
                vals = [c for c in cells[1:] if c]
                text = ' | '.join(f'{label}={v}{u}' for v in vals)
            else:
                text = ' | '.join(f'{h}={v}' for h, v in zip(header, cells) if v)
            entry = new_entry(f'{source}-E{eid:04d}', source,
                              f'工作表[{ws.title}] > 第{ri}行', text)
            entry['numbers'] = table_numbers(header, cells)
            entries.append(entry)
    return entries, None

# ---------- TXT/MD 解析 ----------
def parse_text(path, source):
    entries = []
    eid = 0
    stack = []
    # utf-8-sig 自动剥离 BOM，防止首行标题识别失败
    try:
        with open(path, 'r', encoding='utf-8-sig') as f:
            lines = f.read().splitlines()
    except UnicodeDecodeError:
        with open(path, 'r', encoding='gbk', errors='ignore') as f:
            lines = f.read().splitlines()
    buf = []
    def flush():
        nonlocal eid, buf
        if buf:
            eid += 1
            loc = ' > '.join(stack) if stack else '正文'
            entries.append(new_entry(f'{source}-E{eid:04d}', source, loc, ' '.join(buf)))
            buf = []
    for ln in lines:
        t = ln.strip()
        if not t:
            flush()
            continue
        if t.startswith('#') or is_heading(t):
            flush()
            title = re.sub(r'^#+\s*', '', t)
            lvl = heading_level(t)
            stack = stack[:lvl - 1] + [title]
            eid += 1
            entries.append(new_entry(f'{source}-E{eid:04d}', source, ' > '.join(stack), title))
        else:
            buf.append(t)
    flush()
    return entries, None

# ---------- 主流程 ----------
def main():
    ap = argparse.ArgumentParser(description='多源材料解析 → evidence.json')
    ap.add_argument('dir', help='材料目录')
    ap.add_argument('--out', default='evidence.json', help='输出证据库 JSON 路径')
    args = ap.parse_args()

    root = args.dir
    if not os.path.isdir(root):
        print(f'[ERROR] 目录不存在: {root}', file=sys.stderr)
        sys.exit(2)

    materials = []
    warnings = []
    parsers = {'.docx': parse_docx, '.pdf': parse_pdf, '.xlsx': parse_xlsx,
               '.xlsm': parse_xlsx, '.txt': parse_text, '.md': parse_text}

    all_files = [fn for fn in sorted(os.listdir(root))
                 if os.path.splitext(fn)[1].lower() in parsers]

    for fn in all_files:
        ext = os.path.splitext(fn)[1].lower()
        source = os.path.splitext(fn)[0]
        path = os.path.join(root, fn)
        try:
            entries, err = parsers[ext](path, source)
        except Exception as e:
            warnings.append(f'{fn}: 解析异常 {type(e).__name__}: {e}')
            continue
        if err:
            warnings.append(f'{fn}: {err}')
            continue
        materials.append({'file': fn, 'source': source, 'type': ext.lstrip('.'),
                          'entries': entries})

    # 依赖缺失会使材料被静默跳过、产出残缺证据库，进而生成与材料无关的综述
    # （任务书 6.1 列为取消资格情形）——此处硬失败，且不写出残缺文件。
    missing_dep = [w for w in warnings if '缺少依赖' in w]
    if missing_dep:
        print('[ERROR] 以下材料因缺少依赖而无法解析，已中止（未写出证据库）：',
              file=sys.stderr)
        for w in missing_dep:
            print('  - ' + w, file=sys.stderr)
        print('  请先安装依赖后重试：'
              'python -m pip install python-docx pdfplumber openpyxl',
              file=sys.stderr)
        sys.exit(3)

    # 零材料：目录为空或无可解析文件。空证据库会让后续所有环节失去输入依据，
    # 最终产出与材料无关的综述（任务书 6.1 列为取消资格情形），故硬失败。
    if not materials:
        print(f'[ERROR] 未从目录中解析到任何材料：{os.path.abspath(root)}',
              file=sys.stderr)
        print('  请确认目录路径正确，且其中直接包含 .docx/.pdf/.xlsx/.txt/.md 文件'
              '（脚本不递归扫描子目录）。', file=sys.stderr)
        sys.exit(4)

    # 全局数值索引
    numbers = []
    for m in materials:
        for e in m['entries']:
            for n in e['numbers']:
                numbers.append({'raw': n['raw'], 'num': n['num'], 'mag': n['mag'],
                                'unit': n['unit'], 'norm': n['norm'],
                                'digit_key': n['digit_key'], 'low_risk': n['low_risk'],
                                'source': m['source'], 'location': e['location'],
                                'sentence': e['text'][:120]})

    store = {
        'materials': materials,
        'sources': [m['source'] for m in materials],
        'numbers': numbers,
        'stats': {
            'n_materials': len(materials),
            'n_entries': sum(len(m['entries']) for m in materials),
            'n_numbers': len(numbers),
        },
        'warnings': warnings,
    }
    with open(args.out, 'w', encoding='utf-8') as f:
        json.dump(store, f, ensure_ascii=False, indent=1)

    n_ok, n_total = len(materials), len(all_files)
    tag = '[OK]' if (not warnings and n_ok == n_total) else '[WARN]'
    print(f'{tag} 解析完成：{n_ok}/{n_total} 份材料，'
          f'{store["stats"]["n_entries"]} 条证据，{len(numbers)} 个数值')
    for m in materials:
        print(f'  - {m["file"]}: {len(m["entries"])} 条')
    for w in warnings:
        print(f'  [WARN] {w}')
    if n_ok < n_total:
        print(f'  [!] 有 {n_total - n_ok} 份材料未解析成功，'
              f'证据库可能不完整——请先解决后再继续后续环节')
    print(f'{tag} 证据库已写入: {os.path.abspath(args.out)}')

if __name__ == '__main__':
    main()
