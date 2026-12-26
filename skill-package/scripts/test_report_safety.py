# -*- coding: utf-8 -*-
"""报告安全测试：HTML 标签 / 图片 / 链接 / 管道符 / 换行。

运行：
    python -B -X utf8 test_report_safety.py

测试分两层：
1. 单元测试 md_safe / safe_href / md_link 的转义与协议策略；
2. 集成测试：构造含恶意载荷的草稿与证据库，调用两个报告脚本，
   断言生成的 Markdown 报告里没有可执行的标签、链接、图片或未转义管道符。
"""

import json
import os
import subprocess
import sys
import tempfile

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from report_safe import md_safe, safe_href, md_link

FAIL = []


def check(name, cond, detail=''):
    if cond:
        print('  [PASS]', name)
    else:
        print('  [FAIL]', name, detail)
        FAIL.append(name)


def unit_tests():
    print('\n== 单元测试 ==')
    out = md_safe('<img src=x onerror=alert(1)>')
    check('HTML 标签转义', '&lt;img' in out and '&gt;' in out and '<img' not in out)
    check('尖括号与引号', md_safe('<b>"x"</b>') == '&lt;b&gt;&quot;x&quot;&lt;/b&gt;')
    check('管道符转义', md_safe('A|B|C') == 'A\\|B\\|C')
    check('换行折叠', md_safe('第一行\n第二行\r\n第三行') == '第一行 第二行 第三行')
    check('制表符折叠', md_safe('a\tb') == 'a b')
    check('反引号转义', md_safe('`code`') == '\\`code\\`')
    check('星号/下划线转义', md_safe('*a* _b_') == '\\*a\\* \\_b\\_')
    check('图片语法失效', '![' not in md_safe('![x](y.png)'))
    check('链接语法失效', '](' not in md_safe('[x](http://e.example)'))
    check('危险协议失效', 'javascript:' not in md_safe('javascript:alert(1)').lower())
    check('裸 URL 不自动成链', '://' not in md_safe('https://e.example/a'))
    check('反斜杠加倍', md_safe(r'a\b') == r'a\\b')

    check('safe_href 允许 https', safe_href('https://e.example/a') == 'https://e.example/a')
    check('safe_href 允许 http', safe_href('http://e.example') == 'http://e.example')
    check('safe_href 拒绝 javascript', safe_href('javascript:alert(1)') == '')
    check('safe_href 拒绝 data', safe_href('data:text/html,x') == '')
    check('safe_href 拒绝 file', safe_href('file:///etc/passwd') == '')
    check('safe_href 拒绝相对路径', safe_href('/a/b') == '')
    check('safe_href 拒绝无主机', safe_href('https://') == '')

    check('md_link 正常链接', md_link('文档', 'https://e.example') ==
          '[文档](https://e.example)')
    check('md_link 危险链接退化', md_link('x', 'javascript:alert(1)') == 'x')


def make_fixture(tmp):
    evil_source = '源<img src=x>甲|乙'
    evil_loc = '第一段|位置\n第二行'
    evil_text = ('原文 42% <script>alert(1)</script> '
                 '![x](javascript:alert(1)) [y](https://evil.example)\n'
                 '第二段 A|B')
    evidence = {
        'materials': [{
            'file': evil_source + '.txt', 'source': evil_source, 'type': 'txt',
            'entries': [{
                'id': 'EVIL-E0001', 'source': evil_source,
                'location': evil_loc, 'text': evil_text, 'numbers': [],
            }],
        }],
        'sources': [evil_source],
        'numbers': [{
            'raw': '42%', 'num': '42', 'mag': '', 'unit': '%', 'norm': 42.0,
            'digit_key': '42', 'low_risk': False,
            'source': evil_source, 'location': evil_loc, 'sentence': evil_text,
        }],
        'stats': {'n_materials': 1, 'n_entries': 1, 'n_numbers': 1},
    }
    ev = os.path.join(tmp, 'evidence.json')
    with open(ev, 'w', encoding='utf-8') as f:
        json.dump(evidence, f, ensure_ascii=False)

    draft_v = os.path.join(tmp, 'draft_verify.md')
    with open(draft_v, 'w', encoding='utf-8') as f:
        f.write('# 测试\n\n42%【' + evil_source + '，第一段|位置 第二行】\n')

    draft_a = os.path.join(tmp, 'draft_annot.md')
    with open(draft_a, 'w', encoding='utf-8') as f:
        f.write('# 测试\n\n'
                '这是一句包含 42% 的事实句 ![x](javascript:alert(1))，没有标注。\n\n'
                '管道测试 A|B 占 43%，没有标注。\n\n'
                '另有一句 7%【不存在<script>源，位置|x】。\n')
    return ev, draft_v, draft_a


def run_report(script, draft, ev, out):
    r = subprocess.run(
        [sys.executable, '-B', '-X', 'utf8', os.path.join(HERE, script),
         draft, '--evidence', ev, '--report', out],
        capture_output=True, text=True, encoding='utf-8', errors='replace')
    if r.returncode != 0:
        raise RuntimeError('%s 退出码 %s\n%s\n%s' %
                           (script, r.returncode, r.stdout, r.stderr))
    with open(out, encoding='utf-8') as f:
        return f.read()


def assert_clean(name, report, expect_newline=False, pipe_token='A\\|B'):
    low = report.lower()
    check(name + ' 无 <script>', '<script' not in low)
    check(name + ' 无 <img>', '<img' not in low)
    check(name + ' 无图片语法', '![' not in report)
    check(name + ' 无 Markdown 链接', '](' not in report)
    check(name + ' 无 javascript: 协议', 'javascript:' not in low)
    check(name + ' 无 data: 协议', 'data:' not in low)
    check(name + ' 无 http(s):// 裸链接', 'http://' not in low and 'https://' not in low)
    check(name + ' 管道符已转义', pipe_token in report)
    if expect_newline:
        check(name + ' 换行已折叠', '第一段\\|位置 第二行' in report)
    check(name + ' HTML 已实体化', '&lt;script&gt;' in report)


def integration_tests():
    print('\n== 集成测试 ==')
    with tempfile.TemporaryDirectory() as tmp:
        ev, draft_v, draft_a = make_fixture(tmp)
        rep_v = run_report('verify_claims.py', draft_v, ev,
                           os.path.join(tmp, 'numeric-report.md'))
        assert_clean('数值报告', rep_v, expect_newline=True,
                     pipe_token='第一段\\|位置')
        rep_a = run_report('check_annotations.py', draft_a, ev,
                           os.path.join(tmp, 'annotation-report.md'))
        assert_clean('标注报告', rep_a)


if __name__ == '__main__':
    unit_tests()
    integration_tests()
    print('\n== 结果 ==')
    if FAIL:
        print('失败 %d 项：' % len(FAIL))
        for x in FAIL:
            print('  -', x)
        sys.exit(1)
    print('全部通过')
