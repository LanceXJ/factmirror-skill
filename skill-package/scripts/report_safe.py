# -*- coding: utf-8 -*-
"""报告文本安全处理。

报告是 Markdown 文件，会被下游渲染器（网页、编辑器、Hub 预览）解析。
草稿句子、证据来源、位置、原文都属于**不可信动态文本**，直接拼进报告会让
材料里的 HTML 标签、Markdown 图片/链接、表格管道符、换行等变成可执行或
非预期的结构。本模块提供唯一入口：

    md_safe(text)   写入报告前必须调用
    safe_href(url)  只允许 http/https 绝对地址
    md_link(label, url)  需要保留链接时使用；不合规协议退化为纯文本

安全策略：
1. 换行、制表、其它控制字符 → 空格（一条记录只占一行，不破坏列表/表格/标题）；
2. HTML 特殊字符 → 实体（阻断 <script>/<img> 等标签）；
3. Markdown 控制字符 → 反斜杠转义（阻断图片、链接、表格、标题、强调）；
4. 危险协议 javascript:/data:/vbscript:/file: 的冒号 → 全角「：」；
5. `://` → `：//`，避免下游自动把裸 URL 变成链接；
6. 报告**不生成任何活动链接**；如确需链接，只能经 md_link()，且协议限
   http/https、目标必须带主机名。
"""

import html
import re
from urllib.parse import urlsplit

# 反斜杠必须最先加倍；其余为 Markdown 行内/块级控制字符
_MD_ESCAPE = '`*_[]()!#|~'
_DANGEROUS_SCHEME = re.compile(r'(?i)\b(javascript|data|vbscript|file)\s*:')
_ALLOWED_SCHEMES = ('http', 'https')


def md_safe(value, max_len=None):
    """把任意动态文本转成可安全嵌入 Markdown 的单行文本。"""
    if value is None:
        return ''
    s = str(value)
    if max_len is not None:
        s = s[:max_len]

    # 1) 换行/制表/控制字符 → 空格，并折叠连续空格
    s = ''.join(' ' if (ch in '\r\n\t' or ord(ch) < 32 or ord(ch) == 127) else ch
                for ch in s)
    s = re.sub(r' {2,}', ' ', s)

    # 2) 危险协议与裸 URL 的协议分隔符
    s = _DANGEROUS_SCHEME.sub(lambda m: m.group(1) + '：', s)
    s = s.replace('://', '：//')

    # 3) HTML 特殊字符 → 实体
    s = html.escape(s, quote=True)

    # 4) Markdown 控制字符 → 反斜杠转义（反斜杠自身先加倍）
    s = s.replace('\\', '\\\\')
    for ch in _MD_ESCAPE:
        s = s.replace(ch, '\\' + ch)
    return s


def safe_href(url):
    """只允许 http/https 且带主机名的绝对 URL；其余返回空串。"""
    try:
        p = urlsplit(str(url))
    except ValueError:
        return ''
    if p.scheme.lower() not in _ALLOWED_SCHEMES or not p.netloc:
        return ''
    return str(url)


def md_link(label, url):
    """生成安全的 Markdown 链接；协议不合规时退化为转义后的纯文本。"""
    href = safe_href(url)
    label = md_safe(label)
    if not href:
        return label
    href = (href.replace('\\', '\\\\')
                .replace('(', '%28').replace(')', '%29')
                .replace(' ', '%20').replace('"', '%22')
                .replace('<', '%3C').replace('>', '%3E'))
    return '[%s](%s)' % (label, href)
