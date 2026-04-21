#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
测试Markdown转换问题
"""

import sys
import io

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

print("=" * 60)
print("测试 Markdown 转换问题")
print("=" * 60)

test_markdown = """这是一段测试文本。

## 公式测试

行内公式：$E = mc^2$

块级公式：
$$
\\int_{0}^{\\infty} e^{-x^2} dx = \\frac{\\sqrt{\\pi}}{2}
$$

另一个行内公式：$\\sum_{n=1}^{\\infty} \\frac{1}{n^2} = \\frac{\\pi^2}{6}$

## 表格测试

| 列1 | 列2 | 列3 |
|-----|-----|-----|
| A | B | C |
| D | E | F |

## 更多文本

一般认为 $|z|>2$ 或 $|z|>3$ 的点可能是异常值。

无固定上下界：$(-\\infty, +\\infty)$
"""

import markdown

print("\n" + "=" * 60)
print("测试1: 使用 nl2br 扩展")
print("=" * 60)

html1 = markdown.markdown(
    test_markdown,
    extensions=[
        'extra',
        'tables',
        'codehilite',
        'toc',
        'nl2br',
    ]
)

print("HTML输出（前2000字符）:")
print(html1[:2000])

print("\n" + "=" * 60)
print("测试2: 不使用 nl2br 扩展")
print("=" * 60)

html2 = markdown.markdown(
    test_markdown,
    extensions=[
        'extra',
        'tables',
        'codehilite',
        'toc',
    ]
)

print("HTML输出（前2000字符）:")
print(html2[:2000])

print("\n" + "=" * 60)
print("分析问题:")
print("=" * 60)

print("""
问题分析:
1. nl2br 扩展会将所有换行符转换为 <br> 标签
2. 这会导致表格中的换行也变成 <br>，从而产生很多空行
3. 公式中的换行也会变成 <br>，导致公式显示异常

解决方案:
1. 不使用 nl2br 扩展
2. 或者在转换前保护表格和公式，转换后再处理普通文本的换行
""")
