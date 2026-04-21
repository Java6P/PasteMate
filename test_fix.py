#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
测试修复后的内容处理器
"""

import sys
import io

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

print("=" * 60)
print("测试修复后的内容处理器")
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

## 代码块测试

```python
def hello():
    print("Hello, World!")
    # 这是注释
    return True
```
"""

print("\n测试 Markdown 内容:")
print("-" * 60)
print(test_markdown[:500] + "..." if len(test_markdown) > 500 else test_markdown)

print("\n" + "=" * 60)
print("测试1: 公式转换器")
print("=" * 60)

from formula_converter import FormulaConverter

fc = FormulaConverter()

print("\n测试行内公式转换:")
test_inline = "$E = mc^2$"
result_inline = fc.convert_text_with_formulas(test_inline)
print(f"输入: {test_inline}")
print(f"输出: {result_inline[:200]}...")

print("\n测试块级公式转换:")
test_block = "$$\\int_{0}^{\\infty} e^{-x^2} dx = \\frac{\\sqrt{\\pi}}{2}$$"
result_block = fc.convert_text_with_formulas(test_block)
print(f"输入: {test_block}")
print(f"输出: {result_block[:300]}...")

print("\n" + "=" * 60)
print("测试2: 内容处理器")
print("=" * 60)

class MockConfig:
    def get(self, key, default=None):
        return {'settings': {'convert_formulas': True}}.get(key, default)

from content_processor import ContentProcessor

cp = ContentProcessor(MockConfig())

print("\n测试 Markdown 转换:")
clipboard_data = {'text': test_markdown, 'html': None}

result = cp.process(clipboard_data, 'word', plain_text_mode=False)

print(f"\n转换结果类型: text={bool(result['text'])}, html={bool(result['html'])}, needs_html_paste={result['needs_html_paste']}")

print("\nHTML 输出（前1000字符）:")
html_snippet = result['html'][:1000] if result['html'] else "None"
print(html_snippet)

print("\n" + "=" * 60)
print("检查关键元素:")
print("=" * 60)

if result['html']:
    html = result['html']
    
    table_count = html.count('<table')
    print(f"表格数量: {table_count}")
    
    math_count = html.count('<math')
    print(f"公式数量: {math_count}")
    
    code_count = html.count('<pre')
    print(f"代码块数量: {code_count}")
    
    br_count = html.count('<br')
    print(f"<br> 标签数量: {br_count}")
    
    print("\n" + "=" * 60)
    print("表格 HTML 片段:")
    print("=" * 60)
    import re
    table_match = re.search(r'<table[^>]*>[\s\S]*?</table>', html)
    if table_match:
        print(table_match.group(0)[:500])
    else:
        print("未找到表格")

print("\n" + "=" * 60)
print("测试完成!")
print("=" * 60)
print("\n关键修复点:")
print("1. 移除了 nl2br 扩展 - 这是导致表格和公式空行的根本原因")
print("2. 修复了公式转换器中的空白字符处理")
print("3. 移除了公式中的 <br/> 标签")
print("4. 简化了处理流程")
