#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
内容处理器 - 修复版
解决以下问题：
1. 公式重复出现
2. 公式有很多换行
3. 表格有很多空行
"""

import re
import logging
from bs4 import BeautifulSoup
import markdown
from pygments import highlight
from pygments.lexers import get_lexer_by_name
from pygments.formatters import HtmlFormatter

from formula_converter import FormulaConverter


class ContentProcessor:
    """内容处理器类"""
    
    def __init__(self, config):
        """
        初始化内容处理器
        
        Args:
            config: 配置管理器实例
        """
        self.config = config
        self.settings = config.get('settings', {})
        self.formula_converter = FormulaConverter()
        
    def process(self, clipboard_data, window_type, plain_text_mode=False):
        """
        处理剪贴板内容
        
        Args:
            clipboard_data: 剪贴板数据字典
            window_type: 窗口类型 ('word', 'wps', 'excel')
            plain_text_mode: 是否纯文本模式
            
        Returns:
            处理后的内容字典
        """
        logging.info(f"Processing content for {window_type}, plain_text_mode={plain_text_mode}")
        
        if plain_text_mode:
            return self._process_plain_text(clipboard_data)
            
        content_type = self._detect_content_type(clipboard_data)
        logging.info(f"Detected content type: {content_type}")
        
        if content_type == 'html':
            return self._process_html(clipboard_data, window_type)
        elif content_type == 'markdown':
            return self._process_markdown(clipboard_data, window_type)
        else:
            return self._process_plain_text(clipboard_data)
            
    def _detect_content_type(self, clipboard_data):
        """
        检测内容类型
        
        Args:
            clipboard_data: 剪贴板数据
            
        Returns:
            'html', 'markdown', 或 'text'
        """
        if 'html' in clipboard_data and clipboard_data['html']:
            html_content = clipboard_data['html']
            if '<pre' in html_content or '<code' in html_content or '<table' in html_content:
                return 'html'
                
        if 'text' in clipboard_data and clipboard_data['text']:
            text = clipboard_data['text']
            
            markdown_patterns = [
                (r'```[\w+]*\n', 'code block'),
                (r'^\|.+\|\n\|[-: ]+\|', 'table'),
                (r'\$\$[\s\S]+?\$\$', 'block math'),
                (r'^#{1,6}\s+', 'heading'),
            ]
            
            for pattern, name in markdown_patterns:
                if re.search(pattern, text, re.MULTILINE):
                    return 'markdown'
                    
        return 'text'
        
    def _process_plain_text(self, clipboard_data):
        """
        处理纯文本模式
        
        Args:
            clipboard_data: 剪贴板数据
            
        Returns:
            处理后的内容字典
        """
        text = clipboard_data.get('text', '')
        
        text = re.sub(r'\n{3,}', '\n\n', text)
        text = re.sub(r' +\n', '\n', text)
        
        return {
            'text': text,
            'html': None,
            'needs_html_paste': False
        }
        
    def _process_markdown(self, clipboard_data, window_type):
        """
        处理Markdown内容
        修复了 nl2br 导致的表格和公式问题
        
        处理流程：
        1. 保护代码块 - 防止公式转换时破坏代码块中的 $
        2. 转换公式 - 将 LaTeX 转换为 MathML
        3. 恢复代码块 - 公式转换完成
        4. 转换 Markdown - 使用 tables 扩展（不使用 nl2br）
        5. 恢复 MathML - 确保 MathML 不被转义
        6. 格式化输出
        
        Args:
            clipboard_data: 剪贴板数据
            window_type: 窗口类型
            
        Returns:
            处理后的内容字典
        """
        text = clipboard_data.get('text', '')
        original_text = text
        
        convert_formulas = self.settings.get('convert_formulas', True)
        
        protected_code_blocks = []
        
        text = self._protect_code_blocks(text, protected_code_blocks)
        
        if convert_formulas:
            logging.info("Converting LaTeX formulas to MathML")
            text = self.formula_converter.convert_text_with_formulas(text)
            logging.info("Formula conversion completed")
        
        text = self._restore_code_blocks(text, protected_code_blocks)
        
        text = self._highlight_code_blocks_in_text(text)
        
        html = markdown.markdown(
            text,
            extensions=[
                'extra',
                'tables',
                'codehilite',
                'toc',
            ]
        )
        
        if convert_formulas:
            html = self._restore_mathml_in_html(html)
        
        if window_type in ['word', 'wps']:
            html = self._format_html_for_word(html)
        else:
            html = self._format_html_for_excel(html)
            
        return {
            'text': original_text,
            'html': html,
            'needs_html_paste': True
        }
    
    def _protect_code_blocks(self, text, protected_blocks):
        """
        保护代码块，避免公式处理时破坏代码块中的内容
        
        Args:
            text: 原始文本
            protected_blocks: 用于存储保护的代码块的列表
            
        Returns:
            替换后的文本
        """
        pattern = re.compile(r'```([\w+]*)\n([\s\S]*?)```')
        
        def replace_code_block(match):
            language = match.group(1)
            code_content = match.group(2)
            placeholder = f'__PROTECTED_CODE_{len(protected_blocks)}__'
            protected_blocks.append({
                'language': language,
                'content': code_content,
                'original': match.group(0)
            })
            return placeholder
        
        return pattern.sub(replace_code_block, text)
    
    def _restore_code_blocks(self, text, protected_blocks):
        """
        恢复被保护的代码块
        
        Args:
            text: 处理后的文本
            protected_blocks: 保护的代码块列表
            
        Returns:
            恢复后的文本
        """
        for i, block in enumerate(protected_blocks):
            placeholder = f'__PROTECTED_CODE_{i}__'
            text = text.replace(placeholder, block['original'])
        return text
    
    def _highlight_code_blocks_in_text(self, text):
        """
        高亮文本中的代码块
        
        Args:
            text: Markdown文本
            
        Returns:
            处理后的文本
        """
        pattern = re.compile(r'```([\w+]*)\n([\s\S]*?)```')
        
        def replace_code_block(match):
            language = match.group(1).strip() or 'text'
            code_content = match.group(2)
            
            highlighted = self._highlight_code(code_content, language)
            
            return f'\n<div class="code-block-wrapper">\n{highlighted}\n</div>\n'
        
        return pattern.sub(replace_code_block, text)
    
    def _restore_mathml_in_html(self, html):
        """
        恢复HTML中的MathML标记，确保它们不被转义
        
        Args:
            html: HTML内容
            
        Returns:
            处理后的HTML
        """
        math_placeholders = []
        
        def replace_math(match):
            placeholder = f'__MATH_PLACEHOLDER_{len(math_placeholders)}__'
            math_placeholders.append(match.group(0))
            return placeholder
        
        html = re.sub(r'<math[^>]*>[\s\S]*?</math>', replace_math, html)
        
        soup = BeautifulSoup(html, 'html.parser')
        html = str(soup)
        
        for i, math_content in enumerate(math_placeholders):
            placeholder = f'__MATH_PLACEHOLDER_{i}__'
            html = html.replace(placeholder, math_content)
        
        return html
        
    def _process_html(self, clipboard_data, window_type):
        """
        处理HTML内容
        修复公式重复出现的问题
        
        Args:
            clipboard_data: 剪贴板数据
            window_type: 窗口类型
            
        Returns:
            处理后的内容字典
        """
        html = clipboard_data.get('html', '')
        text = clipboard_data.get('text', '')
        
        soup = BeautifulSoup(html, 'html.parser')
        
        for pre in soup.find_all('pre'):
            code_text = pre.get_text()
            
            language = 'text'
            code_elem = pre.find('code')
            if code_elem:
                classes = code_elem.get('class', [])
                for cls in classes:
                    if cls.startswith('language-'):
                        language = cls[len('language-'):]
                        break
                        
            highlighted = self._highlight_code(code_text, language)
            
            new_pre = BeautifulSoup(highlighted, 'html.parser')
            pre.replace_with(new_pre)
            
        processed_html = str(soup)
        
        if window_type in ['word', 'wps']:
            processed_html = self._format_html_for_word(processed_html)
        else:
            processed_html = self._format_html_for_excel(processed_html)
            
        return {
            'text': text,
            'html': processed_html,
            'needs_html_paste': True
        }
        
    def _highlight_code(self, code, language):
        """
        高亮代码
        
        Args:
            code: 代码内容
            language: 编程语言
            
        Returns:
            高亮后的HTML（使用内联样式）
        """
        try:
            lexer = get_lexer_by_name(language, stripall=True)
        except:
            from pygments.lexers import TextLexer
            lexer = TextLexer()
            
        formatter = HtmlFormatter(
            style='default',
            noclasses=True,
            linenos=False,
            prestyles='font-family: Consolas, Monaco, "Courier New", monospace; font-size: 10pt; line-height: 1.4; background-color: #fafafa; border: 1px solid #e0e0e0; padding: 10px; margin: 10px 0; white-space: pre-wrap; word-wrap: break-word;'
        )
        
        highlighted = highlight(code, lexer, formatter)
        
        return highlighted
        
    def _format_html_for_word(self, html_content):
        """
        为Word格式化HTML
        
        Args:
            html_content: HTML内容
            
        Returns:
            格式化后的HTML
        """
        formatted = f'''<!DOCTYPE html>
<html xmlns:o="urn:schemas-microsoft-com:office:office"
      xmlns:w="urn:schemas-microsoft-com:office:word"
      xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8">
<!--[if gte mso 9]>
<xml>
<w:WordDocument>
<w:View>Print</w:View>
<w:Zoom>100</w:Zoom>
<w:DoNotOptimizeForBrowser/>
</w:WordDocument>
</xml>
<![endif]-->
<style>
body {{
    font-family: 'Microsoft YaHei', 'SimSun', Arial, sans-serif;
    font-size: 11pt;
    line-height: 1.5;
    margin: 0;
    padding: 0;
}}

p {{
    margin: 0 0 10pt 0;
    padding: 0;
}}

h1, h2, h3, h4, h5, h6 {{
    margin: 12pt 0 6pt 0;
    padding: 0;
    font-weight: bold;
    page-break-after: avoid;
}}

h1 {{ font-size: 16pt; }}
h2 {{ font-size: 14pt; }}
h3 {{ font-size: 12pt; }}

ul, ol {{
    margin: 5pt 0 5pt 20pt;
    padding: 0;
}}

li {{
    margin: 3pt 0;
    padding: 0;
}}

table {{
    border-collapse: collapse;
    width: 100%;
    margin: 10px 0;
}}

table, th, td {{
    border: 1px solid #ccc;
}}

th, td {{
    padding: 8px;
    text-align: left;
    vertical-align: top;
}}

th {{
    background-color: #f0f0f0;
    font-weight: bold;
}}

code {{
    font-family: Consolas, Monaco, "Courier New", monospace;
    background-color: #f5f5f5;
    padding: 2px 4px;
    border-radius: 3px;
    font-size: 95%;
}}

blockquote {{
    border-left: 4px solid #ddd;
    margin: 10px 0;
    padding: 5px 10px;
    color: #666;
}}

.math {{
    font-family: 'Cambria Math', serif;
}}

a {{
    color: #0066cc;
    text-decoration: underline;
}}

hr {{
    border: none;
    border-top: 1px solid #ccc;
    margin: 15px 0;
}}
</style>
</head>
<body>
{html_content}
</body>
</html>'''
        
        return formatted
        
    def _format_html_for_excel(self, html_content):
        """
        为Excel格式化HTML
        
        Args:
            html_content: HTML内容
            
        Returns:
            格式化后的HTML
        """
        formatted = f'''<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8">
<style>
body {{
    font-family: 'Microsoft YaHei', Arial, sans-serif;
    font-size: 11pt;
}}
table {{
    border-collapse: collapse;
}}
table, th, td {{
    border: 1px solid #ccc;
}}
th, td {{
    padding: 4px;
}}
</style>
</head>
<body>
{html_content}
</body>
</html>'''
        
        return formatted
