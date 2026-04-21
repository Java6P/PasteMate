#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
内容处理器 - 简化版
处理剪贴板内容的解析、转换和格式化
采用更简单可靠的方法：直接转换为HTML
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
        
        # 纯文本模式：直接返回纯文本
        if plain_text_mode:
            return self._process_plain_text(clipboard_data)
            
        # 检测内容类型
        content_type = self._detect_content_type(clipboard_data)
        logging.info(f"Detected content type: {content_type}")
        
        # 根据内容类型进行处理
        if content_type == 'html':
            return self._process_html(clipboard_data, window_type)
        elif content_type == 'markdown':
            return self._process_markdown(clipboard_data, window_type)
        else:
            # 默认处理纯文本
            return self._process_plain_text(clipboard_data)
            
    def _detect_content_type(self, clipboard_data):
        """
        检测内容类型
        
        Args:
            clipboard_data: 剪贴板数据
            
        Returns:
            'html', 'markdown', 或 'text'
        """
        # 检查是否有HTML格式
        if 'html' in clipboard_data and clipboard_data['html']:
            html_content = clipboard_data['html']
            # 检查是否有明显的HTML结构
            if '<pre' in html_content or '<code' in html_content or '<table' in html_content:
                return 'html'
                
        # 检查是否有Markdown特征
        if 'text' in clipboard_data and clipboard_data['text']:
            text = clipboard_data['text']
            
            # 检查Markdown特征
            markdown_patterns = [
                (r'```[\w+]*\n', 'code block'),
                (r'^\|.+\|\n\|[-: ]+\|', 'table'),
                (r'\$\$[\s\S]+?\$\$', 'block math'),
                (r'^#{1,6}\s+', 'heading'),
            ]
            
            for pattern, name in markdown_patterns:
                if re.search(pattern, text, re.MULTILINE):
                    return 'markdown'
                    
        # 默认返回text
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
        
        # 清理多余的空行
        text = re.sub(r'\n{3,}', '\n\n', text)
        
        # 清理行尾空格
        text = re.sub(r' +\n', '\n', text)
        
        return {
            'text': text,
            'html': None,
            'needs_html_paste': False
        }
        
    def _process_markdown(self, clipboard_data, window_type):
        """
        处理Markdown内容
        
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
                'extra',           # 额外功能
                'tables',          # 表格支持
                'codehilite',      # 代码高亮
                'toc',             # 目录
                'nl2br',           # 换行转<br>
            ]
        )
        
        if convert_formulas:
            html = self._restore_mathml_in_html(html)
        
        if window_type in ['word', 'wps']:
            html = self._format_html_for_word(html)
        else:  # excel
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
            placeholder = f'__CODE_BLOCK_{len(protected_blocks)}__'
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
            placeholder = f'__CODE_BLOCK_{i}__'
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
        soup = BeautifulSoup(html, 'html.parser')
        
        for math_elem in soup.find_all('math'):
            pass
        
        return str(soup)
        
    def _process_html(self, clipboard_data, window_type):
        """
        处理HTML内容
        
        Args:
            clipboard_data: 剪贴板数据
            window_type: 窗口类型
            
        Returns:
            处理后的内容字典
        """
        html = clipboard_data.get('html', '')
        text = clipboard_data.get('text', '')
        
        # 简单清理HTML
        soup = BeautifulSoup(html, 'html.parser')
        
        # 处理代码块
        for pre in soup.find_all('pre'):
            code_text = pre.get_text()
            
            # 尝试检测语言
            language = 'text'
            code_elem = pre.find('code')
            if code_elem:
                classes = code_elem.get('class', [])
                for cls in classes:
                    if cls.startswith('language-'):
                        language = cls[len('language-'):]
                        break
                        
            # 重新高亮代码
            highlighted = self._highlight_code(code_text, language)
            
            # 替换
            new_pre = BeautifulSoup(highlighted, 'html.parser')
            pre.replace_with(new_pre)
            
        # 转换回字符串
        processed_html = str(soup)
        
        # 格式化
        if window_type in ['word', 'wps']:
            processed_html = self._format_html_for_word(processed_html)
        else:
            processed_html = self._format_html_for_excel(processed_html)
            
        return {
            'text': text,
            'html': processed_html,
            'needs_html_paste': True
        }
        
    def _highlight_code_blocks(self, text):
        """
        高亮Markdown中的代码块
        
        Args:
            text: Markdown文本
            
        Returns:
            处理后的文本（代码块替换为HTML）
        """
        # 代码块模式
        pattern = re.compile(r'```([\w+]*)\n([\s\S]*?)```')
        
        def replace_code_block(match):
            language = match.group(1).strip() or 'text'
            code_content = match.group(2)
            
            # 高亮代码
            highlighted = self._highlight_code(code_content, language)
            
            # 返回HTML（包装在特殊标记中，markdown转换时会保留）
            return f'\n<div class="code-block-wrapper">\n{highlighted}\n</div>\n'
            
        return pattern.sub(replace_code_block, text)
        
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
            # 如果语言不识别，使用默认的文本lexer
            from pygments.lexers import TextLexer
            lexer = TextLexer()
            
        # 创建HTML格式化器，使用内联样式（适合Word）
        formatter = HtmlFormatter(
            style='default',
            noclasses=True,  # 使用内联样式
            linenos=False,   # 不显示行号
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
        # Word友好的HTML格式
        # 使用内联样式，确保Word能正确识别
        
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
/* Word特定样式 */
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

/* 表格样式 */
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

/* 行内代码 */
code {{
    font-family: Consolas, Monaco, "Courier New", monospace;
    background-color: #f5f5f5;
    padding: 2px 4px;
    border-radius: 3px;
    font-size: 95%;
}}

/* 引用样式 */
blockquote {{
    border-left: 4px solid #ddd;
    margin: 10px 0;
    padding: 5px 10px;
    color: #666;
}}

/* 公式样式 */
.math {{
    font-family: 'Cambria Math', serif;
}}

/* 链接样式 */
a {{
    color: #0066cc;
    text-decoration: underline;
}}

/* 分隔线 */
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
        # Excel对HTML的支持更简单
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
