#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
内容处理器
处理剪贴板内容的解析、转换和格式化
"""

import re
import logging
from bs4 import BeautifulSoup
import markdown
from pygments import highlight
from pygments.lexers import get_lexer_by_name, get_all_lexers
from pygments.formatters import HtmlFormatter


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
        
        # 正则表达式模式
        self._init_patterns()
        
    def _init_patterns(self):
        """初始化正则表达式模式"""
        # 行内公式: $...$
        self.inline_math_pattern = re.compile(r'(?<!\$)\$([^$\n]+?)\$(?!\$)')
        
        # 块级公式: $$...$$
        self.block_math_pattern = re.compile(r'\$\$([\s\S]+?)\$\$')
        
        # 代码块: ```language ... ```
        self.code_block_pattern = re.compile(r'```([\w+]*)\n([\s\S]*?)```')
        
        # 行内代码: `...`
        self.inline_code_pattern = re.compile(r'`([^`]+?)`')
        
        # 表格: Markdown表格
        self.table_pattern = re.compile(
            r'^\|(.+)\|\n\|([-: ]+)\|\n((?:\|.+\|\n?)+)',
            re.MULTILINE
        )
        
        # 标题
        self.heading_pattern = re.compile(r'^(#{1,6})\s+(.+)$', re.MULTILINE)
        
        # 粗体
        self.bold_pattern = re.compile(r'\*\*([^*]+?)\*\*')
        
        # 斜体
        self.italic_pattern = re.compile(r'(?<!\*)\*([^*]+?)\*(?!\*)')
        
        # 列表
        self.ordered_list_pattern = re.compile(r'^(\d+)\.\s+(.+)$', re.MULTILINE)
        self.unordered_list_pattern = re.compile(r'^[-*+]\s+(.+)$', re.MULTILINE)
        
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
            # 检查是否是简单的HTML包装的Markdown
            # 很多AI工具会输出HTML格式的Markdown渲染结果
            
            # 检查是否有明显的HTML结构
            if '<html' in html_content.lower() or '<body' in html_content.lower():
                # 检查是否包含代码块、表格等复杂结构
                if '<pre' in html_content or '<code' in html_content or '<table' in html_content:
                    return 'html'
                    
        # 检查是否有Markdown特征
        if 'text' in clipboard_data and clipboard_data['text']:
            text = clipboard_data['text']
            
            # 检查Markdown特征
            markdown_features = [
                (self.code_block_pattern, 'code block'),
                (self.table_pattern, 'table'),
                (self.block_math_pattern, 'block math'),
                (self.heading_pattern, 'heading'),
            ]
            
            for pattern, name in markdown_features:
                if pattern.search(text):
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
            'rtf': None,
            'elements': []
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
        elements = []
        
        # 处理块级元素
        
        # 1. 处理块级公式
        text, block_math_elements = self._extract_block_math(text)
        elements.extend(block_math_elements)
        
        # 2. 处理代码块
        text, code_elements = self._extract_code_blocks(text)
        elements.extend(code_elements)
        
        # 3. 处理表格
        text, table_elements = self._extract_tables(text)
        elements.extend(table_elements)
        
        # 4. 处理行内元素
        # 处理剩余的文本，转换为HTML
        html_content = self._convert_markdown_to_html(text, window_type)
        
        # 5. 处理行内公式
        html_content = self._process_inline_math(html_content)
        
        # 6. 处理行内代码
        html_content = self._process_inline_code(html_content)
        
        return {
            'text': text,
            'html': html_content,
            'rtf': None,
            'elements': elements
        }
        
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
        
        # 解析HTML
        soup = BeautifulSoup(html, 'html.parser')
        
        # 处理特殊元素
        elements = []
        
        # 1. 处理代码块 (<pre><code>)
        code_blocks = soup.find_all('pre')
        for code_block in code_blocks:
            code_text = code_block.get_text()
            language = 'text'
            
            # 尝试检测语言
            code_elem = code_block.find('code')
            if code_elem:
                # 检查class属性，如 'language-python'
                classes = code_elem.get('class', [])
                for cls in classes:
                    if cls.startswith('language-'):
                        language = cls[len('language-'):]
                        break
                        
            # 高亮代码
            highlighted_html = self._highlight_code(code_text, language)
            
            # 替换原始代码块
            new_tag = soup.new_tag('div')
            new_tag['class'] = 'code-block'
            new_tag.append(BeautifulSoup(highlighted_html, 'html.parser'))
            
            code_block.replace_with(new_tag)
            
            # 记录元素
            elements.append({
                'type': 'code',
                'language': language,
                'content': code_text
            })
            
        # 2. 处理表格
        tables = soup.find_all('table')
        for table in tables:
            # 提取表格数据
            table_data = self._parse_html_table(table)
            
            elements.append({
                'type': 'table',
                'content': table_data
            })
            
        # 3. 处理公式
        # 检查是否有MathML或LaTeX
        math_elements = soup.find_all(['math', 'span', 'div'], 
                                       class_=re.compile(r'math|equation|formula'))
        
        for math_elem in math_elements:
            # 提取公式内容
            math_content = math_elem.get_text()
            
            elements.append({
                'type': 'formula',
                'content': math_content,
                'inline': 'inline' in str(math_elem.get('class', ''))
            })
            
        # 转换为字符串
        processed_html = str(soup)
        
        return {
            'text': text,
            'html': processed_html,
            'rtf': None,
            'elements': elements
        }
        
    def _extract_block_math(self, text):
        """
        提取块级公式
        
        Args:
            text: 原始文本
            
        Returns:
            (处理后的文本, 公式元素列表)
        """
        elements = []
        matches = list(self.block_math_pattern.finditer(text))
        
        # 从后往前替换，避免索引问题
        for match in reversed(matches):
            math_content = match.group(1).strip()
            placeholder = f"[BLOCK_MATH_{len(elements)}]"
            
            # 记录元素
            elements.append({
                'type': 'formula',
                'content': math_content,
                'inline': False
            })
            
            # 替换为占位符
            text = text[:match.start()] + placeholder + text[match.end():]
            
        # 反转列表，保持顺序
        elements.reverse()
        
        return text, elements
        
    def _extract_code_blocks(self, text):
        """
        提取代码块
        
        Args:
            text: 原始文本
            
        Returns:
            (处理后的文本, 代码元素列表)
        """
        elements = []
        matches = list(self.code_block_pattern.finditer(text))
        
        for match in reversed(matches):
            language = match.group(1).strip() or 'text'
            code_content = match.group(2)
            placeholder = f"[CODE_BLOCK_{len(elements)}]"
            
            # 高亮代码
            highlighted_html = self._highlight_code(code_content, language)
            
            elements.append({
                'type': 'code',
                'language': language,
                'content': code_content,
                'html': highlighted_html
            })
            
            text = text[:match.start()] + placeholder + text[match.end():]
            
        elements.reverse()
        
        return text, elements
        
    def _extract_tables(self, text):
        """
        提取表格
        
        Args:
            text: 原始文本
            
        Returns:
            (处理后的文本, 表格元素列表)
        """
        elements = []
        matches = list(self.table_pattern.finditer(text))
        
        for match in reversed(matches):
            header_row = match.group(1).strip()
            separator_row = match.group(2).strip()
            body_rows = match.group(3).strip()
            
            # 解析表格
            table_data = self._parse_markdown_table(header_row, separator_row, body_rows)
            
            placeholder = f"[TABLE_{len(elements)}]"
            
            elements.append({
                'type': 'table',
                'content': table_data
            })
            
            text = text[:match.start()] + placeholder + text[match.end():]
            
        elements.reverse()
        
        return text, elements
        
    def _convert_markdown_to_html(self, text, window_type):
        """
        将Markdown转换为HTML
        
        Args:
            text: Markdown文本
            window_type: 窗口类型
            
        Returns:
            HTML字符串
        """
        # 使用markdown库进行基本转换
        html = markdown.markdown(
            text,
            extensions=['extra', 'tables', 'codehilite', 'toc']
        )
        
        # 根据窗口类型进行特殊处理
        if window_type in ['word', 'wps']:
            # Word需要特殊的HTML格式
            html = self._format_for_word(html)
        elif window_type == 'excel':
            # Excel需要特殊处理
            html = self._format_for_excel(html)
            
        return html
        
    def _process_inline_math(self, html):
        """
        处理行内公式
        
        Args:
            html: HTML内容
            
        Returns:
            处理后的HTML
        """
        def replace_math(match):
            math_content = match.group(1).strip()
            # 这里可以转换为MathML或其他Office兼容格式
            # 暂时保留LaTeX格式，后续由Office集成模块处理
            return f'<span class="math-inline">{math_content}</span>'
            
        return self.inline_math_pattern.sub(replace_math, html)
        
    def _process_inline_code(self, html):
        """
        处理行内代码
        
        Args:
            html: HTML内容
            
        Returns:
            处理后的HTML
        """
        def replace_code(match):
            code_content = match.group(1)
            # 简单的行内代码样式
            return f'<code style="font-family: Consolas, Monaco, monospace; background-color: #f5f5f5; padding: 2px 4px; border-radius: 3px;">{code_content}</code>'
            
        return self.inline_code_pattern.sub(replace_code, html)
        
    def _highlight_code(self, code, language):
        """
        高亮代码
        
        Args:
            code: 代码内容
            language: 编程语言
            
        Returns:
            高亮后的HTML
        """
        try:
            lexer = get_lexer_by_name(language, stripall=True)
        except:
            # 如果语言不识别，使用默认的文本lexer
            lexer = get_lexer_by_name('text', stripall=True)
            
        # 创建HTML格式化器，使用适合Office的样式
        formatter = HtmlFormatter(
            style='default',
            noclasses=True,  # 使用内联样式，适合Word
            prestyles='font-family: Consolas, Monaco, monospace; font-size: 10pt; line-height: 1.4;'
        )
        
        highlighted = highlight(code, lexer, formatter)
        
        return highlighted
        
    def _parse_markdown_table(self, header_row, separator_row, body_rows):
        """
        解析Markdown表格
        
        Args:
            header_row: 表头行
            separator_row: 分隔符行
            body_rows: 表体行
            
        Returns:
            表格数据字典
        """
        # 解析表头
        headers = [cell.strip() for cell in header_row.split('|') if cell.strip()]
        
        # 解析对齐方式
        separators = [cell.strip() for cell in separator_row.split('|') if cell.strip()]
        alignments = []
        for sep in separators:
            if sep.startswith(':') and sep.endswith(':'):
                alignments.append('center')
            elif sep.endswith(':'):
                alignments.append('right')
            else:
                alignments.append('left')
                
        # 解析表体
        rows = []
        for line in body_rows.strip().split('\n'):
            if line.strip():
                cells = [cell.strip() for cell in line.split('|') if cell.strip()]
                rows.append(cells)
                
        return {
            'headers': headers,
            'alignments': alignments,
            'rows': rows
        }
        
    def _parse_html_table(self, table_tag):
        """
        解析HTML表格
        
        Args:
            table_tag: BeautifulSoup的table标签
            
        Returns:
            表格数据字典
        """
        headers = []
        rows = []
        
        # 解析thead
        thead = table_tag.find('thead')
        if thead:
            header_rows = thead.find_all('tr')
            for tr in header_rows:
                ths = tr.find_all(['th', 'td'])
                headers = [th.get_text().strip() for th in ths]
                
        # 解析tbody
        tbody = table_tag.find('tbody')
        if tbody:
            body_rows = tbody.find_all('tr')
            for tr in body_rows:
                tds = tr.find_all('td')
                row = [td.get_text().strip() for td in tds]
                rows.append(row)
        else:
            # 如果没有tbody，直接解析所有tr
            all_trs = table_tag.find_all('tr')
            for i, tr in enumerate(all_trs):
                tds = tr.find_all(['td', 'th'])
                row = [td.get_text().strip() for td in tds]
                if i == 0 and not headers:
                    headers = row
                else:
                    rows.append(row)
                    
        return {
            'headers': headers,
            'alignments': ['left'] * len(headers),
            'rows': rows
        }
        
    def _format_for_word(self, html):
        """
        为Word格式化HTML
        
        Args:
            html: 原始HTML
            
        Returns:
            格式化后的HTML
        """
        # Word对HTML的支持有一些特殊要求
        # 这里添加一些Word友好的样式
        
        # 包装在body中
        formatted = f"""<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8">
<style>
body {{
    font-family: 'Microsoft YaHei', 'SimSun', Arial, sans-serif;
    font-size: 11pt;
    line-height: 1.5;
}}
p {{
    margin: 0 0 10pt 0;
}}
h1, h2, h3, h4, h5, h6 {{
    margin: 12pt 0 6pt 0;
    font-weight: bold;
}}
h1 {{ font-size: 16pt; }}
h2 {{ font-size: 14pt; }}
h3 {{ font-size: 12pt; }}
code {{
    font-family: Consolas, Monaco, monospace;
    background-color: #f5f5f5;
    padding: 2px 4px;
    border-radius: 3px;
}}
pre {{
    font-family: Consolas, Monaco, monospace;
    background-color: #fafafa;
    border: 1px solid #e0e0e0;
    padding: 10px;
    margin: 10px 0;
    overflow-x: auto;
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
}}
th {{
    background-color: #f0f0f0;
    font-weight: bold;
}}
</style>
</head>
<body>
{html}
</body>
</html>"""
        
        return formatted
        
    def _format_for_excel(self, html):
        """
        为Excel格式化HTML
        
        Args:
            html: 原始HTML
            
        Returns:
            格式化后的HTML
        """
        # Excel对HTML的支持不同
        # 保持简单，避免复杂的CSS
        
        formatted = f"""<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8">
</head>
<body>
{html}
</body>
</html>"""
        
        return formatted
