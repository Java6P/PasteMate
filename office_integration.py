#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Office集成模块 - 简化版
使用剪贴板 + 模拟粘贴的方式，更加稳定可靠
"""

import win32gui
import win32con
import win32clipboard
import logging
import time
import re
from io import StringIO


class OfficeIntegration:
    """Office集成类 - 简化版"""
    
    def __init__(self):
        """初始化Office集成"""
        pass
        
    def paste_to_office(self, processed_content, window_type):
        """
        将处理后的内容粘贴到Office应用
        
        策略：
        1. 处理内容，生成适合目标应用的格式
        2. 将内容放到剪贴板
        3. 发送 Ctrl+V 粘贴
        
        Args:
            processed_content: 处理后的内容字典
            window_type: 窗口类型 ('word', 'wps', 'excel')
            
        Returns:
            是否成功
        """
        try:
            logging.info(f"Pasting to {window_type}")
            
            # 1. 准备粘贴数据
            paste_data = self._prepare_paste_data(processed_content, window_type)
            
            if paste_data is None:
                logging.error("Failed to prepare paste data")
                return False
                
            # 2. 设置剪贴板
            success = self._set_clipboard_data(paste_data)
            
            if not success:
                logging.error("Failed to set clipboard data")
                return False
                
            # 3. 发送粘贴命令
            time.sleep(0.05)
            self._send_paste_keystroke()
            
            logging.info("Paste operation completed")
            return True
            
        except Exception as e:
            logging.error(f"Error pasting to Office: {e}")
            import traceback
            traceback.print_exc()
            return False
            
    def _prepare_paste_data(self, processed_content, window_type):
        """
        准备粘贴数据
        
        Args:
            processed_content: 处理后的内容
            window_type: 窗口类型
            
        Returns:
            粘贴数据字典
        """
        try:
            text = processed_content.get('text', '')
            html = processed_content.get('html')
            elements = processed_content.get('elements', [])
            
            # 如果有特殊元素，需要特殊处理
            if elements:
                return self._prepare_data_with_elements(text, elements, window_type)
            
            # 没有特殊元素，准备普通HTML
            paste_data = {
                'text': text
            }
            
            if html:
                # 格式化HTML以适应目标应用
                if window_type in ['word', 'wps']:
                    formatted_html = self._format_html_for_word(html)
                else:  # excel
                    formatted_html = self._format_html_for_excel(html)
                    
                paste_data['html'] = formatted_html
                
            return paste_data
            
        except Exception as e:
            logging.error(f"Error preparing paste data: {e}")
            return {'text': text}
            
    def _prepare_data_with_elements(self, text, elements, window_type):
        """
        准备包含特殊元素（表格、公式、代码块）的数据
        
        策略：
        - 对于Word/WPS：尝试生成包含所有元素的HTML
        - 对于Excel：特殊处理表格
        
        Args:
            text: 原始文本
            elements: 特殊元素列表
            window_type: 窗口类型
            
        Returns:
            粘贴数据字典
        """
        try:
            # 处理占位符，生成完整的HTML
            processed_html = self._build_html_with_elements(text, elements, window_type)
            
            return {
                'text': text,
                'html': processed_html
            }
            
        except Exception as e:
            logging.error(f"Error preparing data with elements: {e}")
            return {'text': text}
            
    def _build_html_with_elements(self, text, elements, window_type):
        """
        构建包含特殊元素的HTML
        
        Args:
            text: 文本（包含占位符）
            elements: 元素列表
            window_type: 窗口类型
            
        Returns:
            HTML字符串
        """
        try:
            # 首先处理剩余的Markdown
            import markdown
            from pygments import highlight
            from pygments.lexers import get_lexer_by_name
            from pygments.formatters import HtmlFormatter
            
            # 替换占位符
            html_content = text
            
            for i, element in enumerate(elements):
                placeholder = None
                replacement = None
                
                if element['type'] == 'formula':
                    placeholder = f"[BLOCK_MATH_{i}]"
                    # 公式转换为Word兼容的格式
                    # Word 2019+ 支持粘贴LaTeX公式
                    latex = element['content']
                    # 使用HTML包装公式
                    replacement = self._format_formula_html(latex, element.get('inline', False))
                    
                elif element['type'] == 'code':
                    placeholder = f"[CODE_BLOCK_{i}]"
                    # 代码块HTML（已有高亮）
                    if 'html' in element:
                        replacement = element['html']
                    else:
                        # 重新生成高亮HTML
                        code = element['content']
                        language = element.get('language', 'text')
                        replacement = self._highlight_code_to_html(code, language)
                        
                elif element['type'] == 'table':
                    placeholder = f"[TABLE_{i}]"
                    # 表格HTML
                    table_data = element['content']
                    replacement = self._format_table_html(table_data)
                    
                if placeholder and replacement:
                    html_content = html_content.replace(placeholder, replacement)
                    
            # 将剩余的Markdown转换为HTML
            html_content = markdown.markdown(
                html_content,
                extensions=['extra', 'tables', 'codehilite']
            )
            
            # 包装为完整HTML
            if window_type in ['word', 'wps']:
                return self._format_html_for_word(html_content)
            else:
                return self._format_html_for_excel(html_content)
                
        except Exception as e:
            logging.error(f"Error building HTML with elements: {e}")
            return text
            
    def _format_formula_html(self, latex_content, is_inline):
        """
        格式化公式HTML
        
        Args:
            latex_content: LaTeX内容
            is_inline: 是否行内公式
            
        Returns:
            HTML字符串
        """
        try:
            # Word 2019+ 和 Office 365 支持直接粘贴LaTeX
            # 我们使用特殊的HTML格式来标记公式
            
            if is_inline:
                # 行内公式
                return f'<span class="math" style="font-family: Cambria Math, serif;">${latex_content}$</span>'
            else:
                # 块级公式
                return f'''<div style="text-align: center; margin: 10px 0; padding: 5px;">
    <span style="font-family: Cambria Math, serif; font-size: 12pt;">$${latex_content}$$</span>
</div>'''
                
        except Exception as e:
            logging.error(f"Error formatting formula HTML: {e}")
            return f"${latex_content}$"
            
    def _highlight_code_to_html(self, code, language):
        """
        将代码高亮为HTML
        
        Args:
            code: 代码内容
            language: 编程语言
            
        Returns:
            HTML字符串
        """
        try:
            from pygments import highlight
            from pygments.lexers import get_lexer_by_name
            from pygments.formatters import HtmlFormatter
            
            try:
                lexer = get_lexer_by_name(language, stripall=True)
            except:
                from pygments.lexers import TextLexer
                lexer = TextLexer()
                
            formatter = HtmlFormatter(
                style='default',
                noclasses=True,
                prestyles='font-family: Consolas, Monaco, monospace; font-size: 10pt; line-height: 1.4; background-color: #fafafa; border: 1px solid #e0e0e0; padding: 10px; margin: 10px 0;'
            )
            
            return highlight(code, lexer, formatter)
            
        except Exception as e:
            logging.error(f"Error highlighting code: {e}")
            return f'<pre style="font-family: Consolas, monospace;"><code>{code}</code></pre>'
            
    def _format_table_html(self, table_data):
        """
        格式化表格HTML
        
        Args:
            table_data: 表格数据字典
            
        Returns:
            HTML字符串
        """
        try:
            headers = table_data.get('headers', [])
            rows = table_data.get('rows', [])
            alignments = table_data.get('alignments', [])
            
            if not headers:
                return ''
                
            # 构建HTML表格
            html_parts = ['<table style="border-collapse: collapse; width: 100%; margin: 10px 0;">']
            
            # 表头
            html_parts.append('<thead><tr>')
            for i, header in enumerate(headers):
                align = self._get_alignment_style(alignments[i] if i < len(alignments) else 'left')
                html_parts.append(f'<th style="border: 1px solid #ccc; padding: 8px; {align} background-color: #f0f0f0; font-weight: bold;">{header}</th>')
            html_parts.append('</tr></thead>')
            
            # 表体
            html_parts.append('<tbody>')
            for row in rows:
                html_parts.append('<tr>')
                for i, cell in enumerate(row):
                    align = self._get_alignment_style(alignments[i] if i < len(alignments) else 'left')
                    html_parts.append(f'<td style="border: 1px solid #ccc; padding: 8px; {align}">{cell}</td>')
                html_parts.append('</tr>')
            html_parts.append('</tbody>')
            
            html_parts.append('</table>')
            
            return ''.join(html_parts)
            
        except Exception as e:
            logging.error(f"Error formatting table HTML: {e}")
            return ''
            
    def _get_alignment_style(self, alignment):
        """
        获取对齐样式
        
        Args:
            alignment: 对齐方式 ('left', 'center', 'right')
            
        Returns:
            CSS样式字符串
        """
        if alignment == 'center':
            return 'text-align: center;'
        elif alignment == 'right':
            return 'text-align: right;'
        else:
            return 'text-align: left;'
            
    def _format_html_for_word(self, html_content):
        """
        为Word格式化HTML
        
        Args:
            html_content: HTML内容
            
        Returns:
            格式化后的HTML
        """
        # Word友好的HTML格式
        formatted = f'''<!DOCTYPE html>
<html>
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
ul, ol {{
    margin: 5pt 0 5pt 20pt;
    padding: 0;
}}
li {{
    margin: 3pt 0;
}}
code {{
    font-family: Consolas, Monaco, monospace;
    background-color: #f5f5f5;
    padding: 2px 4px;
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
</head>
<body>
{html_content}
</body>
</html>'''
        
        return formatted
        
    def _set_clipboard_data(self, paste_data):
        """
        设置剪贴板数据
        
        Args:
            paste_data: 粘贴数据字典
            
        Returns:
            是否成功
        """
        try:
            # 打开剪贴板
            win32clipboard.OpenClipboard(0)
            
            # 清空剪贴板
            win32clipboard.EmptyClipboard()
            
            # 设置Unicode文本（必须有）
            text = paste_data.get('text', '')
            if text:
                win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
                
            # 设置HTML（如果有）
            html = paste_data.get('html')
            if html:
                try:
                    # 注册HTML格式
                    cf_html = win32clipboard.RegisterClipboardFormat("HTML Format")
                    
                    # 构建Windows剪贴板HTML格式
                    html_clipboard = self._build_windows_html_clipboard(html)
                    
                    # 设置HTML格式
                    win32clipboard.SetClipboardData(cf_html, html_clipboard)
                    
                except Exception as e:
                    logging.error(f"Error setting HTML to clipboard: {e}")
                    
            # 关闭剪贴板
            win32clipboard.CloseClipboard()
            
            logging.info("Clipboard data set successfully")
            return True
            
        except Exception as e:
            logging.error(f"Error setting clipboard: {e}")
            try:
                win32clipboard.CloseClipboard()
            except:
                pass
            return False
            
    def _build_windows_html_clipboard(self, html_content):
        """
        构建Windows剪贴板HTML格式
        
        Windows剪贴板HTML格式说明：
        https://docs.microsoft.com/en-us/windows/win32/dataxchg/html-clipboard-format
        
        格式：
        Version:1.0
        StartHTML:0000000105
        EndHTML:0000000134
        StartFragment:0000000105
        EndFragment:0000000134
        <html>...
        
        Args:
            html_content: HTML内容
            
        Returns:
            Windows剪贴板格式的HTML字节
        """
        try:
            # 构建带有必要标记的HTML
            # 添加片段标记
            fragment_start = "<!--StartFragment-->"
            fragment_end = "<!--EndFragment-->"
            
            # 确保HTML中有body标签
            if '<body' not in html_content.lower():
                html_content = f'<html><body>{fragment_start}{html_content}{fragment_end}</body></html>'
            else:
                # 插入片段标记到body中
                import re
                # 查找<body>标签位置
                body_match = re.search(r'<body[^>]*>', html_content, re.IGNORECASE)
                if body_match:
                    body_end = body_match.end()
                    html_content = html_content[:body_end] + fragment_start + html_content[body_end:]
                    
                # 查找</body>标签位置
                body_close_match = re.search(r'</body>', html_content, re.IGNORECASE)
                if body_close_match:
                    body_close_start = body_close_match.start()
                    html_content = html_content[:body_close_start] + fragment_end + html_content[body_close_start:]
                    
            # 构建头部
            # 我们需要计算偏移量，所以先构建完整内容
            # 使用占位符，稍后替换
            
            # 简化版本：不使用精确的偏移量（许多应用程序可以接受）
            # 但为了兼容性，我们应该计算正确的偏移量
            
            # 构建完整的HTML内容
            full_content = html_content.encode('utf-8')
            
            # 构建Windows剪贴板格式
            # 格式：
            # Version:1.0\r\n
            # StartHTML:XXXXXXXX\r\n
            # EndHTML:XXXXXXXX\r\n
            # StartFragment:XXXXXXXX\r\n
            # EndFragment:XXXXXXXX\r\n
            # <html>...
            
            # 首先，确定各个位置
            # 这是一个简化的方法
            
            # 找到片段标记
            full_str = full_content.decode('utf-8', errors='ignore')
            
            start_frag_idx = full_str.find(fragment_start)
            end_frag_idx = full_str.find(fragment_end)
            
            # 计算头部大小
            # 我们使用固定格式的头部，其中占位符为99999999
            header_template = """Version:1.0
StartHTML:0000000000
EndHTML:0000000000
StartFragment:0000000000
EndFragment:0000000000
"""
            
            # 计算头部长度（注意换行符）
            # 在Windows中，换行符是\r\n，但在字符串中可能是\n
            # 为了准确，我们需要计算实际的字节数
            
            # 先计算模板的长度
            header_len = len(header_template.encode('utf-8'))
            
            # 计算实际偏移量
            start_html = header_len
            end_html = header_len + len(full_content)
            
            # 计算片段偏移（相对于整个内容）
            if start_frag_idx != -1:
                start_fragment = header_len + start_frag_idx + len(fragment_start)
            else:
                start_fragment = header_len
                
            if end_frag_idx != -1:
                end_fragment = header_len + end_frag_idx
            else:
                end_fragment = end_html
                
            # 格式化数字为9位，补零
            def format_num(n):
                return f"{n:010d}"
                
            # 构建最终头部
            header = f"""Version:1.0
StartHTML:{format_num(start_html)}
EndHTML:{format_num(end_html)}
StartFragment:{format_num(start_fragment)}
EndFragment:{format_num(end_fragment)}
"""
            
            # 组合头部和内容
            result = (header + full_str).encode('utf-8')
            
            return result
            
        except Exception as e:
            logging.error(f"Error building Windows HTML clipboard: {e}")
            # 备用：返回原始HTML
            return html_content.encode('utf-8')
            
    def _send_paste_keystroke(self):
        """发送Ctrl+V粘贴命令"""
        try:
            import win32api
            import win32con
            
            # 等待一小段时间，确保剪贴板内容已就绪
            time.sleep(0.05)
            
            # 方法1：使用keybd_event（模拟按键）
            # 按下Ctrl
            win32api.keybd_event(win32con.VK_CONTROL, 0, 0, 0)
            time.sleep(0.05)
            
            # 按下V
            win32api.keybd_event(ord('V'), 0, 0, 0)
            time.sleep(0.05)
            
            # 释放V
            win32api.keybd_event(ord('V'), 0, win32con.KEYEVENTF_KEYUP, 0)
            time.sleep(0.05)
            
            # 释放Ctrl
            win32api.keybd_event(win32con.VK_CONTROL, 0, win32con.KEYEVENTF_KEYUP, 0)
            
            logging.info("Sent Ctrl+V keystroke")
            
        except Exception as e:
            logging.error(f"Error sending paste keystroke: {e}")
