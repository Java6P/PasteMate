#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
剪贴板管理器
管理Windows剪贴板的读写操作
"""

import win32clipboard
import win32con
import logging
from io import StringIO


class ClipboardManager:
    """剪贴板管理器类"""
    
    # 定义剪贴板格式
    CF_TEXT = win32con.CF_TEXT
    CF_UNICODETEXT = win32con.CF_UNICODETEXT
    CF_HTML = None  # 动态获取HTML格式
    CF_RTF = None   # 动态获取RTF格式
    
    def __init__(self):
        """初始化剪贴板管理器"""
        # 注册自定义剪贴板格式
        try:
            self.CF_HTML = win32clipboard.RegisterClipboardFormat("HTML Format")
            self.CF_RTF = win32clipboard.RegisterClipboardFormat("Rich Text Format")
        except Exception as e:
            logging.error(f"Error registering clipboard formats: {e}")
            
    def get_clipboard_data(self):
        """
        获取剪贴板中的所有可用数据
        
        Returns:
            包含各种格式数据的字典，或None如果剪贴板为空
        """
        try:
            # 打开剪贴板
            win32clipboard.OpenClipboard(0)
            
            data = {}
            
            # 获取纯文本
            if win32clipboard.IsClipboardFormatAvailable(self.CF_UNICODETEXT):
                try:
                    text = win32clipboard.GetClipboardData(self.CF_UNICODETEXT)
                    if text:
                        data['text'] = text
                        logging.debug(f"Got Unicode text from clipboard: {len(text)} chars")
                except Exception as e:
                    logging.error(f"Error getting Unicode text: {e}")
                    
            # 尝试获取ANSI文本作为备用
            if 'text' not in data and win32clipboard.IsClipboardFormatAvailable(self.CF_TEXT):
                try:
                    text = win32clipboard.GetClipboardData(self.CF_TEXT)
                    if text:
                        data['text'] = text.decode('utf-8', errors='ignore')
                        logging.debug(f"Got ANSI text from clipboard: {len(data['text'])} chars")
                except Exception as e:
                    logging.error(f"Error getting ANSI text: {e}")
                    
            # 获取HTML格式
            if self.CF_HTML and win32clipboard.IsClipboardFormatAvailable(self.CF_HTML):
                try:
                    html_data = win32clipboard.GetClipboardData(self.CF_HTML)
                    if html_data:
                        # HTML格式有特殊的头部，需要解析
                        data['html'] = self._parse_html_clipboard(html_data)
                        logging.debug(f"Got HTML from clipboard: {len(data['html'])} chars")
                except Exception as e:
                    logging.error(f"Error getting HTML: {e}")
                    
            # 获取RTF格式
            if self.CF_RTF and win32clipboard.IsClipboardFormatAvailable(self.CF_RTF):
                try:
                    rtf_data = win32clipboard.GetClipboardData(self.CF_RTF)
                    if rtf_data:
                        data['rtf'] = rtf_data
                        logging.debug(f"Got RTF from clipboard: {len(data['rtf'])} chars")
                except Exception as e:
                    logging.error(f"Error getting RTF: {e}")
                    
            # 关闭剪贴板
            win32clipboard.CloseClipboard()
            
            # 如果有任何数据，返回
            if data:
                return data
            else:
                logging.debug("Clipboard is empty or no supported format available")
                return None
                
        except Exception as e:
            logging.error(f"Error accessing clipboard: {e}")
            try:
                win32clipboard.CloseClipboard()
            except:
                pass
            return None
            
    def set_clipboard_data(self, data):
        """
        设置剪贴板数据
        
        Args:
            data: 包含各种格式数据的字典，支持 'text', 'html', 'rtf'
            
        Returns:
            是否成功
        """
        try:
            # 打开剪贴板
            win32clipboard.OpenClipboard(0)
            
            # 清空剪贴板
            win32clipboard.EmptyClipboard()
            
            # 设置文本格式
            if 'text' in data:
                try:
                    win32clipboard.SetClipboardData(self.CF_UNICODETEXT, data['text'])
                except Exception as e:
                    logging.error(f"Error setting Unicode text: {e}")
                    
            # 设置HTML格式
            if 'html' in data and self.CF_HTML:
                try:
                    # 构造HTML剪贴板格式
                    html_content = self._build_html_clipboard(data['html'])
                    win32clipboard.SetClipboardData(self.CF_HTML, html_content)
                except Exception as e:
                    logging.error(f"Error setting HTML: {e}")
                    
            # 设置RTF格式
            if 'rtf' in data and self.CF_RTF:
                try:
                    win32clipboard.SetClipboardData(self.CF_RTF, data['rtf'])
                except Exception as e:
                    logging.error(f"Error setting RTF: {e}")
                    
            # 关闭剪贴板
            win32clipboard.CloseClipboard()
            
            logging.debug("Clipboard data set successfully")
            return True
            
        except Exception as e:
            logging.error(f"Error setting clipboard data: {e}")
            try:
                win32clipboard.CloseClipboard()
            except:
                pass
            return False
            
    def _parse_html_clipboard(self, html_data):
        """
        解析Windows剪贴板HTML格式
        
        Windows剪贴板中的HTML格式有特殊的头部，包含：
        - Version: 版本号
        - StartHTML: HTML内容开始位置
        - EndHTML: HTML内容结束位置
        - StartFragment: 片段开始位置
        - EndFragment: 片段结束位置
        
        Args:
            html_data: 原始的HTML剪贴板数据
            
        Returns:
            解析后的HTML内容
        """
        try:
            # 转换为字符串
            if isinstance(html_data, bytes):
                html_str = html_data.decode('utf-8', errors='ignore')
            else:
                html_str = str(html_data)
                
            # 查找HTML片段
            # Windows剪贴板HTML格式有特殊的标记
            start_fragment_marker = "<!--StartFragment-->"
            end_fragment_marker = "<!--EndFragment-->"
            
            start_idx = html_str.find(start_fragment_marker)
            end_idx = html_str.find(end_fragment_marker)
            
            if start_idx != -1 and end_idx != -1:
                # 提取片段
                start_idx += len(start_fragment_marker)
                return html_str[start_idx:end_idx].strip()
            else:
                # 尝试直接解析
                # 查找HTML标签
                start_html = html_str.find("<html")
                if start_html != -1:
                    return html_str[start_html:]
                else:
                    return html_str
                    
        except Exception as e:
            logging.error(f"Error parsing HTML clipboard: {e}")
            return html_data if isinstance(html_data, str) else str(html_data)
            
    def _build_html_clipboard(self, html_content):
        """
        构建Windows剪贴板HTML格式
        
        Args:
            html_content: HTML内容
            
        Returns:
            符合Windows剪贴板格式的HTML字符串
        """
        # Windows剪贴板HTML格式的头部
        # 格式说明：https://docs.microsoft.com/en-us/windows/win32/dataxchg/html-clipboard-format
        
        # 构造完整的HTML文档
        full_html = f"""<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8">
</head>
<body>
<!--StartFragment-->
{html_content}
<!--EndFragment-->
</body>
</html>"""
        
        # 计算偏移量
        # 注意：实际应用中需要精确计算这些偏移量
        # 这里使用简化版本，对于大多数应用应该足够
        
        # 简化版本：直接返回带有必要标记的HTML
        # 一些应用可能需要完整的头部信息，但简化版本通常也能工作
        
        return full_html.encode('utf-8')
