#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Office集成模块 - 简化版
使用剪贴板 + 模拟粘贴的方式
"""

import win32clipboard
import win32con
import win32api
import win32gui
import logging
import time
import struct


class OfficeIntegration:
    """Office集成类"""
    
    def __init__(self):
        """初始化Office集成"""
        self._target_hwnd = None
        
    def set_target_window(self, hwnd):
        """
        设置目标窗口句柄
        
        Args:
            hwnd: 目标窗口句柄
        """
        self._target_hwnd = hwnd
        
    def paste_to_office(self, processed_content, window_type):
        """
        将处理后的内容粘贴到Office应用
        
        Args:
            processed_content: 处理后的内容字典
            window_type: 窗口类型 ('word', 'wps', 'excel')
            
        Returns:
            是否成功
        """
        try:
            logging.info(f"Pasting to {window_type}")
            
            current_hwnd = win32gui.GetForegroundWindow()
            logging.info(f"Current foreground window: {current_hwnd}")
            
            needs_html = processed_content.get('needs_html_paste', False)
            html_content = processed_content.get('html')
            text_content = processed_content.get('text', '')
            
            if needs_html and html_content:
                success = self._set_clipboard_with_html(text_content, html_content)
            else:
                success = self._set_clipboard_text(text_content)
                
            if not success:
                logging.error("Failed to set clipboard data")
                return False
                
            time.sleep(0.1)
            
            self._send_paste_keystroke()
            
            logging.info("Paste operation completed")
            return True
            
        except Exception as e:
            logging.error(f"Error pasting to Office: {e}")
            import traceback
            traceback.print_exc()
            return False
            
    def _set_clipboard_text(self, text):
        """
        设置纯文本到剪贴板
        
        Args:
            text: 文本内容
            
        Returns:
            是否成功
        """
        try:
            win32clipboard.OpenClipboard(0)
            win32clipboard.EmptyClipboard()
            
            if text:
                win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
                
            win32clipboard.CloseClipboard()
            
            logging.info("Clipboard text set successfully")
            return True
            
        except Exception as e:
            logging.error(f"Error setting clipboard text: {e}")
            try:
                win32clipboard.CloseClipboard()
            except:
                pass
            return False
            
    def _set_clipboard_with_html(self, text, html):
        """
        设置文本和HTML到剪贴板
        
        Args:
            text: 纯文本内容
            html: HTML内容
            
        Returns:
            是否成功
        """
        try:
            cf_html = win32clipboard.RegisterClipboardFormat("HTML Format")
            
            html_clipboard = self._build_windows_html_format(html)
            
            if html_clipboard is None:
                logging.error("Failed to build HTML clipboard format")
                return self._set_clipboard_text(text)
                
            win32clipboard.OpenClipboard(0)
            win32clipboard.EmptyClipboard()
            
            if text:
                win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
                
            try:
                win32clipboard.SetClipboardData(cf_html, html_clipboard)
                logging.info("Clipboard HTML set successfully")
            except Exception as e:
                logging.error(f"Error setting HTML clipboard: {e}")
                
            win32clipboard.CloseClipboard()
            
            return True
            
        except Exception as e:
            logging.error(f"Error setting clipboard with HTML: {e}")
            try:
                win32clipboard.CloseClipboard()
            except:
                pass
            return self._set_clipboard_text(text)
            
    def _build_windows_html_format(self, html_content):
        """
        构建Windows剪贴板HTML格式
        
        Windows剪贴板HTML格式需要特殊的头部：
        Version:1.0
        StartHTML:0000000123
        EndHTML:0000000456
        StartFragment:0000000200
        EndFragment:0000000400
        <html>...
        
        Args:
            html_content: HTML内容
            
        Returns:
            格式化后的HTML字节，或None
        """
        try:
            import re
            
            fragment_start = "<!--StartFragment-->"
            fragment_end = "<!--EndFragment-->"
            
            if fragment_start in html_content:
                full_html = html_content
            else:
                body_match = re.search(r'(<body[^>]*>)', html_content, re.IGNORECASE)
                
                if body_match:
                    body_end = body_match.end()
                    html_content = html_content[:body_end] + fragment_start + html_content[body_end:]
                    
                    body_close_match = re.search(r'(</body>)', html_content, re.IGNORECASE)
                    if body_close_match:
                        body_close_start = body_close_match.start()
                        html_content = html_content[:body_close_start] + fragment_end + html_content[body_close_start:]
                        
                    full_html = html_content
                else:
                    full_html = f'''<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8">
</head>
<body>
{fragment_start}
{html_content}
{fragment_end}
</body>
</html>'''
                    
            header_template = '''Version:1.0
StartHTML:{start_html:010d}
EndHTML:{end_html:010d}
StartFragment:{start_frag:010d}
EndFragment:{end_frag:010d}
'''
            
            placeholder_header = header_template.format(
                start_html=0,
                end_html=0,
                start_frag=0,
                end_frag=0
            )
            
            header_bytes = placeholder_header.encode('utf-8')
            content_bytes = full_html.encode('utf-8')
            
            start_html = len(header_bytes)
            end_html = start_html + len(content_bytes)
            
            full_str = full_html
            start_frag_idx = full_str.find(fragment_start)
            end_frag_idx = full_str.find(fragment_end)
            
            if start_frag_idx != -1:
                before_frag = full_str[:start_frag_idx].encode('utf-8')
                start_frag = start_html + len(before_frag) + len(fragment_start.encode('utf-8'))
            else:
                start_frag = start_html
                
            if end_frag_idx != -1:
                before_end = full_str[:end_frag_idx].encode('utf-8')
                end_frag = start_html + len(before_end)
            else:
                end_frag = end_html
                
            final_header = header_template.format(
                start_html=start_html,
                end_html=end_html,
                start_frag=start_frag,
                end_frag=end_frag
            )
            
            result = (final_header + full_html).encode('utf-8')
            
            logging.debug(f"Built HTML clipboard format, length={len(result)} bytes")
            logging.debug(f"Header: {final_header.strip()}")
            
            return result
            
        except Exception as e:
            logging.error(f"Error building Windows HTML format: {e}")
            import traceback
            traceback.print_exc()
            return None
            
    def _send_paste_keystroke(self):
        """发送Ctrl+V粘贴命令"""
        try:
            time.sleep(0.05)
            
            win32api.keybd_event(win32con.VK_CONTROL, 0, 0, 0)
            time.sleep(0.05)
            
            win32api.keybd_event(ord('V'), 0, 0, 0)
            time.sleep(0.05)
            
            win32api.keybd_event(ord('V'), 0, win32con.KEYEVENTF_KEYUP, 0)
            time.sleep(0.05)
            
            win32api.keybd_event(win32con.VK_CONTROL, 0, win32con.KEYEVENTF_KEYUP, 0)
            
            logging.info("Sent Ctrl+V keystroke")
            
        except Exception as e:
            logging.error(f"Error sending paste keystroke: {e}")
