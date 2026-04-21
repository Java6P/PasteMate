#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Office集成模块 - 简化版
使用剪贴板 + 模拟粘贴的方式
"""

import win32clipboard
import win32con
import win32api
import logging
import time
import struct


class OfficeIntegration:
    """Office集成类"""
    
    def __init__(self):
        """初始化Office集成"""
        pass
        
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
            
            # 检查是否需要HTML粘贴
            needs_html = processed_content.get('needs_html_paste', False)
            html_content = processed_content.get('html')
            text_content = processed_content.get('text', '')
            
            if needs_html and html_content:
                # 设置HTML格式的剪贴板
                success = self._set_clipboard_with_html(text_content, html_content)
            else:
                # 只设置文本
                success = self._set_clipboard_text(text_content)
                
            if not success:
                logging.error("Failed to set clipboard data")
                return False
                
            # 等待剪贴板同步
            time.sleep(0.1)
            
            # 发送Ctrl+V粘贴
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
            # 打开剪贴板
            win32clipboard.OpenClipboard(0)
            
            # 清空剪贴板
            win32clipboard.EmptyClipboard()
            
            # 设置Unicode文本
            if text:
                win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
                
            # 关闭剪贴板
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
            # 注册HTML格式
            cf_html = win32clipboard.RegisterClipboardFormat("HTML Format")
            
            # 构建Windows剪贴板HTML格式
            html_clipboard = self._build_windows_html_format(html)
            
            if html_clipboard is None:
                logging.error("Failed to build HTML clipboard format")
                return self._set_clipboard_text(text)
                
            # 打开剪贴板
            win32clipboard.OpenClipboard(0)
            
            # 清空剪贴板
            win32clipboard.EmptyClipboard()
            
            # 设置Unicode文本（必须设置，作为备用）
            if text:
                win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
                
            # 设置HTML格式
            try:
                # 设置为内存对象
                # 注意：Windows剪贴板HTML格式需要特殊处理
                win32clipboard.SetClipboardData(cf_html, html_clipboard)
                logging.info("Clipboard HTML set successfully")
            except Exception as e:
                logging.error(f"Error setting HTML clipboard: {e}")
                # 即使HTML设置失败，文本已经设置了，所以返回True
                
            # 关闭剪贴板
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
            # 片段标记
            fragment_start = "<!--StartFragment-->"
            fragment_end = "<!--EndFragment-->"
            
            # 确保HTML有body标签
            import re
            
            # 检查是否已经有片段标记
            if fragment_start in html_content:
                # 已经有片段标记，直接使用
                full_html = html_content
            else:
                # 添加片段标记
                # 查找<body>标签
                body_match = re.search(r'(<body[^>]*>)', html_content, re.IGNORECASE)
                
                if body_match:
                    # 在<body>后插入StartFragment
                    body_end = body_match.end()
                    html_content = html_content[:body_end] + fragment_start + html_content[body_end:]
                    
                    # 在</body>前插入EndFragment
                    body_close_match = re.search(r'(</body>)', html_content, re.IGNORECASE)
                    if body_close_match:
                        body_close_start = body_close_match.start()
                        html_content = html_content[:body_close_start] + fragment_end + html_content[body_close_start:]
                        
                    full_html = html_content
                else:
                    # 没有body标签，包装整个内容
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
                    
            # 计算偏移量
            # 头部格式：
            # Version:1.0\r\n
            # StartHTML:0000000000\r\n
            # EndHTML:0000000000\r\n
            # StartFragment:0000000000\r\n
            # EndFragment:0000000000\r\n
            
            # 首先构建带有占位符的头部
            # 注意：数字需要10位，补零
            header_template = '''Version:1.0
StartHTML:{start_html:010d}
EndHTML:{end_html:010d}
StartFragment:{start_frag:010d}
EndFragment:{end_frag:010d}
'''
            
            # 计算实际偏移量
            # 首先计算头部长度（使用占位符计算）
            # 占位符格式的头部长度
            placeholder_header = header_template.format(
                start_html=0,
                end_html=0,
                start_frag=0,
                end_frag=0
            )
            
            # 转换为字节，计算长度
            # 注意：Windows剪贴板使用UTF-8编码
            header_bytes = placeholder_header.encode('utf-8')
            content_bytes = full_html.encode('utf-8')
            
            # 计算各个偏移量
            # StartHTML = 头部长度
            start_html = len(header_bytes)
            
            # EndHTML = 头部长度 + 内容长度
            end_html = start_html + len(content_bytes)
            
            # 查找片段标记在内容中的位置
            full_str = full_html
            start_frag_idx = full_str.find(fragment_start)
            end_frag_idx = full_str.find(fragment_end)
            
            if start_frag_idx != -1:
                # StartFragment = 头部长度 + 片段开始位置 + 片段标记长度
                # 先将片段标记前的内容转换为字节，计算长度
                before_frag = full_str[:start_frag_idx].encode('utf-8')
                start_frag = start_html + len(before_frag) + len(fragment_start.encode('utf-8'))
            else:
                # 没有找到片段标记，使用整个内容
                start_frag = start_html
                
            if end_frag_idx != -1:
                # EndFragment = 头部长度 + 片段结束位置
                before_end = full_str[:end_frag_idx].encode('utf-8')
                end_frag = start_html + len(before_end)
            else:
                end_frag = end_html
                
            # 构建最终的头部
            final_header = header_template.format(
                start_html=start_html,
                end_html=end_html,
                start_frag=start_frag,
                end_frag=end_frag
            )
            
            # 组合头部和内容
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
            # 等待一小段时间
            time.sleep(0.05)
            
            # 使用keybd_event模拟按键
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
