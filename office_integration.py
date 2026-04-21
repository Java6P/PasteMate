#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Office集成模块
处理与Word、WPS、Excel的集成和内容粘贴
"""

import win32com.client
import win32gui
import win32con
import logging
import time
import re
from bs4 import BeautifulSoup


class OfficeIntegration:
    """Office集成类"""
    
    def __init__(self):
        """初始化Office集成"""
        self.word_app = None
        self.excel_app = None
        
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
            
            if window_type in ['word', 'wps']:
                return self._paste_to_word(processed_content, window_type)
            elif window_type == 'excel':
                return self._paste_to_excel(processed_content)
            else:
                logging.error(f"Unknown window type: {window_type}")
                return False
                
        except Exception as e:
            logging.error(f"Error pasting to Office: {e}")
            return False
            
    def _paste_to_word(self, processed_content, window_type):
        """
        粘贴到Word或WPS
        
        Args:
            processed_content: 处理后的内容
            window_type: 'word' 或 'wps'
            
        Returns:
            是否成功
        """
        try:
            # 获取Word应用实例
            word = self._get_word_instance(window_type)
            
            if word is None:
                logging.error("Could not get Word instance")
                return False
                
            # 获取当前选择范围
            selection = word.Selection
            
            # 处理特殊元素（表格、公式、代码块）
            elements = processed_content.get('elements', [])
            
            if elements:
                # 有特殊元素，需要逐个插入
                return self._insert_elements_to_word(selection, processed_content, elements)
            else:
                # 没有特殊元素，直接粘贴HTML
                return self._paste_html_to_word(selection, processed_content)
                
        except Exception as e:
            logging.error(f"Error pasting to Word: {e}")
            return False
            
    def _paste_to_excel(self, processed_content):
        """
        粘贴到Excel
        
        Args:
            processed_content: 处理后的内容
            
        Returns:
            是否成功
        """
        try:
            # 获取Excel应用实例
            excel = self._get_excel_instance()
            
            if excel is None:
                logging.error("Could not get Excel instance")
                return False
                
            # 获取当前选择范围
            selection = excel.Selection
            
            # 处理元素
            elements = processed_content.get('elements', [])
            
            # 检查是否有表格
            table_elements = [e for e in elements if e['type'] == 'table']
            
            if table_elements:
                # 有表格，特殊处理
                return self._insert_table_to_excel(selection, table_elements[0])
            else:
                # 没有表格，使用剪贴板粘贴
                return self._paste_to_excel_via_clipboard(processed_content)
                
        except Exception as e:
            logging.error(f"Error pasting to Excel: {e}")
            return False
            
    def _get_word_instance(self, window_type):
        """
        获取Word应用实例
        
        Args:
            window_type: 'word' 或 'wps'
            
        Returns:
            Word COM对象
        """
        try:
            # 尝试获取已运行的实例
            if window_type == 'wps':
                # WPS使用不同的ProgID
                try:
                    return win32com.client.GetActiveObject("KWPS.Application")
                except:
                    try:
                        return win32com.client.GetActiveObject("WPS.Application")
                    except:
                        pass
            else:
                # Microsoft Word
                try:
                    return win32com.client.GetActiveObject("Word.Application")
                except:
                    pass
                    
            # 如果找不到已运行的实例，尝试创建新实例
            if window_type == 'wps':
                try:
                    return win32com.client.Dispatch("KWPS.Application")
                except:
                    try:
                        return win32com.client.Dispatch("WPS.Application")
                    except:
                        return None
            else:
                try:
                    return win32com.client.Dispatch("Word.Application")
                except:
                    return None
                    
        except Exception as e:
            logging.error(f"Error getting Word instance: {e}")
            return None
            
    def _get_excel_instance(self):
        """
        获取Excel应用实例
        
        Returns:
            Excel COM对象
        """
        try:
            # 尝试获取已运行的实例
            try:
                return win32com.client.GetActiveObject("Excel.Application")
            except:
                pass
                
            # 尝试创建新实例
            try:
                return win32com.client.Dispatch("Excel.Application")
            except:
                return None
                
        except Exception as e:
            logging.error(f"Error getting Excel instance: {e}")
            return None
            
    def _paste_html_to_word(self, selection, processed_content):
        """
        将HTML内容粘贴到Word
        
        Args:
            selection: Word Selection对象
            processed_content: 处理后的内容
            
        Returns:
            是否成功
        """
        try:
            html_content = processed_content.get('html')
            text_content = processed_content.get('text', '')
            
            if html_content:
                # 使用剪贴板粘贴HTML
                # 这是最可靠的方法
                
                # 首先，确保Word可见
                try:
                    selection.Application.Visible = True
                except:
                    pass
                    
                # 模拟粘贴操作
                # 由于Word的HTML粘贴比较复杂，我们使用剪贴板方式
                
                # 先将焦点设置到Word窗口
                self._set_focus_to_word(selection)
                
                # 短暂等待
                time.sleep(0.1)
                
                # 使用剪贴板管理器
                from clipboard_manager import ClipboardManager
                clipboard = ClipboardManager()
                
                # 准备粘贴数据
                paste_data = {
                    'text': text_content,
                    'html': html_content
                }
                
                # 设置到剪贴板
                clipboard.set_clipboard_data(paste_data)
                
                # 发送Ctrl+V粘贴
                self._send_paste_keystroke()
                
                return True
            else:
                # 只有文本
                selection.TypeText(text_content)
                return True
                
        except Exception as e:
            logging.error(f"Error pasting HTML to Word: {e}")
            # 尝试备用方法：直接粘贴文本
            try:
                selection.TypeText(processed_content.get('text', ''))
                return True
            except:
                return False
                
    def _insert_elements_to_word(self, selection, processed_content, elements):
        """
        将特殊元素插入到Word
        
        Args:
            selection: Word Selection对象
            processed_content: 处理后的内容
            elements: 特殊元素列表
            
        Returns:
            是否成功
        """
        try:
            text = processed_content.get('text', '')
            
            # 解析文本，找到占位符位置
            # 占位符格式：[BLOCK_MATH_X], [CODE_BLOCK_X], [TABLE_X]
            
            # 按顺序处理元素
            for i, element in enumerate(elements):
                placeholder = None
                
                if element['type'] == 'formula':
                    placeholder = f"[BLOCK_MATH_{i}]"
                elif element['type'] == 'code':
                    placeholder = f"[CODE_BLOCK_{i}]"
                elif element['type'] == 'table':
                    placeholder = f"[TABLE_{i}]"
                    
                if placeholder and placeholder in text:
                    # 找到占位符位置
                    parts = text.split(placeholder, 1)
                    
                    # 插入占位符前的文本
                    if parts[0]:
                        self._insert_text_to_word(selection, parts[0])
                        
                    # 插入特殊元素
                    if element['type'] == 'formula':
                        self._insert_formula_to_word(selection, element)
                    elif element['type'] == 'code':
                        self._insert_code_to_word(selection, element)
                    elif element['type'] == 'table':
                        self._insert_table_to_word(selection, element)
                        
                    # 更新剩余文本
                    text = parts[1] if len(parts) > 1 else ''
                    
            # 插入剩余文本
            if text:
                self._insert_text_to_word(selection, text)
                
            return True
            
        except Exception as e:
            logging.error(f"Error inserting elements to Word: {e}")
            return False
            
    def _insert_text_to_word(self, selection, text):
        """
        插入文本到Word，特殊处理[1]等引用
        
        Args:
            selection: Word Selection对象
            text: 文本内容
        """
        try:
            # 处理[1]这类引用，防止变成脚注
            # Word会自动将[1]转换为脚注引用，我们需要防止这种情况
            
            # 方法：将文本拆分成普通部分和引用部分
            pattern = re.compile(r'(\[\d+\])')
            parts = pattern.split(text)
            
            for part in parts:
                if pattern.match(part):
                    # 这是一个引用，如[1]
                    # 使用特殊方式插入，防止自动格式化
                    # 先关闭自动更正，插入后再恢复
                    
                    try:
                        # 保存当前自动更正设置
                        auto_correct = selection.Application.AutoCorrect
                        old_replace_text = auto_correct.ReplaceText
                        
                        # 暂时关闭自动更正
                        auto_correct.ReplaceText = False
                        
                        # 插入文本
                        selection.TypeText(part)
                        
                        # 恢复设置
                        auto_correct.ReplaceText = old_replace_text
                        
                    except:
                        # 如果失败，直接插入
                        selection.TypeText(part)
                else:
                    # 普通文本
                    selection.TypeText(part)
                    
        except Exception as e:
            logging.error(f"Error inserting text to Word: {e}")
            # 备用方法：直接插入
            selection.TypeText(text)
            
    def _insert_formula_to_word(self, selection, element):
        """
        插入公式到Word（可编辑对象）
        
        Args:
            selection: Word Selection对象
            element: 公式元素
        """
        try:
            latex_content = element['content']
            is_inline = element.get('inline', False)
            
            # 方法1：使用OMML（Office Math Markup Language）
            # Word 2007+支持OMML格式的公式
            
            # 尝试将LaTeX转换为OMML
            # 这里使用简单的方法：使用Word的内置公式编辑器
            
            # 方法：使用剪贴板粘贴MathML
            # 或者使用Word的OMath对象
            
            try:
                # 尝试使用OMath对象
                # 首先，需要构建一个简单的MathML或使用Word的方程编辑器
                
                # 简单方法：使用Word的"插入方程"功能
                # 我们可以发送快捷键Alt+=，然后输入LaTeX
                
                # 另一种方法：使用剪贴板粘贴
                # Word支持从剪贴板粘贴LaTeX公式
                
                # 这里使用剪贴板方法，更加可靠
                
                from clipboard_manager import ClipboardManager
                clipboard = ClipboardManager()
                
                # 准备公式数据
                # Word支持粘贴LaTeX公式
                # 我们需要确保格式正确
                
                # 插入换行（如果是块级公式）
                if not is_inline:
                    selection.TypeParagraph()
                    
                # 使用剪贴板粘贴LaTeX
                # Word 2019+和Office 365支持直接粘贴LaTeX
                paste_data = {
                    'text': latex_content
                }
                clipboard.set_clipboard_data(paste_data)
                
                # 发送粘贴命令
                self._send_paste_keystroke()
                
                # 等待粘贴完成
                time.sleep(0.2)
                
                # 尝试将粘贴的文本转换为公式
                # Word中可以使用快捷键Ctrl+=或Alt+=
                # 或者通过OMath对象
                
                try:
                    # 尝试使用OMathBuildUp
                    # 这会将线性格式转换为专业格式
                    omaths = selection.OMaths
                    if omaths.Count > 0:
                        for omath in omaths:
                            omath.BuildUp()
                except:
                    pass
                    
                # 插入换行（如果是块级公式）
                if not is_inline:
                    selection.TypeParagraph()
                    
            except Exception as e:
                logging.error(f"Error inserting formula with clipboard: {e}")
                # 备用方法：直接插入LaTeX文本
                if not is_inline:
                    selection.TypeParagraph()
                selection.TypeText(f"${latex_content}$")
                if not is_inline:
                    selection.TypeParagraph()
                    
        except Exception as e:
            logging.error(f"Error inserting formula to Word: {e}")
            # 最后的备用方法：直接插入文本
            selection.TypeText(f"${element['content']}$")
            
    def _insert_code_to_word(self, selection, element):
        """
        插入代码块到Word（保留高亮）
        
        Args:
            selection: Word Selection对象
            element: 代码元素
        """
        try:
            code_content = element['content']
            language = element.get('language', 'text')
            html_content = element.get('html')
            
            # 插入换行
            selection.TypeParagraph()
            
            if html_content:
                # 使用HTML格式粘贴，保留高亮
                from clipboard_manager import ClipboardManager
                clipboard = ClipboardManager()
                
                paste_data = {
                    'text': code_content,
                    'html': html_content
                }
                
                clipboard.set_clipboard_data(paste_data)
                self._send_paste_keystroke()
            else:
                # 没有HTML，使用等宽字体
                # 设置字体为Consolas
                try:
                    selection.Font.Name = "Consolas"
                    selection.Font.Size = 10
                except:
                    pass
                    
                # 插入代码
                lines = code_content.split('\n')
                for i, line in enumerate(lines):
                    selection.TypeText(line)
                    if i < len(lines) - 1:
                        selection.TypeParagraph()
                        
                # 恢复默认字体
                try:
                    selection.Font.Name = "+Body"
                    selection.Font.Size = 11
                except:
                    pass
                    
            # 插入换行
            selection.TypeParagraph()
            
        except Exception as e:
            logging.error(f"Error inserting code to Word: {e}")
            # 备用方法：直接插入文本
            selection.TypeText(element['content'])
            
    def _insert_table_to_word(self, selection, element):
        """
        插入表格到Word
        
        Args:
            selection: Word Selection对象
            element: 表格元素
        """
        try:
            table_data = element['content']
            headers = table_data.get('headers', [])
            rows = table_data.get('rows', [])
            alignments = table_data.get('alignments', [])
            
            # 插入换行
            selection.TypeParagraph()
            
            # 计算行列数
            num_cols = len(headers)
            num_rows = len(rows) + 1  # 表头 + 数据行
            
            # 创建表格
            table = selection.Tables.Add(selection.Range, num_rows, num_cols)
            
            # 设置表格样式
            try:
                table.Style = "网格型"
            except:
                try:
                    table.Style = "Table Grid"
                except:
                    pass
                    
            # 填充表头
            for col_idx, header in enumerate(headers):
                cell = table.Cell(1, col_idx + 1)
                cell.Range.Text = header
                
                # 设置表头格式
                try:
                    cell.Range.Bold = True
                    cell.Shading.BackgroundPatternColor = 15987699  # 浅灰色
                except:
                    pass
                    
            # 填充数据行
            for row_idx, row_data in enumerate(rows):
                for col_idx, cell_data in enumerate(row_data):
                    if col_idx < num_cols:
                        cell = table.Cell(row_idx + 2, col_idx + 1)
                        cell.Range.Text = cell_data
                        
            # 设置对齐方式
            for col_idx, alignment in enumerate(alignments):
                if col_idx < num_cols:
                    try:
                        if alignment == 'center':
                            table.Columns(col_idx + 1).Select()
                            selection.ParagraphFormat.Alignment = 1  # wdAlignParagraphCenter
                        elif alignment == 'right':
                            table.Columns(col_idx + 1).Select()
                            selection.ParagraphFormat.Alignment = 2  # wdAlignParagraphRight
                    except:
                        pass
                        
            # 移动到表格下方
            table.Range.Select()
            selection.Collapse(0)  # wdCollapseEnd
            selection.TypeParagraph()
            
        except Exception as e:
            logging.error(f"Error inserting table to Word: {e}")
            # 备用方法：插入文本表格
            self._insert_text_table(selection, element)
            
    def _insert_text_table(self, selection, element):
        """
        插入文本格式的表格（备用方法）
        
        Args:
            selection: Word Selection对象
            element: 表格元素
        """
        table_data = element['content']
        headers = table_data.get('headers', [])
        rows = table_data.get('rows', [])
        
        # 简单的文本表格
        lines = []
        lines.append(' | '.join(headers))
        lines.append('-|-'.join(['-' * len(h) for h in headers]))
        for row in rows:
            lines.append(' | '.join(row))
            
        selection.TypeText('\n'.join(lines))
        selection.TypeParagraph()
        
    def _insert_table_to_excel(self, selection, element):
        """
        插入表格到Excel
        
        Args:
            selection: Excel Selection对象
            element: 表格元素
            
        Returns:
            是否成功
        """
        try:
            table_data = element['content']
            headers = table_data.get('headers', [])
            rows = table_data.get('rows', [])
            
            # 获取起始单元格
            start_row = selection.Row
            start_col = selection.Column
            
            # 获取工作表
            worksheet = selection.Worksheet
            
            # 填充表头
            for col_idx, header in enumerate(headers):
                cell = worksheet.Cells(start_row, start_col + col_idx)
                cell.Value = header
                
                # 设置表头格式
                try:
                    cell.Font.Bold = True
                    cell.Interior.Color = 15987699  # 浅灰色
                except:
                    pass
                    
            # 填充数据行
            for row_idx, row_data in enumerate(rows):
                for col_idx, cell_data in enumerate(row_data):
                    cell = worksheet.Cells(start_row + 1 + row_idx, start_col + col_idx)
                    cell.Value = cell_data
                    
            # 自动调整列宽
            try:
                end_col = start_col + len(headers) - 1
                worksheet.Range(
                    worksheet.Cells(start_row, start_col),
                    worksheet.Cells(start_row + len(rows), end_col)
                ).Columns.AutoFit()
            except:
                pass
                
            return True
            
        except Exception as e:
            logging.error(f"Error inserting table to Excel: {e}")
            return False
            
    def _paste_to_excel_via_clipboard(self, processed_content):
        """
        通过剪贴板粘贴到Excel
        
        Args:
            processed_content: 处理后的内容
            
        Returns:
            是否成功
        """
        try:
            from clipboard_manager import ClipboardManager
            clipboard = ClipboardManager()
            
            text_content = processed_content.get('text', '')
            html_content = processed_content.get('html')
            
            paste_data = {
                'text': text_content
            }
            
            if html_content:
                paste_data['html'] = html_content
                
            clipboard.set_clipboard_data(paste_data)
            
            # 发送粘贴命令
            self._send_paste_keystroke()
            
            return True
            
        except Exception as e:
            logging.error(f"Error pasting to Excel via clipboard: {e}")
            return False
            
    def _set_focus_to_word(self, selection):
        """
        设置焦点到Word窗口
        
        Args:
            selection: Word Selection对象
        """
        try:
            # 获取Word窗口句柄
            word_app = selection.Application
            hwnd = word_app.ActiveWindow.Hwnd
            
            # 显示窗口并设置前台
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(hwnd)
            
        except Exception as e:
            logging.error(f"Error setting focus to Word: {e}")
            
    def _send_paste_keystroke(self):
        """发送Ctrl+V粘贴命令"""
        try:
            # 使用win32api模拟按键
            import win32api
            import win32con
            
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
            
            logging.debug("Sent Ctrl+V keystroke")
            
        except Exception as e:
            logging.error(f"Error sending paste keystroke: {e}")
