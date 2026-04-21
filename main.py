#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PasteMate - AI内容粘贴修复工具
自动修复AI输出内容粘贴到Office软件中的格式问题
"""

import sys
import os
from PyQt5.QtWidgets import QApplication, QSystemTrayIcon, QMenu, QAction, QMessageBox
from PyQt5.QtGui import QIcon
from PyQt5.QtCore import Qt, QTimer

from tray import TrayManager
from hotkey import HotkeyManager
from window_detector import WindowDetector
from clipboard_manager import ClipboardManager
from content_processor import ContentProcessor
from office_integration import OfficeIntegration
from config import ConfigManager


class PasteMateApp:
    """PasteMate主应用程序类"""
    
    def __init__(self):
        """初始化应用程序"""
        self.app = QApplication(sys.argv)
        self.app.setQuitOnLastWindowClosed(False)
        
        # 初始化配置管理器
        self.config = ConfigManager()
        
        # 状态标志 - 必须在创建TrayManager之前初始化
        self.is_running = True
        self.plain_text_mode = self.config.get('plain_text_mode', False)
        
        # 初始化各个模块
        self.tray_manager = TrayManager(self)
        self.hotkey_manager = HotkeyManager(self)
        self.window_detector = WindowDetector()
        self.clipboard_manager = ClipboardManager()
        self.content_processor = ContentProcessor(self.config)
        self.office_integration = OfficeIntegration()
        
        # 初始化UI
        self._init_ui()
        
    def _init_ui(self):
        """初始化用户界面"""
        # 显示系统托盘
        self.tray_manager.show()
        
        # 注册全局快捷键
        self.hotkey_manager.register_hotkeys()
        
    def run(self):
        """运行应用程序"""
        sys.exit(self.app.exec_())
        
    def paste_content(self):
        """执行粘贴操作"""
        try:
            import win32gui
            import logging
            
            current_hwnd = win32gui.GetForegroundWindow()
            logging.info(f"Foreground window before paste: {current_hwnd}")
            
            # 1. 检测当前活动窗口
            window_type = self.window_detector.detect_current_window()
            if window_type is None:
                self._show_notification("未检测到Office窗口", "请确保Word、WPS或Excel窗口处于活动状态")
                return
            
            self.office_integration.set_target_window(current_hwnd)
                
            # 2. 获取剪贴板内容
            clipboard_data = self.clipboard_manager.get_clipboard_data()
            if clipboard_data is None:
                self._show_notification("剪贴板为空", "请先复制一些内容")
                return
                
            # 3. 处理内容
            processed_content = self.content_processor.process(
                clipboard_data, 
                window_type, 
                self.plain_text_mode
            )
            
            # 4. 粘贴到Office
            success = self.office_integration.paste_to_office(
                processed_content, 
                window_type
            )
            
            if success:
                self._show_notification("粘贴成功", f"内容已粘贴到{self._get_window_name(window_type)}")
            else:
                self._show_notification("粘贴失败", "无法粘贴到当前窗口，请重试")
                
        except Exception as e:
            self._show_notification("错误", f"发生错误: {str(e)}")
            print(f"Error in paste_content: {e}")
            import traceback
            traceback.print_exc()
            
    def toggle_plain_text_mode(self, enabled):
        """切换纯文本模式"""
        self.plain_text_mode = enabled
        self.config.set('plain_text_mode', enabled)
        mode_name = "已开启" if enabled else "已关闭"
        self._show_notification("纯文本模式", f"{mode_name}，将只粘贴纯文本内容")
        
    def _get_window_name(self, window_type):
        """获取窗口类型名称"""
        names = {
            'word': 'Word',
            'wps': 'WPS文字',
            'excel': 'Excel'
        }
        return names.get(window_type, 'Office')
        
    def _show_notification(self, title, message):
        """显示系统托盘通知"""
        if self.tray_manager.tray_icon is not None:
            self.tray_manager.tray_icon.showMessage(
                title, 
                message, 
                QSystemTrayIcon.Information, 
                2000
            )
            
    def quit(self):
        """退出应用程序"""
        self.is_running = False
        self.hotkey_manager.unregister_hotkeys()
        self.app.quit()


def main():
    """主函数"""
    # 确保只有一个实例运行
    # TODO: 添加单实例检查
    
    app = PasteMateApp()
    app.run()


if __name__ == '__main__':
    main()
