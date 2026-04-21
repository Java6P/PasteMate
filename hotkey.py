#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
全局快捷键管理器
管理全局热键的注册和监听
"""

from pynput import keyboard
from threading import Thread
import logging


class HotkeyManager:
    """全局快捷键管理器类"""
    
    def __init__(self, app):
        """
        初始化快捷键管理器
        
        Args:
            app: PasteMateApp实例
        """
        self.app = app
        self.hotkey = 'ctrl+alt+v'  # 默认快捷键
        self.listener = None
        self.is_listening = False
        
    def register_hotkeys(self):
        """注册全局快捷键"""
        try:
            # 从配置获取快捷键
            self.hotkey = self.app.config.get('hotkey', 'ctrl+alt+v')
            
            # 解析快捷键组合
            hotkey_combo = self._parse_hotkey(self.hotkey)
            
            # 创建全局快捷键监听器
            self.listener = keyboard.GlobalHotKeys({
                self.hotkey: self._on_hotkey_pressed
            })
            
            # 启动监听器
            self.listener.start()
            self.is_listening = True
            
            logging.info(f"Global hotkey registered: {self.hotkey}")
            
        except Exception as e:
            logging.error(f"Failed to register hotkey: {e}")
            # 尝试使用备用方法
            
    def unregister_hotkeys(self):
        """注销全局快捷键"""
        try:
            if self.listener is not None:
                self.listener.stop()
                self.listener = None
                self.is_listening = False
                logging.info("Global hotkey unregistered")
        except Exception as e:
            logging.error(f"Failed to unregister hotkey: {e}")
            
    def _parse_hotkey(self, hotkey_str):
        """
        解析快捷键字符串
        
        Args:
            hotkey_str: 快捷键字符串，如 'ctrl+alt+v'
            
        Returns:
            解析后的快捷键组合
        """
        # pynput的GlobalHotKeys已经可以直接处理这种格式
        return hotkey_str
        
    def _on_hotkey_pressed(self):
        """快捷键按下时的回调函数"""
        logging.info("Hotkey pressed")
        
        # 在主线程中执行粘贴操作
        # 由于pynput的回调在独立线程中，我们需要确保线程安全
        try:
            # 使用QTimer.singleShot来确保在主线程中执行
            from PyQt5.QtCore import QTimer, Qt
            QTimer.singleShot(0, self.app.paste_content)
        except Exception as e:
            logging.error(f"Error handling hotkey press: {e}")
            
    def set_hotkey(self, new_hotkey):
        """
        设置新的快捷键
        
        Args:
            new_hotkey: 新的快捷键字符串
            
        Returns:
            是否成功
        """
        try:
            # 注销旧的快捷键
            self.unregister_hotkeys()
            
            # 设置新的快捷键
            self.hotkey = new_hotkey
            
            # 保存到配置
            self.app.config.set('hotkey', new_hotkey)
            
            # 注册新的快捷键
            self.register_hotkeys()
            
            return True
            
        except Exception as e:
            logging.error(f"Failed to set new hotkey: {e}")
            return False
            
    def get_current_hotkey(self):
        """
        获取当前快捷键
        
        Returns:
            当前快捷键字符串
        """
        return self.hotkey
