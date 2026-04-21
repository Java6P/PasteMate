#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
全局快捷键管理器
使用Windows API (RegisterHotKey) 实现更稳定的全局快捷键监听
"""

import win32api
import win32con
import win32gui
import logging
from threading import Thread
from PyQt5.QtCore import QObject, pyqtSignal


class HotkeySignals(QObject):
    """快捷键信号类，用于跨线程通信"""
    hotkey_pressed = pyqtSignal()


class HotkeyManager:
    """全局快捷键管理器类"""
    
    # 虚拟键码映射
    VK_MAP = {
        'ctrl': win32con.VK_CONTROL,
        'control': win32con.VK_CONTROL,
        'alt': win32con.VK_MENU,
        'shift': win32con.VK_SHIFT,
        'win': win32con.VK_LWIN,
        'windows': win32con.VK_LWIN,
    }
    
    # 修饰键标志
    MODIFIER_MAP = {
        'ctrl': win32con.MOD_CONTROL,
        'control': win32con.MOD_CONTROL,
        'alt': win32con.MOD_ALT,
        'shift': win32con.MOD_SHIFT,
        'win': win32con.MOD_WIN,
        'windows': win32con.MOD_WIN,
    }
    
    def __init__(self, app):
        """
        初始化快捷键管理器
        
        Args:
            app: PasteMateApp实例
        """
        self.app = app
        self.hotkey = 'ctrl+alt+v'  # 默认快捷键
        self.hotkey_id = 1  # 快捷键ID
        self.is_listening = False
        self.listener_thread = None
        self.hwnd = None
        
        # 创建信号对象
        self.signals = HotkeySignals()
        self.signals.hotkey_pressed.connect(self._on_hotkey_pressed)
        
    def register_hotkeys(self):
        """注册全局快捷键"""
        try:
            # 从配置获取快捷键
            self.hotkey = self.app.config.get('hotkey', 'ctrl+alt+v')
            
            # 解析快捷键
            modifiers, vk = self._parse_hotkey(self.hotkey)
            
            if modifiers is None or vk is None:
                logging.error(f"Invalid hotkey format: {self.hotkey}")
                return
                
            logging.info(f"Registering hotkey: {self.hotkey} (modifiers={modifiers}, vk={vk})")
            
            # 使用更可靠的方法：在单独的消息循环中监听
            self._start_listener_thread(modifiers, vk)
            
            self.is_listening = True
            logging.info(f"Global hotkey registered successfully: {self.hotkey}")
            
        except Exception as e:
            logging.error(f"Failed to register hotkey: {e}")
            import traceback
            traceback.print_exc()
            
    def _start_listener_thread(self, modifiers, vk):
        """
        在独立线程中启动消息循环监听快捷键
        
        Args:
            modifiers: 修饰键标志
            vk: 虚拟键码
        """
        def listener_loop():
            """消息循环函数"""
            try:
                # 创建一个隐藏窗口用于接收消息
                wc = win32gui.WNDCLASS()
                wc.hInstance = win32api.GetModuleHandle(None)
                wc.lpszClassName = f"PasteMateHotkeyListener_{id(self)}"
                
                def wndproc(hwnd, msg, wparam, lparam):
                    if msg == win32con.WM_HOTKEY:
                        if wparam == self.hotkey_id:
                            # 快捷键被触发，发送信号
                            self.signals.hotkey_pressed.emit()
                    return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)
                
                wc.lpfnWndProc = wndproc
                
                class_atom = win32gui.RegisterClass(wc)
                
                # 创建窗口
                self.hwnd = win32gui.CreateWindow(
                    class_atom,
                    "PasteMate Hotkey Listener",
                    0,
                    0, 0, 0, 0,
                    0, 0, wc.hInstance, None
                )
                
                # 注册快捷键 - 注意：RegisterHotKey 在 win32gui 模块中
                success = win32gui.RegisterHotKey(
                    self.hwnd,
                    self.hotkey_id,
                    modifiers | win32con.MOD_NOREPEAT,  # 防止重复触发
                    vk
                )
                
                if not success:
                    logging.error(f"Failed to register hotkey with Windows API")
                    return
                
                logging.info("Hotkey listener thread started, entering message loop")
                
                # 消息循环
                while self.is_listening:
                    # 等待消息，带超时以便检查退出标志
                    msg = win32gui.PeekMessage(None, 0, 0, win32con.PM_REMOVE)
                    if msg:
                        win32gui.TranslateMessage(msg)
                        win32gui.DispatchMessage(msg)
                    else:
                        # 没有消息时短暂休眠，避免CPU占用过高
                        import time
                        time.sleep(0.01)
                        
            except Exception as e:
                logging.error(f"Error in hotkey listener thread: {e}")
                import traceback
                traceback.print_exc()
            finally:
                # 清理
                try:
                    if self.hwnd:
                        win32gui.UnregisterHotKey(self.hwnd, self.hotkey_id)
                        win32gui.DestroyWindow(self.hwnd)
                except:
                    pass
                    
        # 启动线程
        self.listener_thread = Thread(target=listener_loop, daemon=True)
        self.listener_thread.start()
        
    def unregister_hotkeys(self):
        """注销全局快捷键"""
        try:
            self.is_listening = False
            
            # 等待线程结束
            if self.listener_thread and self.listener_thread.is_alive():
                self.listener_thread.join(timeout=2.0)
                
            logging.info("Global hotkey unregistered")
            
        except Exception as e:
            logging.error(f"Failed to unregister hotkey: {e}")
            
    def _parse_hotkey(self, hotkey_str):
        """
        解析快捷键字符串
        
        Args:
            hotkey_str: 快捷键字符串，如 'ctrl+alt+v'
            
        Returns:
            (modifiers, vk) 元组，解析失败返回 (None, None)
        """
        try:
            # 统一转换为小写并分割
            keys = [k.strip().lower() for k in hotkey_str.split('+')]
            
            if len(keys) < 2:
                logging.error(f"Hotkey must have at least one modifier and one key: {hotkey_str}")
                return None, None
                
            # 分离修饰键和普通键
            modifiers = 0
            vk = None
            
            # 最后一个键是普通键，前面的是修饰键
            normal_key = keys[-1]
            modifier_keys = keys[:-1]
            
            # 处理修饰键
            for mod_key in modifier_keys:
                if mod_key in self.MODIFIER_MAP:
                    modifiers |= self.MODIFIER_MAP[mod_key]
                else:
                    logging.warning(f"Unknown modifier key: {mod_key}")
                    
            # 处理普通键
            vk = self._get_virtual_key(normal_key)
            
            if vk is None:
                logging.error(f"Unknown key: {normal_key}")
                return None, None
                
            return modifiers, vk
            
        except Exception as e:
            logging.error(f"Error parsing hotkey '{hotkey_str}': {e}")
            return None, None
            
    def _get_virtual_key(self, key):
        """
        获取键的虚拟键码
        
        VkKeyScan 函数可以将字符转换为虚拟键码
        对于特殊键，我们需要手动映射
        
        Args:
            key: 键名字符串
            
        Returns:
            虚拟键码，或 None
        """
        key_lower = key.lower()
        
        # 特殊键映射
        special_keys = {
            'backspace': win32con.VK_BACK,
            'tab': win32con.VK_TAB,
            'enter': win32con.VK_RETURN,
            'return': win32con.VK_RETURN,
            'shift': win32con.VK_SHIFT,
            'ctrl': win32con.VK_CONTROL,
            'control': win32con.VK_CONTROL,
            'alt': win32con.VK_MENU,
            'pause': win32con.VK_PAUSE,
            'capslock': win32con.VK_CAPITAL,
            'escape': win32con.VK_ESCAPE,
            'esc': win32con.VK_ESCAPE,
            'space': win32con.VK_SPACE,
            'pageup': win32con.VK_PRIOR,
            'pagedown': win32con.VK_NEXT,
            'end': win32con.VK_END,
            'home': win32con.VK_HOME,
            'left': win32con.VK_LEFT,
            'up': win32con.VK_UP,
            'right': win32con.VK_RIGHT,
            'down': win32con.VK_DOWN,
            'printscreen': win32con.VK_SNAPSHOT,
            'insert': win32con.VK_INSERT,
            'delete': win32con.VK_DELETE,
            'del': win32con.VK_DELETE,
            'f1': win32con.VK_F1,
            'f2': win32con.VK_F2,
            'f3': win32con.VK_F3,
            'f4': win32con.VK_F4,
            'f5': win32con.VK_F5,
            'f6': win32con.VK_F6,
            'f7': win32con.VK_F7,
            'f8': win32con.VK_F8,
            'f9': win32con.VK_F9,
            'f10': win32con.VK_F10,
            'f11': win32con.VK_F11,
            'f12': win32con.VK_F12,
            'numlock': win32con.VK_NUMLOCK,
            'scrolllock': win32con.VK_SCROLL,
        }
        
        if key_lower in special_keys:
            return special_keys[key_lower]
            
        # 对于字母和数字，使用 VkKeyScan
        if len(key) == 1:
            try:
                # 使用 VkKeyScan 将字符转换为虚拟键码
                result = win32api.VkKeyScan(key)
                if result != -1:
                    # 低字节是虚拟键码
                    return result & 0xFF
            except:
                pass
                
            # 备用方法：对于大写字母
            if key.isalpha():
                return ord(key.upper())
                
            # 对于数字
            if key.isdigit():
                return ord(key)
                
        logging.warning(f"Could not map key: {key}")
        return None
        
    def _on_hotkey_pressed(self):
        """快捷键按下时的回调函数（在主线程中执行）"""
        logging.info("Hotkey pressed in main thread")
        
        try:
            # 直接调用粘贴操作
            self.app.paste_content()
        except Exception as e:
            logging.error(f"Error handling hotkey press: {e}")
            import traceback
            traceback.print_exc()
            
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
