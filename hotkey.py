#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
全局快捷键管理器
使用 ctypes 直接调用 Windows API，确保可靠性
"""

import ctypes
from ctypes import wintypes
import logging
from threading import Thread
from PyQt5.QtCore import QObject, pyqtSignal


try:
    wintypes.HCURSOR
except AttributeError:
    wintypes.HCURSOR = wintypes.HANDLE

try:
    wintypes.HICON
except AttributeError:
    wintypes.HICON = wintypes.HANDLE

try:
    wintypes.HBRUSH
except AttributeError:
    wintypes.HBRUSH = wintypes.HANDLE

try:
    wintypes.HMENU
except AttributeError:
    wintypes.HMENU = wintypes.HANDLE

try:
    wintypes.HINSTANCE
except AttributeError:
    wintypes.HINSTANCE = wintypes.HANDLE

try:
    wintypes.HMODULE
except AttributeError:
    wintypes.HMODULE = wintypes.HANDLE


# Windows API 常量
WM_HOTKEY = 0x0312
MOD_ALT = 0x0001
MOD_CONTROL = 0x0002
MOD_SHIFT = 0x0004
MOD_WIN = 0x0008
MOD_NOREPEAT = 0x4000

# 虚拟键码
VK_BACK = 0x08
VK_TAB = 0x09
VK_RETURN = 0x0D
VK_SHIFT = 0x10
VK_CONTROL = 0x11
VK_MENU = 0x12
VK_PAUSE = 0x13
VK_CAPITAL = 0x14
VK_ESCAPE = 0x1B
VK_SPACE = 0x20
VK_PRIOR = 0x21
VK_NEXT = 0x22
VK_END = 0x23
VK_HOME = 0x24
VK_LEFT = 0x25
VK_UP = 0x26
VK_RIGHT = 0x27
VK_DOWN = 0x28
VK_SNAPSHOT = 0x2C
VK_INSERT = 0x2D
VK_DELETE = 0x2E
VK_F1 = 0x70
VK_F2 = 0x71
VK_F3 = 0x72
VK_F4 = 0x73
VK_F5 = 0x74
VK_F6 = 0x75
VK_F7 = 0x76
VK_F8 = 0x77
VK_F9 = 0x78
VK_F10 = 0x79
VK_F11 = 0x7A
VK_F12 = 0x7B
VK_NUMLOCK = 0x90
VK_SCROLL = 0x91
VK_LWIN = 0x5B
VK_RWIN = 0x5C


# 定义 Windows API 函数
user32 = ctypes.windll.user32
kernel32 = ctypes.windll.kernel32

# 函数原型
user32.RegisterHotKey.argtypes = [wintypes.HWND, ctypes.c_int, wintypes.UINT, wintypes.UINT]
user32.RegisterHotKey.restype = wintypes.BOOL

user32.UnregisterHotKey.argtypes = [wintypes.HWND, ctypes.c_int]
user32.UnregisterHotKey.restype = wintypes.BOOL

user32.GetMessageW.argtypes = [ctypes.POINTER(wintypes.MSG), wintypes.HWND, wintypes.UINT, wintypes.UINT]
user32.GetMessageW.restype = wintypes.BOOL

user32.TranslateMessage.argtypes = [ctypes.POINTER(wintypes.MSG)]
user32.TranslateMessage.restype = wintypes.BOOL

user32.DispatchMessageW.argtypes = [ctypes.POINTER(wintypes.MSG)]
user32.DispatchMessageW.restype = wintypes.LPARAM

user32.PeekMessageW.argtypes = [ctypes.POINTER(wintypes.MSG), wintypes.HWND, wintypes.UINT, wintypes.UINT, wintypes.UINT]
user32.PeekMessageW.restype = wintypes.BOOL

user32.DefWindowProcW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.DefWindowProcW.restype = wintypes.LPARAM

kernel32.GetModuleHandleW.argtypes = [wintypes.LPCWSTR]
kernel32.GetModuleHandleW.restype = wintypes.HMODULE

# WNDCLASS 结构
class WNDCLASSW(ctypes.Structure):
    _fields_ = [
        ("style", wintypes.UINT),
        ("lpfnWndProc", ctypes.CFUNCTYPE(wintypes.LPARAM, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)),
        ("cbClsExtra", ctypes.c_int),
        ("cbWndExtra", ctypes.c_int),
        ("hInstance", wintypes.HINSTANCE),
        ("hIcon", wintypes.HICON),
        ("hCursor", wintypes.HCURSOR),
        ("hbrBackground", wintypes.HBRUSH),
        ("lpszMenuName", wintypes.LPCWSTR),
        ("lpszClassName", wintypes.LPCWSTR),
    ]

user32.RegisterClassW.argtypes = [ctypes.POINTER(WNDCLASSW)]
user32.RegisterClassW.restype = wintypes.ATOM

user32.CreateWindowExW.argtypes = [
    wintypes.DWORD, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD,
    ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
    wintypes.HWND, wintypes.HMENU, wintypes.HINSTANCE, wintypes.LPVOID
]
user32.CreateWindowExW.restype = wintypes.HWND

user32.DestroyWindow.argtypes = [wintypes.HWND]
user32.DestroyWindow.restype = wintypes.BOOL

PM_REMOVE = 0x0001


class HotkeySignals(QObject):
    """快捷键信号类，用于跨线程通信"""
    hotkey_pressed = pyqtSignal()


class HotkeyManager:
    """全局快捷键管理器类"""
    
    # 修饰键映射
    MODIFIER_MAP = {
        'ctrl': MOD_CONTROL,
        'control': MOD_CONTROL,
        'alt': MOD_ALT,
        'shift': MOD_SHIFT,
        'win': MOD_WIN,
        'windows': MOD_WIN,
    }
    
    # 特殊键虚拟键码映射
    SPECIAL_KEYS = {
        'backspace': VK_BACK,
        'tab': VK_TAB,
        'enter': VK_RETURN,
        'return': VK_RETURN,
        'shift': VK_SHIFT,
        'ctrl': VK_CONTROL,
        'control': VK_CONTROL,
        'alt': VK_MENU,
        'pause': VK_PAUSE,
        'capslock': VK_CAPITAL,
        'escape': VK_ESCAPE,
        'esc': VK_ESCAPE,
        'space': VK_SPACE,
        'pageup': VK_PRIOR,
        'pagedown': VK_NEXT,
        'end': VK_END,
        'home': VK_HOME,
        'left': VK_LEFT,
        'up': VK_UP,
        'right': VK_RIGHT,
        'down': VK_DOWN,
        'printscreen': VK_SNAPSHOT,
        'insert': VK_INSERT,
        'delete': VK_DELETE,
        'del': VK_DELETE,
        'f1': VK_F1,
        'f2': VK_F2,
        'f3': VK_F3,
        'f4': VK_F4,
        'f5': VK_F5,
        'f6': VK_F6,
        'f7': VK_F7,
        'f8': VK_F8,
        'f9': VK_F9,
        'f10': VK_F10,
        'f11': VK_F11,
        'f12': VK_F12,
        'numlock': VK_NUMLOCK,
        'scrolllock': VK_SCROLL,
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
            
            # 启动监听线程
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
        self._modifiers = modifiers
        self._vk = vk
        
        def listener_loop():
            """消息循环函数"""
            try:
                # 获取模块句柄
                hInstance = kernel32.GetModuleHandleW(None)
                
                # 定义窗口过程
                def wndproc(hwnd, msg, wparam, lparam):
                    if msg == WM_HOTKEY:
                        if wparam == self.hotkey_id:
                            # 快捷键被触发
                            logging.info("Hotkey detected in message loop")
                            self.signals.hotkey_pressed.emit()
                    return user32.DefWindowProcW(hwnd, msg, wparam, lparam)
                
                # 创建 WNDCLASS
                wc = WNDCLASSW()
                wc.style = 0
                wc.lpfnWndProc = ctypes.CFUNCTYPE(
                    wintypes.LPARAM, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
                )(wndproc)
                wc.cbClsExtra = 0
                wc.cbWndExtra = 0
                wc.hInstance = hInstance
                wc.hIcon = None
                wc.hCursor = None
                wc.hbrBackground = None
                wc.lpszMenuName = None
                wc.lpszClassName = f"PasteMateHotkey_{id(self)}"
                
                # 注册窗口类
                class_atom = user32.RegisterClassW(ctypes.byref(wc))
                
                if not class_atom:
                    logging.error("Failed to register window class")
                    return
                    
                # 创建窗口
                self.hwnd = user32.CreateWindowExW(
                    0,                          # dwExStyle
                    wc.lpszClassName,           # lpClassName
                    "PasteMateHotkeyWindow",    # lpWindowName
                    0,                          # dwStyle
                    0, 0, 0, 0,                 # x, y, nWidth, nHeight
                    None,                       # hWndParent
                    None,                       # hMenu
                    hInstance,                  # hInstance
                    None                        # lpParam
                )
                
                if not self.hwnd:
                    logging.error("Failed to create window")
                    return
                    
                # 注册快捷键
                # 添加 MOD_NOREPEAT 防止重复触发
                success = user32.RegisterHotKey(
                    self.hwnd,
                    self.hotkey_id,
                    modifiers | MOD_NOREPEAT,
                    vk
                )
                
                if not success:
                    error_code = kernel32.GetLastError()
                    logging.error(f"Failed to register hotkey. Error code: {error_code}")
                    logging.error("The hotkey might be already in use by another application.")
                    return
                    
                logging.info("Hotkey registered successfully, entering message loop")
                
                # 消息循环
                msg = wintypes.MSG()
                while self.is_listening:
                    # 检查消息
                    ret = user32.PeekMessageW(
                        ctypes.byref(msg),
                        self.hwnd,
                        0, 0,
                        PM_REMOVE
                    )
                    
                    if ret:
                        user32.TranslateMessage(ctypes.byref(msg))
                        user32.DispatchMessageW(ctypes.byref(msg))
                    else:
                        # 没有消息时短暂休眠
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
                        user32.UnregisterHotKey(self.hwnd, self.hotkey_id)
                        user32.DestroyWindow(self.hwnd)
                        self.hwnd = None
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
        
        Args:
            key: 键名字符串
            
        Returns:
            虚拟键码，或 None
        """
        key_lower = key.lower()
        
        # 检查特殊键
        if key_lower in self.SPECIAL_KEYS:
            return self.SPECIAL_KEYS[key_lower]
            
        # 对于字母和数字
        if len(key) == 1:
            # 字母：返回大写字母的ASCII码
            if key.isalpha():
                return ord(key.upper())
            # 数字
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
