#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
窗口检测器
检测当前活动窗口的类型（Word、WPS、Excel等）
"""

import win32gui
import win32process
import win32api
import psutil
import logging


class WindowDetector:
    """窗口检测器类"""
    
    # 定义窗口类型和对应的识别特征
    WINDOW_TYPES = {
        'word': {
            'process_names': ['WINWORD.EXE', 'winword.exe'],
            'window_titles': ['Microsoft Word', '- Word'],
            'class_names': ['OpusApp']
        },
        'wps': {
            'process_names': ['WPS.EXE', 'wps.exe', 'WPSWP.EXE', 'wpswp.exe'],
            'window_titles': ['WPS文字', '- WPS文字'],
            'class_names': ['WPSWP']
        },
        'excel': {
            'process_names': ['EXCEL.EXE', 'excel.exe'],
            'window_titles': ['Microsoft Excel', '- Excel'],
            'class_names': ['XLMAIN']
        }
    }
    
    def __init__(self):
        """初始化窗口检测器"""
        pass
        
    def detect_current_window(self):
        """
        检测当前活动窗口的类型
        
        Returns:
            窗口类型字符串：'word', 'wps', 'excel' 或 None
        """
        try:
            # 获取前台窗口句柄
            hwnd = win32gui.GetForegroundWindow()
            
            if not hwnd:
                logging.warning("No foreground window found")
                return None
                
            # 获取窗口信息
            window_title = win32gui.GetWindowText(hwnd)
            window_class = win32gui.GetClassName(hwnd)
            
            # 获取进程ID和进程名
            _, process_id = win32process.GetWindowThreadProcessId(hwnd)
            
            try:
                process = psutil.Process(process_id)
                process_name = process.name()
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                process_name = ""
                
            logging.debug(f"Current window: title='{window_title}', class='{window_class}', process='{process_name}'")
            
            # 检测窗口类型
            return self._detect_window_type(window_title, window_class, process_name)
            
        except Exception as e:
            logging.error(f"Error detecting current window: {e}")
            return None
            
    def _detect_window_type(self, window_title, window_class, process_name):
        """
        根据窗口信息检测窗口类型
        
        Args:
            window_title: 窗口标题
            window_class: 窗口类名
            process_name: 进程名
            
        Returns:
            窗口类型字符串或 None
        """
        # 遍历所有窗口类型进行匹配
        for window_type, features in self.WINDOW_TYPES.items():
            # 检查进程名
            if self._match_process_name(process_name, features['process_names']):
                return window_type
                
            # 检查窗口类名
            if self._match_class_name(window_class, features['class_names']):
                return window_type
                
            # 检查窗口标题
            if self._match_window_title(window_title, features['window_titles']):
                return window_type
                
        # 没有匹配到任何已知类型
        return None
        
    def _match_process_name(self, process_name, target_names):
        """
        匹配进程名
        
        Args:
            process_name: 当前进程名
            target_names: 目标进程名列表
            
        Returns:
            是否匹配
        """
        process_name_lower = process_name.lower()
        for target in target_names:
            if target.lower() == process_name_lower:
                return True
        return False
        
    def _match_class_name(self, window_class, target_classes):
        """
        匹配窗口类名
        
        Args:
            window_class: 当前窗口类名
            target_classes: 目标窗口类名列表
            
        Returns:
            是否匹配
        """
        window_class_lower = window_class.lower()
        for target in target_classes:
            if target.lower() == window_class_lower:
                return True
            # 部分匹配
            if target.lower() in window_class_lower:
                return True
        return False
        
    def _match_window_title(self, window_title, target_titles):
        """
        匹配窗口标题
        
        Args:
            window_title: 当前窗口标题
            target_titles: 目标窗口标题列表
            
        Returns:
            是否匹配
        """
        window_title_lower = window_title.lower()
        for target in target_titles:
            if target.lower() in window_title_lower:
                return True
        return False
        
    def get_active_window_info(self):
        """
        获取当前活动窗口的详细信息
        
        Returns:
            包含窗口信息的字典
        """
        try:
            hwnd = win32gui.GetForegroundWindow()
            
            if not hwnd:
                return None
                
            window_title = win32gui.GetWindowText(hwnd)
            window_class = win32gui.GetClassName(hwnd)
            
            _, process_id = win32process.GetWindowThreadProcessId(hwnd)
            
            try:
                process = psutil.Process(process_id)
                process_name = process.name()
                process_path = process.exe()
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                process_name = ""
                process_path = ""
                
            # 检测窗口类型
            window_type = self._detect_window_type(window_title, window_class, process_name)
            
            return {
                'hwnd': hwnd,
                'title': window_title,
                'class': window_class,
                'process_id': process_id,
                'process_name': process_name,
                'process_path': process_path,
                'window_type': window_type
            }
            
        except Exception as e:
            logging.error(f"Error getting window info: {e}")
            return None
