#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
系统托盘管理器
管理系统托盘图标、菜单和交互
"""

import os
from PyQt5.QtWidgets import QSystemTrayIcon, QMenu, QAction, QApplication
from PyQt5.QtGui import QIcon
from PyQt5.QtCore import Qt


class TrayManager:
    """系统托盘管理器类"""
    
    def __init__(self, app):
        """
        初始化系统托盘管理器
        
        Args:
            app: PasteMateApp实例
        """
        self.app = app
        self.tray_icon = None
        self.tray_menu = None
        
        # 创建托盘图标
        self._create_tray_icon()
        
    def _create_tray_icon(self):
        """创建系统托盘图标"""
        # 创建图标（使用默认图标，实际项目中应该使用自定义图标）
        # 这里使用Qt的标准图标作为临时方案
        self.tray_icon = QSystemTrayIcon()
        
        # 设置图标 - 尝试使用自定义图标，如果没有则使用系统默认
        icon_path = os.path.join(os.path.dirname(__file__), 'assets', 'icon.ico')
        if os.path.exists(icon_path):
            self.tray_icon.setIcon(QIcon(icon_path))
        else:
            # 使用Qt自带的信息图标作为默认
            self.tray_icon.setIcon(QApplication.style().standardIcon(
                QApplication.style().SP_ComputerIcon
            ))
            
        # 创建托盘菜单
        self._create_tray_menu()
        
        # 设置提示信息
        self.tray_icon.setToolTip("PasteMate - AI内容粘贴修复工具")
        
        # 连接点击事件
        self.tray_icon.activated.connect(self._on_tray_activated)
        
    def _create_tray_menu(self):
        """创建托盘右键菜单"""
        self.tray_menu = QMenu()
        
        # 粘贴操作
        paste_action = QAction("立即粘贴 (Ctrl+Alt+V)", self.tray_menu)
        paste_action.triggered.connect(self.app.paste_content)
        self.tray_menu.addAction(paste_action)
        
        self.tray_menu.addSeparator()
        
        # 纯文本模式切换
        self.plain_text_action = QAction("纯文本模式", self.tray_menu)
        self.plain_text_action.setCheckable(True)
        self.plain_text_action.setChecked(self.app.plain_text_mode)
        self.plain_text_action.triggered.connect(self._toggle_plain_text_mode)
        self.tray_menu.addAction(self.plain_text_action)
        
        self.tray_menu.addSeparator()
        
        # 关于
        about_action = QAction("关于 PasteMate", self.tray_menu)
        about_action.triggered.connect(self._show_about)
        self.tray_menu.addAction(about_action)
        
        # 退出
        quit_action = QAction("退出", self.tray_menu)
        quit_action.triggered.connect(self.app.quit)
        self.tray_menu.addAction(quit_action)
        
        # 将菜单设置到托盘图标
        self.tray_icon.setContextMenu(self.tray_menu)
        
    def _on_tray_activated(self, reason):
        """
        处理托盘图标点击事件
        
        Args:
            reason: 点击原因
        """
        if reason == QSystemTrayIcon.Trigger:  # 左键点击
            # 左键点击也可以触发粘贴操作，或者显示菜单
            pass
        elif reason == QSystemTrayIcon.DoubleClick:  # 双击
            # 双击可以显示主窗口（如果有的话）
            pass
            
    def _toggle_plain_text_mode(self, checked):
        """
        切换纯文本模式
        
        Args:
            checked: 是否选中
        """
        self.app.toggle_plain_text_mode(checked)
        
    def _show_about(self):
        """显示关于对话框"""
        from PyQt5.QtWidgets import QMessageBox
        
        QMessageBox.about(
            None,
            "关于 PasteMate",
            """
            <h2>PasteMate</h2>
            <p>AI内容粘贴修复工具</p>
            <p>版本: 1.0.0</p>
            <p>功能：</p>
            <ul>
                <li>自动修复AI输出内容粘贴到Office软件中的格式问题</li>
                <li>支持Word、WPS文字、Excel</li>
                <li>自动识别Markdown表格、公式、代码块</li>
                <li>保持文献引用[1]格式不变</li>
                <li>纯文本模式一键切换</li>
            </ul>
            <p>快捷键: Ctrl+Alt+V</p>
            """
        )
        
    def show(self):
        """显示托盘图标"""
        if self.tray_icon is not None:
            self.tray_icon.show()
            
    def hide(self):
        """隐藏托盘图标"""
        if self.tray_icon is not None:
            self.tray_icon.hide()
            
    def update_plain_text_menu(self, enabled):
        """
        更新纯文本模式菜单状态
        
        Args:
            enabled: 是否启用纯文本模式
        """
        if self.plain_text_action is not None:
            self.plain_text_action.setChecked(enabled)
