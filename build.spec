# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller打包配置文件
用于将PasteMate打包为单个exe文件
"""

import sys
import os
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

# 收集隐藏导入
hiddenimports = [
    'win32api',
    'win32con',
    'win32gui',
    'win32clipboard',
    'win32process',
    'win32com.client',
    'pythoncom',
    'pywintypes',
    'PyQt5',
    'PyQt5.QtCore',
    'PyQt5.QtGui',
    'PyQt5.QtWidgets',
    'pynput',
    'pynput.keyboard',
    'markdown',
    'markdown.extensions',
    'markdown.extensions.extra',
    'markdown.extensions.tables',
    'markdown.extensions.codehilite',
    'markdown.extensions.toc',
    'bs4',
    'bs4.builder',
    'bs4.builder._html5lib',
    'bs4.builder._lxml',
    'pygments',
    'pygments.lexers',
    'pygments.formatters',
    'pylatexenc',
    'pylatexenc.latex2text',
    'psutil',
]

# 收集数据文件
datas = []

# 如果有图标文件，添加到数据文件
icon_path = os.path.join('assets', 'icon.ico')
if os.path.exists(icon_path):
    datas.append((icon_path, 'assets'))

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'tkinter',
        'matplotlib',
        'numpy',
        'pandas',
        'scipy',
        'PIL',
        'cv2',
        'torch',
        'tensorflow',
        'unittest',
        'test',
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=None,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=None)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='PasteMate',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,  # 使用UPX压缩
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,  # 不显示控制台窗口
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='assets/icon.ico' if os.path.exists('assets/icon.ico') else None,
)
