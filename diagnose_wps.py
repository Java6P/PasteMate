#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
诊断WPS窗口检测问题
"""

import sys
import io

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

print("=" * 60)
print("WPS 窗口检测诊断工具")
print("=" * 60)
print("请确保 WPS 文字窗口处于活动状态，然后按 Enter 键继续...")
input()

print("\n正在检测当前活动窗口...")

try:
    import win32gui
    import win32process
    import psutil
    
    hwnd = win32gui.GetForegroundWindow()
    
    if not hwnd:
        print("ERROR: 无法获取前台窗口句柄")
        sys.exit(1)
    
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
    
    print("\n当前活动窗口信息:")
    print(f"  窗口句柄: {hwnd}")
    print(f"  窗口标题: '{window_title}'")
    print(f"  窗口类名: '{window_class}'")
    print(f"  进程ID: {process_id}")
    print(f"  进程名: '{process_name}'")
    print(f"  进程路径: '{process_path}'")
    
    print("\n" + "=" * 60)
    print("当前配置的 WPS 识别规则:")
    print("=" * 60)
    print("  进程名列表: ['WPS.EXE', 'wps.exe', 'WPSWP.EXE', 'wpswp.exe']")
    print("  窗口标题列表: ['WPS文字', '- WPS文字']")
    print("  窗口类名列表: ['WPSWP']")
    
    print("\n" + "=" * 60)
    print("检测结果分析:")
    print("=" * 60)
    
    matched = False
    
    process_names = ['WPS.EXE', 'wps.exe', 'WPSWP.EXE', 'wpswp.exe']
    if process_name.lower() in [p.lower() for p in process_names]:
        print("  ✓ 进程名匹配成功!")
        matched = True
    else:
        print(f"  ✗ 进程名不匹配 (当前: {process_name})")
        print(f"    提示: 可能需要添加新的进程名到识别规则中")
    
    class_names = ['WPSWP']
    window_class_lower = window_class.lower()
    class_match = any(c.lower() in window_class_lower for c in class_names)
    if class_match:
        print("  ✓ 窗口类名匹配成功!")
        matched = True
    else:
        print(f"  ✗ 窗口类名不匹配 (当前: {window_class})")
        print(f"    提示: 可能需要添加新的窗口类名到识别规则中")
    
    window_titles = ['WPS文字', '- WPS文字']
    title_match = any(t.lower() in window_title.lower() for t in window_titles)
    if title_match:
        print("  ✓ 窗口标题匹配成功!")
        matched = True
    else:
        print(f"  ✗ 窗口标题不匹配 (当前: {window_title})")
        print(f"    提示: 可能需要添加新的窗口标题到识别规则中")
    
    if matched:
        print("\n✓ 恭喜! 当前窗口可以被识别为 WPS 窗口")
    else:
        print("\n✗ 当前窗口无法被识别为 WPS 窗口")
        print("\n请将以上信息反馈给开发者，以便修复 WPS 识别问题。")
        print("\n可能的解决方案:")
        print("1. 将新的进程名添加到识别规则中")
        print("2. 将新的窗口类名添加到识别规则中")
        print("3. 将新的窗口标题添加到识别规则中")
    
    print("\n" + "=" * 60)
    print("诊断完成")
    print("=" * 60)
    
except Exception as e:
    print(f"ERROR: {e}")
    import traceback
    traceback.print_exc()
    sys.exit(1)
