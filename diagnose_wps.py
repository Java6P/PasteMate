#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
诊断WPS窗口检测问题
"""

import sys
import io
import time

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

print("=" * 60)
print("WPS 窗口检测诊断工具")
print("=" * 60)
print("")
print("使用方法:")
print("1. 打开 WPS 文字/表格/演示")
print("2. 确保 WPS 窗口是打开的（可以不是活动窗口）")
print("3. 按 Enter 键开始诊断")
print("4. 在接下来的 5 秒内，切换到 WPS 窗口")
print("")
print("=" * 60)
input("按 Enter 键开始诊断...")

print("")
print("请在 5 秒内切换到 WPS 窗口...")
for i in range(5, 0, -1):
    print(f"  {i} 秒...")
    time.sleep(1)

print("")
print("正在检测当前活动窗口...")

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
    
    print("")
    print("当前活动窗口信息:")
    print(f"  窗口句柄: {hwnd}")
    print(f"  窗口标题: '{window_title}'")
    print(f"  窗口类名: '{window_class}'")
    print(f"  进程ID: {process_id}")
    print(f"  进程名: '{process_name}'")
    print(f"  进程路径: '{process_path}'")
    
    print("")
    print("=" * 60)
    print("当前配置的 WPS 识别规则:")
    print("=" * 60)
    print("  进程名列表:")
    print("    - WPS.EXE, wps.exe")
    print("    - WPSWP.EXE, wpswp.exe")
    print("    - WPSOffice.exe, wpsoffice.exe")
    print("    - et.exe, ET.EXE (WPS表格)")
    print("    - wpp.exe, WPP.EXE (WPS演示)")
    print("")
    print("  窗口类名列表:")
    print("    - WPSWP")
    print("    - AfxFrameOrView")
    print("    - AfxFrameOrView140su")
    print("    - AfxFrameOrView140")
    print("    - #32770")
    print("    - WPS")
    print("")
    print("  窗口标题列表:")
    print("    - WPS文字")
    print("    - WPS Office")
    print("    - WPS")
    print("    - WPS表格")
    print("    - WPS演示")
    
    print("")
    print("=" * 60)
    print("检测结果分析:")
    print("=" * 60)
    
    matched = False
    match_reasons = []
    
    process_names = [
        'WPS.EXE', 'wps.exe', 
        'WPSWP.EXE', 'wpswp.exe',
        'WPSOffice.exe', 'wpsoffice.exe',
        'WPS.exe', 'Wps.exe',
        'et.exe', 'ET.EXE',
        'wpp.exe', 'WPP.EXE'
    ]
    
    process_name_lower = process_name.lower()
    for target in process_names:
        target_lower = target.lower()
        if target_lower == process_name_lower:
            print(f"  [匹配成功] 进程名匹配: '{process_name}'")
            matched = True
            match_reasons.append(f"进程名匹配: {process_name}")
            break
        if target_lower in process_name_lower:
            print(f"  [匹配成功] 进程名部分匹配: '{process_name}' 包含 '{target_lower}'")
            matched = True
            match_reasons.append(f"进程名部分匹配: {process_name}")
            break
    
    class_names = [
        'WPSWP', 
        'AfxFrameOrView',
        'AfxFrameOrView140su',
        'AfxFrameOrView140',
        '#32770',
        'WPS'
    ]
    
    window_class_lower = window_class.lower()
    for target in class_names:
        target_lower = target.lower()
        if target_lower == window_class_lower:
            print(f"  [匹配成功] 窗口类名匹配: '{window_class}'")
            matched = True
            match_reasons.append(f"窗口类名匹配: {window_class}")
            break
        if target_lower in window_class_lower:
            print(f"  [匹配成功] 窗口类名部分匹配: '{window_class}' 包含 '{target_lower}'")
            matched = True
            match_reasons.append(f"窗口类名部分匹配: {window_class}")
            break
    
    window_titles = [
        'WPS文字', 
        'WPS Office',
        'WPS',
        'WPS表格',
        'WPS演示'
    ]
    
    window_title_lower = window_title.lower()
    for target in window_titles:
        target_lower = target.lower()
        if target_lower in window_title_lower:
            print(f"  [匹配成功] 窗口标题部分匹配: '{window_title}' 包含 '{target_lower}'")
            matched = True
            match_reasons.append(f"窗口标题部分匹配: {window_title}")
            break
    
    if matched:
        print("")
        print("=" * 60)
        print("结论: 当前窗口可以被识别为 WPS 窗口")
        print("=" * 60)
        print("")
        print("匹配原因:")
        for reason in match_reasons:
            print(f"  - {reason}")
        print("")
        print("如果仍然无法粘贴，请检查:")
        print("1. 确保 WPS 窗口是活动窗口")
        print("2. 确保快捷键没有被其他程序占用")
        print("3. 查看控制台是否有错误信息")
    else:
        print("")
        print("=" * 60)
        print("结论: 当前窗口无法被识别为 WPS 窗口")
        print("=" * 60)
        print("")
        print("可能的解决方案:")
        print("")
        print("1. 如果这确实是 WPS 窗口，请将以下信息反馈给开发者:")
        print(f"   进程名: {process_name}")
        print(f"   窗口类名: {window_class}")
        print(f"   窗口标题: {window_title}")
        print("")
        print("2. 开发者可以将这些信息添加到识别规则中")
        print("")
        print("3. 请确保你在 5 秒倒计时结束时确实切换到了 WPS 窗口")
    
    print("")
    print("=" * 60)
    print("诊断完成")
    print("=" * 60)
    
except Exception as e:
    print(f"ERROR: {e}")
    import traceback
    traceback.print_exc()
    sys.exit(1)
