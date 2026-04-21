#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
图标生成脚本
生成PasteMate的应用程序图标
"""

import os
import sys

def generate_simple_icon():
    """
    生成一个简单的图标文件提示
    注意：这个脚本只是提供信息，实际生成ICO文件需要额外的库
    """
    
    # 确保assets目录存在
    assets_dir = os.path.join(os.path.dirname(__file__), 'assets')
    os.makedirs(assets_dir, exist_ok=True)
    
    icon_path = os.path.join(assets_dir, 'icon.ico')
    
    print("=" * 60)
    print("PasteMate 图标生成说明")
    print("=" * 60)
    print()
    
    if os.path.exists(icon_path):
        print(f"✓ 图标文件已存在: {icon_path}")
    else:
        print("✗ 未找到图标文件")
        print()
        print("请按以下方式之一获取图标文件:")
        print()
        print("方法1: 使用已有的ICO文件")
        print(f"   将您的icon.ico文件复制到: {assets_dir}")
        print()
        print("方法2: 使用Pillow库生成简单图标")
        print("   安装Pillow: pip install Pillow")
        print("   然后运行此脚本的完整版本")
        print()
        print("方法3: 不使用自定义图标")
        print("   程序将使用系统默认图标")
        print()
        
    # 尝试使用Pillow生成图标（如果已安装）
    try:
        from PIL import Image, ImageDraw, ImageFont
        
        print("正在尝试使用Pillow生成图标...")
        
        # 创建一个简单的图标
        img = Image.new('RGB', (256, 256), color=(30, 144, 255))  # 道奇蓝背景
        draw = ImageDraw.Draw(img)
        
        # 绘制一个简单的"P"字母
        try:
            # 尝试使用系统字体
            font = ImageFont.truetype("arial.ttf", 180)
        except:
            # 使用默认字体
            font = ImageFont.load_default()
            
        # 计算文本位置
        text = "P"
        bbox = draw.textbbox((0, 0), text, font=font)
        text_width = bbox[2] - bbox[0]
        text_height = bbox[3] - bbox[1]
        
        x = (256 - text_width) // 2
        y = (256 - text_height) // 2 - 20  # 稍微上移
        
        # 绘制白色文字
        draw.text((x, y), text, fill=(255, 255, 255), font=font)
        
        # 保存为ICO
        img.save(icon_path, format='ICO', sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
        
        print(f"✓ 图标已生成: {icon_path}")
        
    except ImportError:
        print("提示: 安装Pillow库可自动生成图标")
        print("      pip install Pillow")
    except Exception as e:
        print(f"生成图标时出错: {e}")
        
    print()
    print("=" * 60)
    
if __name__ == '__main__':
    generate_simple_icon()
