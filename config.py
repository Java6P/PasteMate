#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
配置管理器
管理应用程序的配置设置
"""

import json
import os
from pathlib import Path


class ConfigManager:
    """配置管理器类"""
    
    def __init__(self, config_file=None):
        """
        初始化配置管理器
        
        Args:
            config_file: 配置文件路径，如果为None则使用默认路径
        """
        if config_file is None:
            # 使用用户目录下的配置文件
            self.config_file = Path.home() / '.pastemate' / 'config.json'
        else:
            self.config_file = Path(config_file)
            
        # 确保配置目录存在
        self.config_file.parent.mkdir(parents=True, exist_ok=True)
        
        # 默认配置
        self.default_config = {
            'hotkey': 'ctrl+alt+v',
            'plain_text_mode': False,
            'auto_start': False,
            'minimize_to_tray': True,
            'settings': {
                'keep_code_highlight': True,
                'convert_formulas': True,
                'keep_citations': True,
                'parse_tables': True
            }
        }
        
        # 加载配置
        self.config = self._load_config()
        
    def _load_config(self):
        """加载配置文件"""
        if self.config_file.exists():
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    user_config = json.load(f)
                    # 合并默认配置和用户配置
                    return self._merge_config(self.default_config, user_config)
            except (json.JSONDecodeError, IOError) as e:
                print(f"Error loading config file: {e}")
                return self.default_config.copy()
        else:
            # 创建默认配置文件
            self._save_config(self.default_config)
            return self.default_config.copy()
            
    def _save_config(self, config):
        """保存配置到文件"""
        try:
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(config, f, indent=2, ensure_ascii=False)
            return True
        except IOError as e:
            print(f"Error saving config file: {e}")
            return False
            
    def _merge_config(self, default, user):
        """递归合并配置"""
        result = default.copy()
        for key, value in user.items():
            if key in result and isinstance(result[key], dict) and isinstance(value, dict):
                result[key] = self._merge_config(result[key], value)
            else:
                result[key] = value
        return result
        
    def get(self, key, default=None):
        """
        获取配置值
        
        Args:
            key: 配置键，可以使用点号表示嵌套路径，如 'settings.keep_code_highlight'
            default: 默认值
            
        Returns:
            配置值
        """
        keys = key.split('.')
        value = self.config
        
        for k in keys:
            if isinstance(value, dict) and k in value:
                value = value[k]
            else:
                return default
                
        return value
        
    def set(self, key, value):
        """
        设置配置值
        
        Args:
            key: 配置键，可以使用点号表示嵌套路径
            value: 配置值
            
        Returns:
            是否成功
        """
        keys = key.split('.')
        config_ref = self.config
        
        # 导航到嵌套位置
        for k in keys[:-1]:
            if k not in config_ref:
                config_ref[k] = {}
            config_ref = config_ref[k]
            
        # 设置值
        config_ref[keys[-1]] = value
        
        # 保存到文件
        return self._save_config(self.config)
        
    def get_all(self):
        """获取所有配置"""
        return self.config.copy()
        
    def reset_to_default(self):
        """重置为默认配置"""
        self.config = self.default_config.copy()
        return self._save_config(self.config)
