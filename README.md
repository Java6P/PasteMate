# PasteMate - AI内容粘贴修复工具

自动修复AI输出内容粘贴到Office软件中的格式问题

## 功能特性

### ✨ 核心功能
- **智能识别**: 自动识别当前活动窗口是 Word、WPS 还是 Excel
- **格式转换**: 将AI输出的HTML富文本或Markdown格式转换为Office兼容格式
- **全局快捷键**: 按 `Ctrl+Alt+V` 一键粘贴，无需手动操作
- **系统托盘**: 常驻系统托盘，低资源占用，稳定运行

### 📊 格式支持
- **公式**: LaTeX公式转换为可编辑的Office公式对象（非图片）
- **代码块**: 保留语法高亮，支持多种编程语言
- **表格**: Markdown表格智能转换为Office表格，自动填入单元格
- **文献引用**: [1] 这类引用格式保持原样，不会变成脚注
- **混合内容**: 同时包含表格、公式、文字的内容一键正确呈现

### 🎯 一键洗白
- **纯文本模式**: 通过托盘菜单开启，剥离所有样式，只保留纯文本内容

## 安装要求

### 依赖项
- Python 3.8+
- PyQt5>=5.15.0
- pynput>=1.7.0
- pywin32>=300
- markdown>=3.4.0
- beautifulsoup4>=4.11.0
- pygments>=2.13.0
- pylatexenc>=2.10.0
- psutil>=5.9.0

### 安装依赖
```bash
pip install -r requirements.txt
```

## 使用方法

### 运行程序
```bash
python main.py
```

### 操作步骤
1. **启动程序**: 运行 `main.py`，程序会出现在系统托盘
2. **复制内容**: 从AI工具（如ChatGPT、Claude等）复制内容
3. **切换窗口**: 激活 Word、WPS 或 Excel 窗口
4. **触发粘贴**: 按下全局快捷键 `Ctrl+Alt+V`，或右键点击托盘图标选择"立即粘贴"

### 纯文本模式
- 右键点击系统托盘图标
- 勾选"纯文本模式"
- 再次粘贴时将只保留纯文本，剥离所有格式

## 项目结构

```
PasteMate/
├── main.py                 # 程序入口
├── config.py               # 配置管理
├── tray.py                 # 系统托盘管理
├── hotkey.py               # 全局快捷键管理
├── window_detector.py      # 窗口检测
├── clipboard_manager.py    # 剪贴板管理
├── content_processor.py    # 内容解析和转换
├── office_integration.py   # Office集成
├── generate_icon.py        # 图标生成工具
├── build.spec              # PyInstaller打包配置
├── requirements.txt        # 依赖列表
├── assets/                 # 资源文件目录
│   └── icon.ico            # 应用图标
└── README.md               # 项目说明
```

## 核心模块说明

### 1. 系统托盘 (tray.py)
- 常驻系统托盘，低资源占用
- 右键菜单：立即粘贴、纯文本模式切换、关于、退出
- 气泡通知提示操作结果

### 2. 全局快捷键 (hotkey.py)
- 使用 `pynput` 库监听全局键盘事件
- 默认快捷键：`Ctrl+Alt+V`
- 可在配置文件中自定义快捷键

### 3. 窗口检测 (window_detector.py)
- 检测当前活动窗口的进程名、窗口类名、窗口标题
- 支持识别：
  - Microsoft Word (WINWORD.EXE)
  - WPS文字 (WPS.EXE / WPSWP.EXE)
  - Microsoft Excel (EXCEL.EXE)

### 4. 剪贴板管理 (clipboard_manager.py)
- 使用 Windows API 访问剪贴板
- 支持多种格式：
  - CF_UNICODETEXT: Unicode文本
  - CF_HTML: HTML富文本
  - CF_RTF: 富文本格式

### 5. 内容处理器 (content_processor.py)
- **Markdown解析**: 解析标题、段落、列表、代码块、表格、公式
- **HTML解析**: 处理AI工具输出的HTML富文本
- **代码高亮**: 使用 `pygments` 库进行语法高亮
- **公式检测**: 识别行内公式 `$...$` 和块级公式 `$$...$$`

### 6. Office集成 (office_integration.py)
- **Word/WPS集成**:
  - 使用 COM 接口操作 Word 文档
  - 插入可编辑的公式对象
  - 保持 [1] 等引用格式不变
  - 插入带语法高亮的代码块
  - 创建格式化的表格

- **Excel集成**:
  - 使用 COM 接口操作 Excel 工作表
  - Markdown表格智能填充到单元格
  - 自动调整列宽

## 打包为独立EXE

### 方法1: 使用PyInstaller
```bash
# 安装PyInstaller
pip install pyinstaller

# 生成图标（可选）
python generate_icon.py

# 打包
pyinstaller build.spec
```

生成的EXE文件位于 `dist/PasteMate.exe`

### 方法2: 直接打包
```bash
pyinstaller --onefile --windowed --name=PasteMate --icon=assets/icon.ico main.py
```

## 配置说明

配置文件位于 `用户目录/.pastemate/config.json`

### 配置项
```json
{
    "hotkey": "ctrl+alt+v",
    "plain_text_mode": false,
    "auto_start": false,
    "minimize_to_tray": true,
    "settings": {
        "keep_code_highlight": true,
        "convert_formulas": true,
        "keep_citations": true,
        "parse_tables": true
    }
}
```

### 配置说明
- `hotkey`: 全局快捷键
- `plain_text_mode`: 是否默认开启纯文本模式
- `auto_start`: 是否开机自启（待实现）
- `keep_code_highlight`: 保留代码高亮
- `convert_formulas`: 转换公式为可编辑对象
- `keep_citations`: 保持引用格式 [1] 不变
- `parse_tables`: 解析Markdown表格

## 技术细节

### 性能优化
- 使用 `psutil` 轻量级进程检测
- 剪贴板访问优化，减少系统调用
- 延迟加载，按需导入模块
- 事件驱动架构，避免轮询

### 稳定性保障
- 异常捕获和日志记录
- COM对象正确释放
- 剪贴板访问同步
- 优雅退出机制

### 兼容性
- 支持 Windows 7/10/11
- 支持 Microsoft Office 2016+
- 支持 WPS Office 2019+
- Python 3.8+

## 常见问题

### Q1: 快捷键不响应？
A: 检查是否被其他程序占用，或尝试以管理员权限运行

### Q2: 公式无法转换？
A: 确保Office版本支持OMath对象（Office 2007+），部分WPS版本可能需要额外配置

### Q3: 代码高亮不显示？
A: 检查是否安装了 `pygments` 库，某些Office安全设置可能会阻止HTML内容

### Q4: Excel表格粘贴位置不对？
A: 确保在粘贴前选择了正确的起始单元格

## 更新日志

### v1.0.0 (2026-04-21)
- 初始版本发布
- 支持Word、WPS、Excel
- Markdown和HTML解析
- 公式转换
- 代码高亮
- 表格解析
- 纯文本模式
- 系统托盘
- 全局快捷键

## 许可证

MIT License

## 贡献

欢迎提交Issue和Pull Request！

## 联系方式

如有问题或建议，请通过以下方式联系：
- 提交GitHub Issue
- 发送邮件至开发者邮箱
