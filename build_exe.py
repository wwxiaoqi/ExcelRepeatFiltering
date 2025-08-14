#!/usr/bin/env python3
"""
构建可执行文件的脚本
"""
import os
import sys
import subprocess
import shutil

def build_executable():
    """构建可执行文件"""
    print("开始构建可执行文件...")
    
    if not os.path.exists('gui_app.py'):
        print("错误: gui_app.py 文件不存在")
        return False
    
    # 清理旧的构建文件
    shutil.rmtree('build', ignore_errors=True)
    shutil.rmtree('dist', ignore_errors=True)
    
    # PyInstaller 命令
    cmd = [
        'pyinstaller',
        '--onefile',
        '--windowed',
        '--name', 'ExcelProcessor',
        '--icon', 'icon.ico',
        '--add-data', 'icon.ico:.',  # Linux/macOS 用冒号 (:), Windows 用分号 (;)
        # '--add-data', 'icon.svg:.',
        '--hidden-import', 'pandas',
        '--hidden-import', 'openpyxl',
        '--hidden-import', 'configparser',
        '--collect-all', 'tkinter',
        '--collect-all', 'tkinterdnd2',
        '--collect-all', 'xlrd',
        '--paths', os.path.dirname(sys.executable),  # 确保使用虚拟环境的 Python
        '--clean',  # 避免缓存问题
        'gui_app.py'
    ]
    
    # 根据操作系统调整路径分隔符
    if sys.platform.startswith('win'):
        # Windows 使用分号
        for i, item in enumerate(cmd):
            if item == '--add-data':
                cmd[i+1] = cmd[i+1].replace(':', ';')
    
    try:
        subprocess.run(cmd, check=True)
        print("构建成功!")
        print(f"可执行文件位置: {os.path.abspath('dist/ExcelProcessor.exe')}")
        return True
    except subprocess.CalledProcessError as e:
        print("构建失败:", e)
        return False


if __name__ == "__main__":
    print("=== Excel出入记录统计工具 构建脚本 ===")
    print()
    
    # 检查依赖
    try:
        import tkinter
        import pandas
        import openpyxl
        import configparser
    except ImportError as e:
        print(f"缺少依赖: {e}")
        print("请先运行: pip install -r requirements.txt")
        sys.exit(1)
    
    # 检查tkinterdnd2（可选）
    try:
        import tkinterdnd2
        print("已安装 tkinterdnd2，支持拖放功能")
    except ImportError:
        print("警告: 未安装 tkinterdnd2，拖放功能将不可用")
        print("如需拖放功能，请运行: pip install tkinterdnd2")
    
    # 构建可执行文件
    success = build_executable()
    
    if success:
        print()
        print("=== 构建完成 ===")
        print("可执行文件位于: dist/ExcelProcessor.exe")
    else:
        print("=== 构建失败 ===")
        sys.exit(1)