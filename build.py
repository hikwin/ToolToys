#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
打包脚本 - 将ToolToys应用程序打包成exe文件
"""

import os
import sys
import subprocess
import shutil
from pathlib import Path

def build_exe():
    """使用PyInstaller打包应用程序"""
    
    # 获取当前目录
    current_dir = Path(__file__).parent
    main_py = current_dir / "main.py"
    
    if not main_py.exists():
        print("错误：找不到main.py文件")
        return False
    
    # PyInstaller命令参数
    cmd = [
        "pyinstaller",
        "--onefile",  # 打包成单个exe文件
        "--windowed",  # 不显示控制台窗口
        "--name=ToolToys",  # 指定exe文件名
        "--icon=icon.ico",  # 图标文件（如果存在）
        "--add-data=tools;tools",  # 包含tools目录
        "--add-data=toolbox.db;.",  # 包含数据库文件
        "--exclude-module=PyQt5",  # 排除PyQt5
        "--exclude-module=PySide2",  # 排除PySide2
        "--exclude-module=PySide6",  # 排除PySide6
        "--hidden-import=PyQt6.QtCore",
        "--hidden-import=PyQt6.QtGui", 
        "--hidden-import=PyQt6.QtWidgets",
        "--hidden-import=win32com.client",
        "--hidden-import=sqlite3",
        "--distpath=dist",  # 输出目录
        "--workpath=build",  # 临时文件目录
        "--specpath=.",  # spec文件位置
        str(main_py)
    ]
    
    # 如果没有图标文件，移除图标参数
    icon_path = current_dir / "icon.ico"
    if not icon_path.exists():
        cmd = [arg for arg in cmd if not arg.startswith("--icon")]
    
    print("开始打包...")
    print(f"执行命令: {' '.join(cmd)}")
    
    try:
        # 执行PyInstaller命令
        result = subprocess.run(cmd, cwd=current_dir, capture_output=True, text=True)
        
        if result.returncode == 0:
            print("\n打包成功！")
            print(f"可执行文件位置: {current_dir / 'dist' / 'ToolToys.exe'}")
            
            # 检查生成的文件
            exe_path = current_dir / "dist" / "ToolToys.exe"
            if exe_path.exists():
                file_size = exe_path.stat().st_size / (1024 * 1024)  # MB
                print(f"文件大小: {file_size:.2f} MB")
            
            return True
        else:
            print("\n打包失败！")
            print("错误信息:")
            print(result.stderr)
            return False
            
    except Exception as e:
        print(f"打包过程中发生错误: {e}")
        return False

def clean_build():
    """清理构建文件"""
    current_dir = Path(__file__).parent
    
    # 要清理的目录和文件
    clean_paths = [
        current_dir / "build",
        current_dir / "dist", 
        current_dir / "ToolToys.spec",
        current_dir / "__pycache__"
    ]
    
    for path in clean_paths:
        if path.exists():
            if path.is_dir():
                shutil.rmtree(path)
                print(f"已删除目录: {path}")
            else:
                path.unlink()
                print(f"已删除文件: {path}")

if __name__ == "__main__":
    print("ToolToys 打包工具")
    print("=" * 50)
    
    # 检查参数
    if len(sys.argv) > 1 and sys.argv[1] == "clean":
        print("清理构建文件...")
        clean_build()
        print("清理完成！")
    else:
        # 开始打包
        success = build_exe()
        
        if success:
            print("\n打包完成！可以在dist目录中找到ToolToys.exe文件。")
        else:
            print("\n打包失败，请检查错误信息。")
            sys.exit(1)