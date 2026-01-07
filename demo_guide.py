#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
合同提醒工具 - 快速入门指南
此脚本将引导用户了解系统的主要功能和使用流程
"""

import os
import time
import sys
from datetime import datetime, timedelta

class DemoGuide:
    def __init__(self):
        self.clear_screen()
        self.print_welcome()
        self.main_menu()
    
    def clear_screen(self):
        """清屏函数"""
        os.system('cls' if os.name == 'nt' else 'clear')
    
    def print_welcome(self):
        """打印欢迎信息"""
        print("=" * 60)
        print("          📅 合同提醒工具 - 快速入门指南         ")
        print("=" * 60)
        print("\n本指南将帮助您快速了解合同提醒工具的主要功能和使用流程。")
        print("\n按Enter键继续...")
        input()
    
    def slow_print(self, text, delay=0.05):
        """打字机效果打印文本"""
        for char in text:
            print(char, end='', flush=True)
            time.sleep(delay)
        print()
    
    def press_continue(self):
        """按任意键继续提示"""
        print("\n按Enter键继续...")
        input()
        self.clear_screen()
    
    def main_menu(self):
        """主菜单"""
        while True:
            print("=" * 60)
            print("          📋 功能演示菜单")
            print("=" * 60)
            print("1. 🚀 系统概述与主要功能")
            print("2. 📁 项目文件结构介绍")
            print("3. 🛠️  安装与配置指南")
            print("4. 📊 数据文件格式说明")
            print("5. 🖥️  使用流程演示")
            print("6. ⚙️  常见操作指南")
            print("7. ❓ 常见问题解答")
            print("0. 🚪 退出演示")
            print("=" * 60)
            
            choice = input("请选择要查看的内容 (0-7): ")
            
            if choice == '0':
                self.exit_demo()
            elif choice == '1':
                self.system_overview()
            elif choice == '2':
                self.file_structure()
            elif choice == '3':
                self.installation_guide()
            elif choice == '4':
                self.data_format()
            elif choice == '5':
                self.usage_demo()
            elif choice == '6':
                self.common_operations()
            elif choice == '7':
                self.faq()
            else:
                print("无效的选择，请重新输入。")
                time.sleep(1)
            
            self.clear_screen()
    
    def system_overview(self):
        """系统概述与主要功能"""
        self.clear_screen()
        print("=" * 60)
        print("          🚀 系统概述与主要功能")
        print("=" * 60)
        
        self.slow_print("合同提醒工具是一个专门用于门面租赁合同/租金到期提醒的应用程序，")
        self.slow_print("旨在帮助用户及时掌握即将到期的合同和租金信息，避免因遗漏导致的经济损失。\n")
        
        print("\n✨ 主要功能：")
        features = [
            "📅 从Excel文件中读取门面租赁合同与租金到期信息",
            "⚡ 根据用户指定的'提前提醒天数'在桌面弹出提醒窗口",
            "🔍 支持仅查看合同或仅查看租金，也可全部查看",
            "💾 支持导出当前提醒结果为新的Excel文件",
            "🚀 支持开机自启（注册表或启动文件夹两种方式）",
            "📋 支持右键复制单行数据到剪贴板",
            "📝 当'房租截止日期'为空时，自动以今天日期补全",
            "🔔 支持系统托盘通知（Windows 10+ 通知中心）",
            "📱 一键生成选中记录的提示信息并复制到剪贴板",
            "🧮 内置日期计算器，方便计算日期间隔"
        ]
        
        for feature in features:
            print(f"  • {feature}")
            time.sleep(0.3)
        
        self.press_continue()
    
    def file_structure(self):
        """项目文件结构介绍"""
        self.clear_screen()
        print("=" * 60)
        print("          📁 项目文件结构介绍")
        print("=" * 60)
        
        print("项目目录结构如下：\n")
        
        structure = [
            ("HeTong_tixingv1.6.py", "主程序文件，包含所有核心功能"),
            ("requirements.txt", "依赖包列表，用于安装所需的Python库"),
            ("README.md", "项目说明文档，详细介绍系统功能和使用方法"),
            ("start_tixing.bat", "批处理运行脚本，方便直接启动程序"),
            ("start_tixing_silent.vbs", "静默运行脚本，不显示命令窗口"),
            ("001.ICO", "程序图标文件"),
            ("房屋租赁合同.xlsx", "数据文件，存储合同和租金信息"),
            (".gitignore", "Git忽略文件配置")
        ]
        
        for file_name, description in structure:
            print(f"  • {file_name:<30} - {description}")
            time.sleep(0.2)
        
        self.press_continue()
    
    def installation_guide(self):
        """安装与配置指南"""
        self.clear_screen()
        print("=" * 60)
        print("          🛠️  安装与配置指南")
        print("=" * 60)
        
        print("\n📌 安装步骤：\n")
        
        steps = [
            "1. 确保您的计算机已安装Python 3.7或更高版本",
            "2. 打开命令提示符（CMD），进入项目目录",
            "3. 执行命令：pip install -r requirements.txt 安装所有依赖包",
            "4. 准备好数据文件：房屋租赁合同.xlsx"
        ]
        
        for step in steps:
            self.slow_print(step)
            time.sleep(0.5)
        
        print("\n📌 配置说明：")
        self.slow_print("• 数据文件需按照指定格式准备，确保包含所有必要字段")
        self.slow_print("• 首次运行程序会自动生成start_tixing.bat文件")
        self.slow_print("• 如需开机自启功能，可在程序界面中进行设置")
        
        self.press_continue()
    
    def data_format(self):
        """数据文件格式说明"""
        self.clear_screen()
        print("=" * 60)
        print("          📊 数据文件格式说明")
        print("=" * 60)
        
        print("\n房屋租赁合同.xlsx文件应包含以下字段：\n")
        
        fields = [
            ("类型", "合同或租金"),
            ("No.", "编号"),
            ("房屋编号", "房屋标识"),
            ("承租人", "租户姓名"),
            ("到期日期", "格式为YYYY-MM-DD"),
            ("距离天数", "自动计算"),
            ("月租金", "租金金额")
        ]
        
        print("字段名\t\t说明")
        print("---\t\t---")
        
        for field_name, description in fields:
            print(f"{field_name}\t\t{description}")
            time.sleep(0.2)
        
        print("\n📝 提示：")
        self.slow_print("• 日期格式请严格使用YYYY-MM-DD格式")
        self.slow_print("• 当'房租截止日期'为空时，系统会自动以今天日期补全")
        
        self.press_continue()
    
    def usage_demo(self):
        """使用流程演示"""
        self.clear_screen()
        print("=" * 60)
        print("          🖥️  使用流程演示")
        print("=" * 60)
        
        print("\n🚀 启动程序：\n")
        
        methods = [
            "1. 直接运行Python文件：\n   python HeTong_tixingv1.6.py",
            "2. 使用批处理文件：\n   双击start_tixing.bat",
            "3. 静默运行（无命令窗口）：\n   双击start_tixing_silent.vbs"
        ]
        
        for method in methods:
            self.slow_print(method)
            print()
            time.sleep(1)
        
        print("\n📊 主界面功能：\n")
        self.slow_print("• 调整提前提醒天数（默认7天）")
        self.slow_print("• 选择查看类型：全部/仅看合同/仅看租金")
        self.slow_print("• 查看即将到期的合同和租金信息")
        self.slow_print("• 导出提醒结果到Excel文件")
        self.slow_print("• 打开日期计算器")
        self.slow_print("• 设置开机自启")
        
        self.press_continue()
    
    def common_operations(self):
        """常见操作指南"""
        self.clear_screen()
        print("=" * 60)
        print("          ⚙️  常见操作指南")
        print("=" * 60)
        
        operations = [
            ("🔧 如何调整提醒天数？", "在主界面的下拉菜单中选择提前提醒天数（3天/7天/15天/30天）"),
            ("🔍 如何筛选查看内容？", "在主界面的查看类型选项中选择：全部/仅看合同/仅看租金"),
            ("💾 如何导出数据？", "点击'📥 导出结果'按钮，选择保存路径即可导出当前显示的数据"),
            ("📋 如何复制单条记录？", "在表格中右键点击要复制的记录，选择'复制当前行'"),
            ("🧮 如何使用日期计算器？", "点击'🧮 日期计算器'按钮，在弹出的窗口中使用日历控件计算日期间隔"),
            ("🚀 如何设置开机自启？", "点击'🚀 开机自启设置'按钮，选择注册表或启动文件夹方式")
        ]
        
        for question, answer in operations:
            print(f"{question}\n{answer}\n")
            time.sleep(0.8)
        
        self.press_continue()
    
    def faq(self):
        """常见问题解答"""
        self.clear_screen()
        print("=" * 60)
        print("          ❓ 常见问题解答")
        print("=" * 60)
        
        faqs = [
            ("❓ 程序启动时提示缺少模块怎么办？", "运行 pip install -r requirements.txt 安装所有必要的依赖包"),
            ("❓ Excel文件读取失败怎么办？", "检查文件格式是否正确，确保包含所有必要字段，且日期格式为YYYY-MM-DD"),
            ("❓ 开机自启设置失败怎么办？", "尝试使用管理员权限运行程序后再设置开机自启"),
            ("❓ 如何更新程序？", "直接替换HeTong_tixingv1.6.py文件即可，保留数据文件和配置文件"),
            ("❓ 系统托盘通知不显示怎么办？", "确保您的Windows版本是Windows 10或更高版本，且通知功能已开启")
        ]
        
        for question, answer in faqs:
            print(f"{question}\n{answer}\n")
            time.sleep(0.8)
        
        self.press_continue()
    
    def exit_demo(self):
        """退出演示"""
        self.clear_screen()
        self.slow_print("感谢使用合同提醒工具快速入门指南！")
        self.slow_print("祝您使用愉快！")
        time.sleep(1)
        sys.exit(0)

if __name__ == "__main__":
    demo = DemoGuide()