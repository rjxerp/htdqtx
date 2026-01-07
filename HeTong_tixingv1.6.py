# -*- coding: utf-8 -*-
"""
门面租赁合同/租金到期提醒工具 v1.6
作者：吾已 (lymin_li@qq.com)
设计日期：2025-08-02
"""

import pandas as pd
from datetime import datetime, timedelta, date
import os
import tkinter as tk
from tkinter import messagebox, ttk, filedialog
import winreg as reg
import winshell
from win32com.client import Dispatch
from plyer import notification
from PIL import Image, ImageTk

# --------------------------------------------------
# 日期计算器（样式与主窗口保持一致，图标已添加）
# --------------------------------------------------
try:
    from tkcalendar import Calendar
except ImportError:
    raise SystemExit("请先运行  pip install tkcalendar")

DATE_FMT = "%Y-%m-%d"

def ymd_delta(d1, d2):
    y1, m1, dd1 = d1.year, d1.month, d1.day
    y2, m2, dd2 = d2.year, d2.month, d2.day
    y = y2 - y1
    m = m2 - m1
    d = dd2 - dd1
    if d < 0:
        m -= 1
        last = (datetime(y2, m2, 1) - timedelta(days=1)).day
        d += last
    if m < 0:
        y -= 1
        m += 12
    return y, m, d

class DateCalcWindow(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("日期计算器")
        self.geometry("360x260")
        self.resizable(False, False)
        self.configure(bg="#f5f5f5")
        # 图标与主窗口保持一致
        try:
            self.iconbitmap('001.ico')
        except tk.TclError:
            pass
        self.create_widgets()
        self.bind("<Return>", lambda e: self.calc_delta())
        self.set_month_start_end()

    def set_month_start_end(self):
        today = datetime.today()
        first_day = today.replace(day=1)
        if today.month == 12:
            last_day = today.replace(year=today.year + 1, month=1, day=1) - timedelta(days=1)
        else:
            last_day = today.replace(month=today.month + 1, day=1) - timedelta(days=1)
        self.start.set(first_day.strftime(DATE_FMT))
        self.end.set(last_day.strftime(DATE_FMT))

    def create_widgets(self):
        frm = ttk.Frame(self, padding=15)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="起始日期", width=10, anchor="e").grid(row=0, column=0, sticky="e", padx=4, pady=4)
        self.start = tk.StringVar()
        ttk.Entry(frm, textvariable=self.start, width=22).grid(row=0, column=1, sticky="w", padx=2)
        ttk.Button(frm, text="📅 选择", width=8,
                   command=lambda: self.pick_date(self.start)).grid(row=0, column=2, padx=4)

        ttk.Label(frm, text="终止日期", width=10, anchor="e").grid(row=1, column=0, sticky="e", padx=4, pady=4)
        self.end = tk.StringVar()
        ttk.Entry(frm, textvariable=self.end, width=22).grid(row=1, column=1, sticky="w", padx=2)
        ttk.Button(frm, text="📅 选择", width=8,
                   command=lambda: self.pick_date(self.end)).grid(row=1, column=2, padx=4)

        ttk.Label(frm, text="偏移天数", width=10, anchor="e").grid(row=2, column=0, sticky="e", padx=4, pady=4)
        self.offset = tk.IntVar()
        ttk.Entry(frm, textvariable=self.offset, width=12).grid(row=2, column=1, sticky="w", padx=4)

        btn_bar = ttk.Frame(frm)
        btn_bar.grid(row=3, column=0, columnspan=3, pady=12)
        ttk.Button(btn_bar, text="🧮 计算间隔", command=self.calc_delta).pack(side="left", padx=6)
        ttk.Button(btn_bar, text="➕ 偏移计算", command=self.calc_shift).pack(side="left", padx=6)
        ttk.Button(btn_bar, text="🔄 重置", command=self.reset).pack(side="left", padx=6)

        self.result = tk.StringVar(value="请选择计算方式")
        result_entry = ttk.Entry(frm, textvariable=self.result, font=("Segoe UI", 12, "bold"),
                                 state="readonly", justify="center", width=30)
        result_entry.grid(row=4, column=0, columnspan=3, pady=8)
        result_entry.bind('<Double-Button-1>', self.copy_result)

        tk.Label(frm, text="计算结果可 双击鼠标左键 即可复制使用。",
                 font=("Segoe UI", 8), fg="#d9534f").grid(row=5, column=0, columnspan=3, pady=(0, 6))

    def copy_result(self, event=None):
        result_text = self.result.get()
        if result_text and result_text != "请选择计算方式":
            self.clipboard_clear()
            self.clipboard_append(result_text)
            messagebox.showinfo("✅ 复制成功", "计算结果已复制到剪贴板！")

    def pick_date(self, var):
        top = tk.Toplevel(self)
        top.title("选择日期")
        top.grab_set()
        today = datetime.today()
        cal = Calendar(top, selectmode="day",
                       year=today.year, month=today.month, day=today.day)
        cal.pack(padx=10, pady=10)
        ttk.Button(top, text="✅ 确定",
                   command=lambda: var.set(cal.selection_get().strftime(DATE_FMT)) or top.destroy()).pack(pady=5)

    def _parse(self, s):
        try:
            return datetime.strptime(s, DATE_FMT).date()
        except ValueError:
            return None

    def calc_delta(self):
        d1, d2 = self._parse(self.start.get()), self._parse(self.end.get())
        if d1 is None or d2 is None:
            messagebox.showerror("❌ 格式错误", "日期格式应为 yyyy-mm-dd！")
            return
        y, m, d = ymd_delta(d1, d2)
        self.result.set(f"间隔：{y} 年 {m} 个月 {d} 天")

    def calc_shift(self):
        d = self._parse(self.start.get())
        if d is None:
            messagebox.showerror("❌ 格式错误", "起始日期格式错误！")
            return
        days = self.offset.get()
        new = d + timedelta(days=days)
        self.result.set(f"{days:+d} 天后 → {new}")

    def reset(self):
        self.start.set("")
        self.end.set("")
        self.offset.set(0)
        self.result.set("请选择计算方式")

# --------------------------------------------------
# 以下代码与原文件保持一致（仅在按钮文字前加图标）
# --------------------------------------------------
excel_file = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          '房屋租赁合同.xlsx')

def check_lease_deadlines(days=30, filter_type=0):
    try:
        if not os.path.exists(excel_file):
            raise FileNotFoundError(f"未找到文件：{excel_file}")
        df = pd.read_excel(excel_file)
        today = datetime.now().date()
        deadline_limit = today + timedelta(days=days)

        for col in ['租赁截止日期', '房租截止日期']:
            if col in df.columns:
                df[col] = pd.to_datetime(df[col], errors='coerce').dt.date
        df['房租截止日期'] = df['房租截止日期'].fillna(today)

        contract_rows, rent_rows = [], []
        for _, row in df.iterrows():
            lease_end = row.get('租赁截止日期')
            rent_end = row['房租截止日期']
            try:
                monthly_rent = float(row.get('月租金', 0))
            except (ValueError, TypeError):
                monthly_rent = 0.0

            if pd.notna(lease_end) and lease_end <= deadline_limit:
                r = {'类型': '▲ 合同', 'No.': 0, '房屋编号': str(row.get('房屋编号', '')),
                     '承租人': str(row.get('承租人', '')), '到期日期': lease_end,
                     '距离天数': (lease_end - today).days, '月租金': monthly_rent}
                if filter_type in (0, 1):
                    contract_rows.append(r)

            if rent_end <= deadline_limit:
                r = {'类型': '● 租金', 'No.': 0, '房屋编号': str(row.get('房屋编号', '')),
                     '承租人': str(row.get('承租人', '')), '到期日期': rent_end,
                     '距离天数': (rent_end - today).days, '月租金': monthly_rent}
                if filter_type in (0, 2):
                    rent_rows.append(r)

        contract_rows.sort(key=lambda x: x['距离天数'])
        rent_rows.sort(key=lambda x: x['距离天数'])
        for i, r in enumerate(contract_rows, 1):
            r['No.'] = i
        for i, r in enumerate(rent_rows, 1):
            r['No.'] = i

        alert_rows = contract_rows
        if contract_rows and rent_rows:
            alert_rows.append({'类型': '', 'No.': '', '房屋编号': '',
                               '承租人': '', '到期日期': '', '距离天数': '', '月租金': ''})
        alert_rows.extend(rent_rows)

        data_rows = [r for r in alert_rows if isinstance(r['到期日期'], date)]
        total_records = len(data_rows)
        total_rent = sum(r['月租金'] for r in data_rows)
        alert_rows.append({'类型': '合计', 'No.': f'共 {total_records} 条', '房屋编号': '',
                           '承租人': '', '到期日期': '', '距离天数': '', '月租金': f'{total_rent:,.2f}'})

        notify_rows = [r for r in data_rows if 0 <= r['距离天数'] <= 7]
        if notify_rows:
            msg = "\n".join([f"{r['房屋编号']}({r['类型'][2:]}) 剩{r['距离天数']}天"
                             for r in notify_rows[:5]])
            notification.notify(title="门面到期提醒", message=msg,
                                app_name="门面提醒工具", timeout=8)

        return alert_rows
    except Exception as e:
        messagebox.showerror("读取数据失败", str(e))
        return []

def add_to_startup_registry():
    bat_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "start_tixing.bat")
    key = r"Software\Microsoft\Windows\CurrentVersion\Run"
    try:
        with reg.OpenKey(reg.HKEY_CURRENT_USER, key, 0, reg.KEY_SET_VALUE) as reg_key:
            reg.SetValueEx(reg_key, "MenMianTiXing", 0, reg.REG_SZ, bat_path)
        messagebox.showinfo("✅ 开机自启", "已添加到注册表启动项！")
    except Exception as e:
        messagebox.showerror("❌ 开机自启", f"添加失败：{e}")

def remove_from_startup_registry():
    key = r"Software\Microsoft\Windows\CurrentVersion\Run"
    try:
        with reg.OpenKey(reg.HKEY_CURRENT_USER, key, 0, reg.KEY_SET_VALUE) as reg_key:
            reg.DeleteValue(reg_key, "MenMianTiXing")
        messagebox.showinfo("✅ 开机自启", "已从注册表启动项移除！")
    except FileNotFoundError:
        messagebox.showwarning("⚠️ 开机自启", "当前未在注册表启动项中。")
    except Exception as e:
        messagebox.showerror("❌ 开机自启", f"移除失败：{e}")

def add_to_startup_folder():
    bat_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "start_tixing.bat")
    startup = winshell.startup()
    link_path = os.path.join(startup, "门面提醒工具.lnk")
    shell = Dispatch('WScript.Shell')
    shortcut = shell.CreateShortCut(link_path)
    shortcut.Targetpath = bat_path
    shortcut.WorkingDirectory = os.path.dirname(bat_path)
    shortcut.save()
    messagebox.showinfo("✅ 开机自启", "已添加到「启动」文件夹！")

# --------------------------------------------------
# 主窗口
# --------------------------------------------------
def show_alert_window(rows):
    root = tk.Tk()
    root.attributes('-topmost', False)
    root.title("到期提醒")
    
    # 窗口居中显示函数 - 优化版
    def center_window(width=870, height=550):
        # 获取屏幕尺寸
        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()
        # 计算居中位置
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        # 一次性设置窗口大小和位置，避免闪烁
        root.geometry(f"{width}x{height}+{x}+{y}")
    
    # 立即调用居中函数，避免后续调整导致闪烁
    center_window()
    
    try:
        root.iconbitmap('001.ico')
    except:
        pass

    # 菜单栏
    menubar = tk.Menu(root)

    # 工具
    tool_menu = tk.Menu(menubar, tearoff=0)

    def select_excel_and_refresh():
        global excel_file
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel 文件", "*.xlsx"), ("Excel 97-2003 文件", "*.xls")])
        if file_path:
            excel_file = file_path
            path_lbl.config(text=f"☛  当前数据源：{excel_file}")
            refresh_table(days_var.get())

    def export_xlsx():
        try:
            data = [tree.item(iid, 'values')
                    for iid in tree.get_children()
                    if tree.item(iid, 'values')[0] not in ('', '合计')]
            if not data:
                messagebox.showwarning("⚠️ 提示", "没有可导出的数据！")
                return
            cols = ('类型', 'No.', '房屋编号', '承租人', '到期日期', '距离天数', '月租金')
            df_out = pd.DataFrame(data, columns=cols)
            file_name = f'提醒结果_{datetime.now():%Y%m%d_%H%M%S}.xlsx'
            df_out.to_excel(file_name, index=False)
            messagebox.showinfo("✅ 完成", f"已导出到 {file_name}")
            os.startfile(file_name)
        except Exception as e:
            messagebox.showerror("❌ 导出失败", str(e))

    def generate_info():
        selected = tree.selection()
        if not selected:
            messagebox.showwarning("⚠️ 提示", "请先选择一条记录！")
            return
        values = tree.item(selected[0], 'values')
        if values[0] in ('', '合计') or values[3] == '':
            messagebox.showwarning("⚠️ 提示", "请选择有效的数据行！")
            return
        tenant, house_num, end_date = values[3][0], values[2], values[4]
        lease_type = values[0].replace('▲ ', '').replace('● ', '')
        msg = (f"尊敬的{tenant}总：您所租的{house_num}，"
               f"{lease_type}到期日期：{end_date}，"
               f"请您尽快{'办理合同续签手续' if lease_type=='合同' else '支付租金'}，谢谢配合！【吾已公司】")
        root.clipboard_clear()
        root.clipboard_append(msg)
        messagebox.showinfo("✅ 成功", "提醒信息已复制到剪贴板！")

    def open_date_calc():
        DateCalcWindow(root)

    tool_menu.add_command(label="📂 选择Excel", command=select_excel_and_refresh)
    tool_menu.add_separator()
    tool_menu.add_command(label="📊 导出Excel", command=export_xlsx)
    tool_menu.add_separator()
    tool_menu.add_command(label="📢 生成信息", command=generate_info)
    tool_menu.add_separator()
    tool_menu.add_command(label="🧮 日期计算器", command=open_date_calc)
    menubar.add_cascade(label="工具", menu=tool_menu)

    # 设置
    settings_menu = tk.Menu(menubar, tearoff=0)
    settings_menu.add_command(label="🔑 设为注册表开机自启", command=add_to_startup_registry)
    settings_menu.add_command(label="❌ 取消注册表开机自启", command=remove_from_startup_registry)
    settings_menu.add_command(label="📁 添加到启动文件夹", command=add_to_startup_folder)
    settings_menu.add_separator()

    def open_source_excel():
        if os.path.exists(excel_file):
            os.startfile(excel_file)
        else:
            messagebox.showerror("❌ 文件不存在", f"找不到当前数据源文件：{excel_file}")

    settings_menu.add_command(label="📂 打开源数据Excel表", command=open_source_excel)
    menubar.add_cascade(label="设置", menu=settings_menu)

    # 关于
    about_menu = tk.Menu(menubar, tearoff=0)
    about_menu.add_command(
        label="❓ 关于本程序",
        command=lambda: messagebox.showinfo(
            "关于",
            "门面租赁合同/租金到期提醒工具 v1.6\n"
            "作者：吾已\n"
            "邮箱：lymin_li@qq.com\n"
            "日期：2025-08-02"))
    menubar.add_cascade(label="关于", menu=about_menu)

    root.config(menu=menubar)

    # UI 主体
    main = ttk.Frame(root, padding=10)
    main.pack(fill='both', expand=True)

    # 创建标题框架，包含图标和文本
    title_frame = ttk.Frame(main)
    title_frame.pack(pady=(0, 5))

    # 加载并显示图标
    try:
        icon_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "001.ico")
        icon_image = Image.open(icon_path)
        icon_image = icon_image.resize((20, 20), Image.LANCZOS)  # 调整图标大小
        tk_icon = ImageTk.PhotoImage(icon_image)
        icon_label = ttk.Label(title_frame, image=tk_icon)
        icon_label.image = tk_icon  # 保持引用
        icon_label.pack(side="left", padx=(0, 5))
    except Exception as e:
        print(f"无法加载图标: {e}")

    # 显示标题文本
    title_label = ttk.Label(title_frame, text=" 门面合同、租金到期信息窗口 v1.6",
              font=("Arial", 12, "bold"))
    title_label.pack(side="left")

    time_lbl = ttk.Label(main, font=("Arial", 11, "bold"), foreground="red")
    time_lbl.pack(pady=(0, 8))

    def tick():
        time_lbl.config(text=datetime.now().strftime("%Y年%m月%d日 %H:%M:%S"))
        root.after(1000, tick)
    tick()

    top_frame = ttk.Frame(main)
    top_frame.pack(pady=(0, 5))

    sub1 = ttk.Frame(top_frame)
    sub1.pack(fill='x')

    ttk.Button(sub1, text="📂 选择Excel", command=select_excel_and_refresh).pack(side=tk.LEFT, padx=5)
    ttk.Label(sub1, text="提前提醒天数（天）：").pack(side=tk.LEFT)
    days_var = tk.IntVar(value=30)
    ttk.Entry(sub1, textvariable=days_var, width=5).pack(side=tk.LEFT, padx=5)
    ttk.Button(sub1, text="🔄 刷新", command=lambda: refresh_table(days_var.get())).pack(side=tk.LEFT, padx=5)

    filter_frame = ttk.Frame(sub1)
    filter_frame.pack(side=tk.LEFT, padx=(10, 5))
    ttk.Label(filter_frame, text="显示范围：").pack(side=tk.LEFT)
    filter_var = tk.IntVar(value=0)
    for txt, val in (("全部", 0), ("只看合同", 1), ("只看租金", 2)):
        ttk.Radiobutton(filter_frame, text=txt, variable=filter_var,
                        value=val, command=lambda: refresh_table(days_var.get())).pack(side=tk.LEFT)

    ttk.Button(sub1, text="📊 导出Excel", command=export_xlsx).pack(side=tk.LEFT, padx=5)
    ttk.Button(sub1, text="📢 生成信息", command=generate_info).pack(side=tk.LEFT, padx=5)

    sub2 = ttk.Frame(top_frame)
    sub2.pack(fill='x', pady=(3, 0))
    path_lbl = ttk.Label(sub2, text=f"☛当前数据源：{excel_file}", foreground="blue")
    path_lbl.pack(side=tk.LEFT, padx=5)

    # Treeview
    style = ttk.Style()
    style.configure("Treeview.Heading", font=("Arial", 10, "bold"))
    cols = ('类型', 'No.', '房屋编号', '承租人', '到期日期', '距离天数', '月租金')

    tree_frame = ttk.Frame(main)
    tree_frame.pack(fill='both', expand=True, pady=(5, 0))
    v_scroll = ttk.Scrollbar(tree_frame, orient='vertical')
    v_scroll.pack(side='right', fill='y')
    tree = ttk.Treeview(tree_frame, columns=cols, show='headings', height=15,
                        yscrollcommand=v_scroll.set)
    v_scroll.config(command=tree.yview)

    tree.tag_configure('yellow', background='#FFFFE0')
    tree.tag_configure('total', background='#E6F7FF', font=('Arial', 10, 'bold'))
    tree.tag_configure('sep', background='#D6EAF8')

    for c in cols:
        tree.heading(c, text=c)
        tree.column(c, width={'类型': 110, 'No.': 60, '房屋编号': 150,
                              '承租人': 120, '到期日期': 110,
                              '距离天数': 120, '月租金': 120}[c],
                    anchor={'类型': 'center', 'No.': 'center', '房屋编号': 'w',
                            '承租人': 'center', '到期日期': 'center',
                            '距离天数': 'center', '月租金': 'e'}[c])
    tree.pack(side='left', fill='both', expand=True)

    # 右键菜单
    def on_right_release(event):
        if not tree.selection():
            return
        menu = tk.Menu(root, tearoff=0)

        def copy_with_header():
            headers = [tree.heading(col, 'text') for col in cols]
            lines = ['\t'.join(headers)]
            lines += ['\t'.join(tree.item(iid, 'values')) for iid in tree.selection()]
            root.clipboard_clear()
            root.clipboard_append('\n'.join(lines))

        def copy_without_header():
            lines = ['\t'.join(tree.item(iid, 'values')) for iid in tree.selection()]
            root.clipboard_clear()
            root.clipboard_append('\n'.join(lines))

        menu.add_command(label="📋 复制含标题", command=copy_with_header)
        menu.add_command(label="📄 仅复制数据行", command=copy_without_header)
        menu.tk_popup(event.x_root, event.y_root)
        root.after(1500, menu.destroy)
    tree.bind('<ButtonRelease-3>', on_right_release)

    def refresh_table(days):
        for item in tree.get_children():
            tree.delete(item)
        rows = check_lease_deadlines(days, filter_var.get())
        for r in rows:
            if r['类型'] == '合计':
                tree.insert('', 'end', values=(
                    r['类型'], r['No.'], r['房屋编号'], r['承租人'],
                    r['到期日期'], r['距离天数'], r['月租金']), tags=('total',))
            elif r['类型'] == '':
                tree.insert('', 'end', values=(
                    r['类型'], r['No.'], r['房屋编号'], r['承租人'],
                    r['到期日期'], r['距离天数'], r['月租金']), tags=('sep',))
            else:
                date_str = r['到期日期'].strftime('%Y-%m-%d') if isinstance(r['到期日期'], date) else r['到期日期']
                rent_fmt = f"{r['月租金']:#,.2f}" if isinstance(r['到期日期'], date) else r['月租金']
                tree.insert('', 'end', values=(
                    r['类型'], r['No.'], r['房屋编号'], r['承租人'],
                    date_str, r['距离天数'], rent_fmt), tags=('yellow',))

    refresh_table(days_var.get())

    # 底部：仅关闭按钮
    ttk.Button(main, text="❌ 关闭", command=root.destroy).pack(pady=5)
    ttk.Label(main, text="设计者：吾已 (lymin_li@qq.com) 2025年08月28日",
              font=("Arial", 8), foreground="gray").pack(pady=(5, 0))

    # 窗口位置已在初始化时设置，无需再次调整

    root.mainloop()

# --------------------------------------------------
# 程序入口
# --------------------------------------------------
if __name__ == "__main__":
    bat_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "start_tixing.bat")
    if not os.path.exists(bat_path):
        with open(bat_path, 'w', encoding='ansi') as f:
            f.write('@echo off\n')
            f.write('cd /d "{}"\n'.format(os.path.dirname(os.path.abspath(__file__))))
            f.write('python "{}"\n'.format(os.path.abspath(__file__)))
            f.write('pause\n')
    show_alert_window([])