#!/usr/bin/env python3
"""
================================================================================
 文件统计工具 - 可视化界面
 基于 Tkinter + ttk，可打包为独立 EXE
================================================================================
"""

import os
import sys
import json
import csv
import time
import queue
import threading
import webbrowser
from pathlib import Path
from tkinter import (
    Tk, Toplevel, Frame, Label, Button, Entry, Checkbutton, Spinbox,
    Menu, StringVar, IntVar, BooleanVar, DoubleVar, Canvas,
    filedialog, messagebox, ttk,
    WORD, END, N, S, E, W, HORIZONTAL, VERTICAL, BOTH, LEFT, RIGHT, TOP, BOTTOM, X, Y
)
from typing import Optional, List, Dict, Any

# 导入核心扫描引擎
from file_scanner import (
    FileScanner, TEXT_EXTENSIONS, VIDEO_EXTENSIONS, AUDIO_EXTENSIONS,
    format_file_size, format_duration, save_results, print_summary,
    IS_WINDOWS,
)


# ============================================================================
# 主题颜色配置
# ============================================================================

COLORS = {
    'bg':           '#f0f0f0',
    'panel_bg':     '#ffffff',
    'header_bg':    '#2c3e50',
    'accent':       '#3498db',
    'accent_hover': '#2980b9',
    'success':      '#27ae60',
    'warning':      '#f39c12',
    'error':        '#e74c3c',
    'text':         '#2c3e50',
    'text_light':   '#7f8c8d',
    'border':       '#dcdcdc',
    'progress_bg':  '#ecf0f1',
}


# ============================================================================
# 工具函数
# ============================================================================

def set_treeview_column_widths(tree, col_widths: Dict[str, int]):
    """设置 Treeview 列宽"""
    for col, width in col_widths.items():
        tree.column(col, width=width, minwidth=50)


def center_window(window, width=900, height=650):
    """将窗口居中显示"""
    screen_w = window.winfo_screenwidth()
    screen_h = window.winfo_screenheight()
    x = (screen_w - width) // 2
    y = (screen_h - height) // 2
    window.geometry(f'{width}x{height}+{x}+{y}')


# ============================================================================
# 设置对话框
# ============================================================================

class SettingsDialog:
    """扫描设置对话框"""

    def __init__(self, parent, current_settings: Dict[str, Any]):
        self.result = None
        self.dialog = Toplevel(parent)
        self.dialog.title('扫描设置')
        self.dialog.resizable(False, False)
        self.dialog.transient(parent)
        self.dialog.grab_set()

        # 变量绑定
        self.recursive_var = BooleanVar(value=current_settings.get('recursive', True))
        self.md5_var = BooleanVar(value=current_settings.get('calc_md5', False))
        self.fast_var = BooleanVar(value=current_settings.get('fast_mode', False))
        self.threads_var = IntVar(value=current_settings.get('threads', 8))

        frame = ttk.Frame(self.dialog, padding=20)
        frame.pack(fill=BOTH, expand=True)

        # 递归扫描
        ttk.Checkbutton(frame, text='递归扫描子目录', variable=self.recursive_var).pack(anchor=W, pady=3)

        # MD5
        ttk.Checkbutton(frame, text='计算文件 MD5 哈希值（较慢）', variable=self.md5_var).pack(anchor=W, pady=3)

        # 快速模式
        ttk.Checkbutton(frame, text='快速模式（仅元数据，不提取内容/时长）',
                        variable=self.fast_var).pack(anchor=W, pady=3)

        # 线程数
        thread_frame = ttk.Frame(frame)
        thread_frame.pack(fill=X, pady=(10, 3))
        ttk.Label(thread_frame, text='并发线程数:').pack(side=LEFT)
        ttk.Spinbox(thread_frame, from_=1, to=32, textvariable=self.threads_var,
                    width=5).pack(side=LEFT, padx=8)

        # 按钮
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=X, pady=(15, 0))
        ttk.Button(btn_frame, text='确定', command=self._on_ok).pack(side=RIGHT, padx=5)
        ttk.Button(btn_frame, text='取消', command=self.dialog.destroy).pack(side=RIGHT)

        center_window(self.dialog, 380, 260)
        self.dialog.wait_window()

    def _on_ok(self):
        self.result = {
            'recursive': self.recursive_var.get(),
            'calc_md5': self.md5_var.get(),
            'fast_mode': self.fast_var.get(),
            'threads': self.threads_var.get(),
        }
        self.dialog.destroy()


# ============================================================================
# 关于对话框
# ============================================================================

def show_about(parent):
    """显示关于对话框"""
    about = Toplevel(parent)
    about.title('关于')
    about.resizable(False, False)
    about.transient(parent)
    about.grab_set()

    frame = ttk.Frame(about, padding=25)
    frame.pack()

    ttk.Label(frame, text='📁 文件统计工具', font=('Microsoft YaHei', 14, 'bold')).pack()
    ttk.Label(frame, text='v1.1.1', font=('Microsoft YaHei', 9)).pack(pady=(2, 10))
    ttk.Label(frame, text='扫描文件夹/硬盘，批量统计文件元数据。', wraplength=350).pack()
    ttk.Label(frame, text='支持文本文件字符数统计、视频/音频文件时长提取。', wraplength=350).pack(pady=(0, 10))
    ttk.Label(frame, text='技术栈: Python + Tkinter + PyInstaller',
              foreground='gray').pack(pady=(5, 15))
    ttk.Button(frame, text='关闭', command=about.destroy).pack()

    center_window(about, 420, 280)
    about.wait_window()


# ============================================================================
# 主窗口
# ============================================================================

class FileScannerApp:
    """文件统计工具主窗口"""

    def __init__(self):
        self.root = Tk()
        self.root.title('文件统计工具')
        self.root.minsize(800, 550)

        # 状态变量
        self.scanning = False
        self.cancel_event = None
        self.scan_results: List[Dict[str, Any]] = []
        self.result_queue = queue.Queue()
        self.scanner_thread: Optional[threading.Thread] = None
        self.last_dir = os.path.expanduser('~')

        # 扫描设置
        self.settings = {
            'recursive': True,
            'calc_md5': False,
            'fast_mode': False,
            'threads': 8,
        }

        # 文件类型选择变量
        self.text_type_vars: Dict[str, BooleanVar] = {}
        self.video_type_vars: Dict[str, BooleanVar] = {}
        self.audio_type_vars: Dict[str, BooleanVar] = {}
        self.select_all_text_var = BooleanVar(value=True)
        self.select_all_video_var = BooleanVar(value=True)

        self._setup_ui()
        self._setup_menu()
        self._setup_bindings()
        self._poll_queue()

        center_window(self.root, 1000, 680)
        self.root.protocol('WM_DELETE_WINDOW', self._on_close)

    # ============================================================
    # UI 构建
    # ============================================================

    def _setup_ui(self):
        """构建主界面"""
        self.root.configure(bg=COLORS['bg'])

        # 主容器
        main_frame = ttk.Frame(self.root, padding=10)
        main_frame.pack(fill=BOTH, expand=True)

        # ── 顶部：目录选择 ──
        self._build_path_bar(main_frame)

        # ── 中间：左右分栏 ──
        paned = ttk.PanedWindow(main_frame, orient=HORIZONTAL)
        paned.pack(fill=BOTH, expand=True, pady=(8, 0))

        # 左侧面板：文件类型 + 控制按钮
        left_frame = ttk.Frame(paned, width=260)
        paned.add(left_frame, weight=0)

        self._build_type_selector(left_frame)
        self._build_control_panel(left_frame)

        # 右侧面板：进度 + 结果
        right_frame = ttk.Frame(paned)
        paned.add(right_frame, weight=1)

        self._build_progress_area(right_frame)
        self._build_result_table(right_frame)

        # ── 底部：状态栏 ──
        self._build_status_bar(main_frame)

    def _build_path_bar(self, parent):
        """目录选择栏"""
        frame = ttk.LabelFrame(parent, text='📂 扫描目录', padding=8)
        frame.pack(fill=X)

        self.path_var = StringVar()
        path_entry = ttk.Entry(frame, textvariable=self.path_var, font=('Consolas', 10))
        path_entry.pack(side=LEFT, fill=X, expand=True, padx=(0, 8))

        ttk.Button(frame, text='浏览...', command=self._browse_directory,
                   width=8).pack(side=LEFT, padx=2)
        ttk.Button(frame, text='刷新', command=self._refresh_path,
                   width=6).pack(side=LEFT, padx=2)

        # 快捷路径
        quick_frame = ttk.Frame(frame)
        quick_frame.pack(side=LEFT, padx=(10, 0))
        for label, path in [('桌面', os.path.expanduser('~/Desktop')),
                            ('文档', os.path.expanduser('~/Documents')),
                            ('C 盘', 'C:\\'),
                            ('D 盘', 'D:\\')]:
            if os.path.exists(path):
                ttk.Button(quick_frame, text=label, width=5,
                           command=lambda p=path: self.path_var.set(p)).pack(side=LEFT, padx=1)

    def _build_type_selector(self, parent):
        """文件类型选择面板"""
        frame = ttk.LabelFrame(parent, text='📄 文件类型', padding=8)
        frame.pack(fill=BOTH, expand=True, pady=(0, 8))

        # 快捷按钮
        quick_frame = ttk.Frame(frame)
        quick_frame.pack(fill=X, pady=(0, 6))
        ttk.Button(quick_frame, text='全选', width=5,
                   command=self._select_all_types).pack(side=LEFT, padx=1)
        ttk.Button(quick_frame, text='全不选', width=6,
                   command=self._deselect_all_types).pack(side=LEFT, padx=1)
        ttk.Button(quick_frame, text='仅文本', width=6,
                   command=self._select_text_only).pack(side=LEFT, padx=1)
        ttk.Button(quick_frame, text='仅视频', width=6,
                   command=self._select_video_only).pack(side=LEFT, padx=1)
        ttk.Button(quick_frame, text='仅音频', width=6,
                   command=self._select_audio_only).pack(side=LEFT, padx=1)

        # 可滚动的类型列表
        canvas_frame = ttk.Frame(frame)
        canvas_frame.pack(fill=BOTH, expand=True)

        canvas = Canvas(canvas_frame, highlightthickness=0, height=180)
        scrollbar = ttk.Scrollbar(canvas_frame, orient=VERTICAL, command=canvas.yview)
        scroll_frame = ttk.Frame(canvas)

        scroll_frame.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.create_window((0, 0), window=scroll_frame, anchor='nw')
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side=LEFT, fill=BOTH, expand=True)
        scrollbar.pack(side=RIGHT, fill=Y)

        # 绑定鼠标滚轮
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), 'units')
        canvas.bind('<Enter>', lambda e: canvas.bind_all('<MouseWheel>', _on_mousewheel))
        canvas.bind('<Leave>', lambda e: canvas.unbind_all('<MouseWheel>'))

        # 常用格式
        COMMON_TEXT = {'.doc', '.docx', '.odt', '.pdf', '.rtf', '.txt', '.xls', '.xlsx'}
        COMMON_VIDEO = {'.avi', '.mkv', '.mov', '.mp4'}
        COMMON_AUDIO = {'.aac', '.flac', '.mp3', '.wav', '.wma'}

        # 文本类型
        ttk.Label(scroll_frame, text='▸ 文本类型', font=('Microsoft YaHei', 9, 'bold')).pack(anchor=W, pady=(0, 3))
        self.text_type_vars = {}
        for ext in sorted(TEXT_EXTENSIONS):
            var = BooleanVar(value=(ext in COMMON_TEXT))
            self.text_type_vars[ext] = var
            cb = ttk.Checkbutton(scroll_frame, text=f'{ext}', variable=var)
            cb.pack(anchor=W, padx=(15, 0))

        # 视频类型
        ttk.Label(scroll_frame, text='▸ 视频类型', font=('Microsoft YaHei', 9, 'bold')).pack(anchor=W, pady=(8, 3))
        self.video_type_vars = {}
        for ext in sorted(VIDEO_EXTENSIONS):
            var = BooleanVar(value=(ext in COMMON_VIDEO))
            self.video_type_vars[ext] = var
            cb = ttk.Checkbutton(scroll_frame, text=f'{ext}', variable=var)
            cb.pack(anchor=W, padx=(15, 0))

        # 音频类型
        ttk.Label(scroll_frame, text='▸ 音频类型', font=('Microsoft YaHei', 9, 'bold')).pack(anchor=W, pady=(8, 3))
        self.audio_type_vars = {}
        for ext in sorted(AUDIO_EXTENSIONS):
            var = BooleanVar(value=(ext in COMMON_AUDIO))
            self.audio_type_vars[ext] = var
            cb = ttk.Checkbutton(scroll_frame, text=f'{ext}', variable=var)
            cb.pack(anchor=W, padx=(15, 0))

    def _build_control_panel(self, parent):
        """扫描控制按钮"""
        frame = ttk.Frame(parent)
        frame.pack(fill=X, pady=(0, 8))

        self.scan_btn = ttk.Button(frame, text='🔍 开始扫描', command=self._start_scan)
        self.scan_btn.pack(fill=X, pady=2)

        self.stop_btn = ttk.Button(frame, text='⏹ 停止', command=self._stop_scan, state='disabled')
        self.stop_btn.pack(fill=X, pady=2)

        # 内容提取开关
        self.extract_text_var = BooleanVar(value=True)
        ttk.Checkbutton(frame, text='📝 提取文字字数',
                        variable=self.extract_text_var).pack(anchor=W, pady=(4, 0))
        self.extract_duration_var = BooleanVar(value=True)
        ttk.Checkbutton(frame, text='⏱ 提取视频/音频时长',
                        variable=self.extract_duration_var).pack(anchor=W, pady=(2, 0))
        self.extract_doc_var = BooleanVar(value=True)
        ttk.Checkbutton(frame, text='📄 提取 .doc 文字（较慢，需Word）',
                        variable=self.extract_doc_var).pack(anchor=W, pady=(2, 0))

        ttk.Button(frame, text='⚙ 更多设置', command=self._open_settings).pack(fill=X, pady=2)

        # 导出按钮（扫描完成后启用）
        export_frame = ttk.LabelFrame(parent, text='💾 导出结果', padding=6)
        export_frame.pack(fill=X, pady=(0, 8))

        btn_row1 = ttk.Frame(export_frame)
        btn_row1.pack(fill=X, pady=2)
        self.export_csv_btn = ttk.Button(btn_row1, text='导出 CSV', command=lambda: self._export('csv'),
                                         state='disabled')
        self.export_csv_btn.pack(side=LEFT, fill=X, expand=True, padx=1)
        self.export_excel_btn = ttk.Button(btn_row1, text='导出 Excel', command=lambda: self._export('xlsx'),
                                           state='disabled')
        self.export_excel_btn.pack(side=LEFT, fill=X, expand=True, padx=1)

        btn_row2 = ttk.Frame(export_frame)
        btn_row2.pack(fill=X, pady=2)
        self.export_json_btn = ttk.Button(btn_row2, text='导出 JSON', command=lambda: self._export('json'),
                                          state='disabled')
        self.export_json_btn.pack(side=LEFT, fill=X, expand=True, padx=1)
        self.export_txt_btn = ttk.Button(btn_row2, text='导出 TXT', command=lambda: self._export('txt'),
                                         state='disabled')
        self.export_txt_btn.pack(side=LEFT, fill=X, expand=True, padx=1)

    def _build_progress_area(self, parent):
        """进度显示区域"""
        frame = ttk.LabelFrame(parent, text='📊 扫描进度', padding=8)
        frame.pack(fill=X, pady=(0, 8))

        self.progress_var = DoubleVar(value=0)
        self.progress_bar = ttk.Progressbar(frame, variable=self.progress_var, mode='determinate')
        self.progress_bar.pack(fill=X)

        info_frame = ttk.Frame(frame)
        info_frame.pack(fill=X, pady=(4, 0))

        self.status_label = ttk.Label(info_frame, text='就绪', foreground=COLORS['text_light'])
        self.status_label.pack(side=LEFT)

        self.progress_detail_label = ttk.Label(info_frame, text='', foreground=COLORS['text_light'])
        self.progress_detail_label.pack(side=RIGHT)

        # 统计摘要（扫描完成后显示）
        self.summary_var = StringVar()
        summary_row = ttk.Frame(frame)
        summary_row.pack(fill=X, pady=(6, 0))
        self.summary_label = ttk.Label(summary_row, textvariable=self.summary_var,
                                       font=('Consolas', 9), foreground=COLORS['text'])
        self.summary_label.pack(side=LEFT, fill=X, expand=True)
        self.copy_summary_btn = ttk.Button(summary_row, text='📋 复制摘要', width=10,
                                           command=self._copy_summary, state='disabled')
        self.copy_summary_btn.pack(side=RIGHT, padx=(8, 0))

    def _build_result_table(self, parent):
        """结果表格"""
        frame = ttk.LabelFrame(parent, text='📋 扫描结果', padding=8)
        frame.pack(fill=BOTH, expand=True)

        # 搜索栏
        search_frame = ttk.Frame(frame)
        search_frame.pack(fill=X, pady=(0, 6))
        ttk.Label(search_frame, text='🔎 过滤:').pack(side=LEFT)
        self.search_var = StringVar()
        self.search_var.trace_add('write', lambda *a: self._filter_results())
        search_entry = ttk.Entry(search_frame, textvariable=self.search_var)
        search_entry.pack(side=LEFT, fill=X, expand=True, padx=5)
        ttk.Label(search_frame, textvariable=StringVar(value=''),
                  font=('', 1)).pack(side=LEFT)  # spacer
        self.result_count_var = StringVar(value='共 0 条')
        ttk.Label(search_frame, textvariable=self.result_count_var,
                  foreground=COLORS['text_light']).pack(side=RIGHT)

        # Treeview
        tree_frame = ttk.Frame(frame)
        tree_frame.pack(fill=BOTH, expand=True)

        columns = ('文件名', '扩展名', '文件大小', '修改时间', '字符数', '字数', '时长', '时长(分钟)', 'MD5')
        self.tree = ttk.Treeview(tree_frame, columns=columns, show='headings',
                                 selectmode='extended')

        # 列定义
        col_config = {
            '文件名':   {'text': '文件名', 'width': 220, 'anchor': 'w'},
            '扩展名':   {'text': '类型', 'width': 60, 'anchor': 'center'},
            '文件大小': {'text': '大小', 'width': 90, 'anchor': 'e'},
            '修改时间': {'text': '修改时间', 'width': 140, 'anchor': 'center'},
            '字符数':   {'text': '字符数', 'width': 80, 'anchor': 'e'},
            '字数':     {'text': '字数', 'width': 70, 'anchor': 'e'},
            '时长':   {'text': '时长', 'width': 90, 'anchor': 'center'},
            '时长(分钟)': {'text': '时长(分钟)', 'width': 80, 'anchor': 'e'},
            'MD5':      {'text': 'MD5', 'width': 250, 'anchor': 'w'},
        }

        for col, cfg in col_config.items():
            self.tree.heading(col, text=cfg['text'], command=lambda c=col: self._sort_by_column(c))
            self.tree.column(col, width=cfg['width'], minwidth=40, anchor=cfg['anchor'])

        # 滚动条
        vsb = ttk.Scrollbar(tree_frame, orient=VERTICAL, command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient=HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)

        # 右键菜单
        self.tree_menu = Menu(self.tree, tearoff=0)
        self.tree_menu.add_command(label='打开文件所在目录', command=self._open_file_location)
        self.tree_menu.add_command(label='复制文件路径', command=self._copy_file_path)
        self.tree_menu.add_command(label='复制文件名', command=self._copy_file_name)
        self.tree_menu.add_separator()
        self.tree_menu.add_command(label='查看详情', command=self._show_file_detail)
        self.tree.bind('<Button-3>', self._on_tree_right_click)

        # 双击查看详情
        self.tree.bind('<Double-1>', lambda e: self._show_file_detail())

        # 存储排序状态
        self.sort_column = None
        self.sort_reverse = False

    def _build_status_bar(self, parent):
        """状态栏"""
        self.status_bar_var = StringVar(value='就绪')
        status_frame = ttk.Frame(parent)
        status_frame.pack(fill=X, pady=(8, 0))

        ttk.Label(status_frame, textvariable=self.status_bar_var,
                  foreground=COLORS['text_light'], font=('', 8)).pack(side=LEFT)
                  foreground=COLORS['text_light'], font=('', 8)).pack(side=RIGHT)

    def _setup_menu(self):
        """菜单栏"""
        menubar = Menu(self.root)

        # 文件菜单
        file_menu = Menu(menubar, tearoff=0)
        file_menu.add_command(label='选择目录...', command=self._browse_directory)
        file_menu.add_separator()
        file_menu.add_command(label='导出 CSV...', command=lambda: self._export('csv'),
                              accelerator='Ctrl+Shift+C')
        file_menu.add_command(label='导出 Excel...', command=lambda: self._export('xlsx'),
                              accelerator='Ctrl+Shift+E')
        file_menu.add_command(label='导出 JSON...', command=lambda: self._export('json'))
        file_menu.add_separator()
        file_menu.add_command(label='退出', command=self._on_close, accelerator='Ctrl+Q')
        menubar.add_cascade(label='文件', menu=file_menu)

        # 扫描菜单
        scan_menu = Menu(menubar, tearoff=0)
        scan_menu.add_command(label='开始扫描', command=self._start_scan, accelerator='F5')
        scan_menu.add_command(label='停止扫描', command=self._stop_scan, accelerator='Escape')
        scan_menu.add_separator()
        scan_menu.add_command(label='设置...', command=self._open_settings)
        menubar.add_cascade(label='扫描', menu=scan_menu)

        # 帮助菜单
        help_menu = Menu(menubar, tearoff=0)
        help_menu.add_command(label='关于', command=lambda: show_about(self.root))
        menubar.add_cascade(label='帮助', menu=help_menu)

        self.root.config(menu=menubar)

    def _setup_bindings(self):
        """键盘快捷键"""
        self.root.bind('<F5>', lambda e: self._start_scan())
        self.root.bind('<Escape>', lambda e: self._stop_scan())
        self.root.bind('<Control-q>', lambda e: self._on_close())
        self.root.bind('<Control-Shift-C>', lambda e: self._export('csv'))
        self.root.bind('<Control-Shift-E>', lambda e: self._export('xlsx'))

    # ============================================================
    # 文件类型选择逻辑
    # ============================================================

    def _get_selected_extensions(self) -> List[str]:
        """获取当前选中的扩展名列表"""
        extensions = []
        for ext, var in self.text_type_vars.items():
            if var.get():
                extensions.append(ext.lstrip('.'))
        for ext, var in self.video_type_vars.items():
            if var.get():
                extensions.append(ext.lstrip('.'))
        for ext, var in self.audio_type_vars.items():
            if var.get():
                extensions.append(ext.lstrip('.'))
        return extensions

    def _select_all_types(self):
        for var in self.text_type_vars.values():
            var.set(True)
        for var in self.video_type_vars.values():
            var.set(True)

    def _deselect_all_types(self):
        for var in self.text_type_vars.values():
            var.set(False)
        for var in self.video_type_vars.values():
            var.set(False)

    def _select_text_only(self):
        for var in self.text_type_vars.values():
            var.set(True)
        for var in self.video_type_vars.values():
            var.set(False)
        for var in self.audio_type_vars.values():
            var.set(False)

    def _select_video_only(self):
        for var in self.text_type_vars.values():
            var.set(False)
        for var in self.video_type_vars.values():
            var.set(True)
        for var in self.audio_type_vars.values():
            var.set(False)

    def _select_audio_only(self):
        for var in self.text_type_vars.values():
            var.set(False)
        for var in self.video_type_vars.values():
            var.set(False)
        for var in self.audio_type_vars.values():
            var.set(True)

    # ============================================================
    # 扫描逻辑
    # ============================================================

    def _browse_directory(self):
        """浏览选择目录"""
        directory = filedialog.askdirectory(
            title='选择扫描目录',
            initialdir=self.last_dir,
        )
        if directory:
            self.path_var.set(directory)
            self.last_dir = directory

    def _refresh_path(self):
        """刷新当前路径"""
        current = self.path_var.get()
        if current and os.path.exists(current):
            self._set_status(f'路径有效: {current}')
        elif current:
            self._set_status(f'路径不存在: {current}', 'error')

    def _open_settings(self):
        """打开设置对话框"""
        dialog = SettingsDialog(self.root, self.settings)
        if dialog.result:
            self.settings.update(dialog.result)

    def _start_scan(self):
        """开始扫描"""
        path = self.path_var.get().strip()
        if not path:
            messagebox.showwarning('提示', '请先选择扫描目录。')
            return

        if not os.path.exists(path):
            messagebox.showerror('错误', f'目录不存在:\n{path}')
            return

        extensions = self._get_selected_extensions()
        if not extensions:
            if not messagebox.askyesno('提示', '未选择任何文件类型，将扫描所有支持的类型。\n是否继续？'):
                return
            extensions = None

        # 更新 UI 状态
        self.scanning = True
        self.cancel_event = threading.Event()
        self.scan_results = []
        self._update_scan_ui_state('scanning')
        self._clear_results()

        # 状态更新
        self.progress_var.set(0)
        self.status_label.config(text='正在扫描目录...')
        self.progress_detail_label.config(text='')
        self.summary_var.set('')
        self._set_status(f'扫描中: {path}')

        def progress_callback(stage, current, total, message):
            """扫描进度回调（在后台线程中调用）"""
            self.result_queue.put(('progress', {
                'stage': stage,
                'current': current,
                'total': total,
                'message': message,
            }))

        def result_callback(result):
            """每处理完一个文件就通知 GUI"""
            self.result_queue.put(('result', result))

        # 在后台线程运行扫描
        def run_scan():
            try:
                scanner = FileScanner(
                    root_path=path,
                    extensions=extensions,
                    calc_md5=self.settings['calc_md5'],
                    recursive=self.settings['recursive'],
                    threads=self.settings['threads'],
                    skip_text=not self.extract_text_var.get(),
                    skip_duration=not self.extract_duration_var.get(),
                    skip_doc=not self.extract_doc_var.get(),
                    progress_callback=progress_callback,
                )
                results = scanner.scan(cancel_event=self.cancel_event,
                                       result_callback=result_callback)
                self.result_queue.put(('complete', results))
            except Exception as e:
                import traceback
                self.result_queue.put(('error', str(e) + '\n' + traceback.format_exc()))

        self.scanner_thread = threading.Thread(target=run_scan, daemon=True)
        self.scanner_thread.start()

    def _stop_scan(self):
        """停止扫描"""
        if self.scanning:
            self.scanning = False
            if self.cancel_event:
                self.cancel_event.set()  # 通知后台线程中止
            self.result_queue.put(('cancelled', None))
            self._update_scan_ui_state('idle')
            self._set_status('扫描已取消')

    def _poll_queue(self):
        """轮询结果队列，在主线程更新 UI"""
        try:
            while True:
                msg_type, data = self.result_queue.get_nowait()

                if msg_type == 'progress':
                    self._handle_progress(data)
                elif msg_type == 'result':
                    self._handle_result(data)
                elif msg_type == 'complete':
                    self._handle_complete(data)
                elif msg_type == 'error':
                    self._handle_error(data)
                elif msg_type == 'cancelled':
                    self._handle_cancelled()

                self.result_queue.task_done()
        except queue.Empty:
            pass

        # 持续轮询
        self.root.after(100, self._poll_queue)

    def _handle_result(self, result: dict):
        """处理单个文件结果（批量更新表格，避免逐行刷新卡顿）"""
        if not hasattr(self, '_all_tree_data'):
            self._all_tree_data = []
        if not hasattr(self, '_result_buf'):
            self._result_buf = []
            self._last_flush = time.time()
        vals = (
            result.get('文件名', ''),
            result.get('扩展名', ''),
            result.get('文件大小', ''),
            result.get('修改时间', ''),
            str(result.get('字符数', '')) if result.get('字符数') else '',
            str(result.get('字数', '')) if result.get('字数') else '',
            result.get('视频时长') or result.get('音频时长') or '',
            str(result.get('时长(分钟)', '')) if result.get('时长(分钟)') else '',
            result.get('MD5', ''),
        )
        data = {'values': vals, 'full_path': result.get('文件路径', ''), 'raw': result}
        self._all_tree_data.append(data)
        self._result_buf.append(data)
        # 每 50 条或每 1 秒批量写入 Treeview
        if len(self._result_buf) >= 50 or time.time() - self._last_flush > 1:
            self._flush_results()

    def _flush_results(self):
        """将缓冲区结果一次性写入 Treeview"""
        if not hasattr(self, '_result_buf') or not self._result_buf:
            return
        buf = self._result_buf
        self._result_buf = []
        self._last_flush = time.time()
        start_idx = len(self._all_tree_data) - len(buf)
        for i, data in enumerate(buf):
            idx = start_idx + i
            tag = 'evenrow' if idx % 2 == 0 else 'oddrow'
            self.tree.insert('', 'end', iid=str(idx), values=data['values'], tags=(tag,))
        self.result_count_var.set(f'已处理 {len(self._all_tree_data)} 条')

    def _handle_progress(self, data: dict):
        """处理进度更新"""
        stage = data['stage']
        current = data['current']
        total = data['total']
        message = data['message']

        if stage == 'scanning':
            self.status_label.config(text='🔍 正在扫描目录结构...')
            self.progress_detail_label.config(text=f'找到 {current} 个目标文件')
        elif stage == 'processing':
            if total > 0:
                pct = (current / total) * 100
                self.progress_var.set(pct)
            self.status_label.config(text=f'📊 正在处理文件... {current}/{total}')
            self.progress_detail_label.config(text=message.split('  ')[-1] if '  ' in message else message)
        elif stage == 'complete':
            self.progress_var.set(100)
            self.status_label.config(text='✅ 扫描完成')

    def _handle_complete(self, results: list):
        """扫描完成"""
        self.scanning = False
        self.scan_results = results
        self._update_scan_ui_state('idle')

        self.progress_var.set(100)
        self.status_label.config(text='✅ 扫描完成')
        self.progress_detail_label.config(text='')

        # 清空剩余缓冲区
        self._flush_results()

        # 更新摘要
        self._update_summary(results)

        # 刷新显示（如果之前有流式结果已逐个显示，这里补全）
        if not hasattr(self, '_all_tree_data') or len(self._all_tree_data) < len(results):
            self._populate_tree(results)

        # 启用导出按钮
        if results:
            self._enable_export_buttons(True)

        self._set_status(f'扫描完成，共 {len(results)} 个文件')

    def _handle_error(self, error_msg: str):
        """处理扫描错误"""
        self.scanning = False
        self._update_scan_ui_state('idle')
        self.status_label.config(text='❌ 扫描出错')
        self._set_status('扫描失败', 'error')
        messagebox.showerror('扫描错误', error_msg[:500])

    def _handle_cancelled(self):
        """扫描取消（保留已处理结果可导出）"""
        self.scanning = False
        self._update_scan_ui_state('idle')
        self.status_label.config(text='⏹ 已取消')
        # 保留部分结果，允许导出
        if hasattr(self, '_all_tree_data') and self._all_tree_data:
            self.scan_results = [d['raw'] for d in self._all_tree_data]
            self._update_summary(self.scan_results)
            self._enable_export_buttons(True)
        count = len(self.scan_results) if hasattr(self, 'scan_results') and self.scan_results else 0
        self._set_status(f'扫描已取消，已处理 {count} 个文件')

    def _update_scan_ui_state(self, state: str):
        """更新按钮状态"""
        if state == 'scanning':
            self.scan_btn.config(state='disabled')
            self.stop_btn.config(state='normal')
            self._enable_export_buttons(False)
        else:
            self.scan_btn.config(state='normal')
            self.stop_btn.config(state='disabled')

    def _enable_export_buttons(self, enable: bool):
        state = 'normal' if enable else 'disabled'
        self.export_csv_btn.config(state=state)
        self.export_excel_btn.config(state=state)
        self.export_json_btn.config(state=state)
        self.export_txt_btn.config(state=state)
        self.copy_summary_btn.config(state=state)

    # ============================================================
    # 结果展示
    # ============================================================

    def _clear_results(self):
        """清空结果"""
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.summary_var.set('')
        self.result_count_var.set('共 0 条')
        self._enable_export_buttons(False)

    def _populate_tree(self, results: list):
        """填充结果表格"""
        self._clear_results()

        # 批量插入（性能优化）
        all_rows = []
        for r in results:
            values = (
                r.get('文件名', ''),
                r.get('扩展名', ''),
                r.get('文件大小', ''),
                r.get('修改时间', ''),
                str(r.get('字符数', '')) if r.get('字符数') else '',
                str(r.get('字数', '')) if r.get('字数') else '',
                r.get('视频时长') or r.get('音频时长') or '',
                str(r.get('时长(分钟)', '')) if r.get('时长(分钟)') else '',
                r.get('MD5', ''),
            )
            all_rows.append(values)

        # 存储完整数据用于排序和过滤
        self._all_tree_data = []
        for i, (r, vals) in enumerate(zip(results, all_rows)):
            self._all_tree_data.append({
                'values': vals,
                'full_path': r.get('文件路径', ''),
                'raw': r,
            })
            self.tree.insert('', END, iid=str(i), values=vals)

        self.result_count_var.set(f'共 {len(results)} 条')

    def _filter_results(self):
        """根据搜索词过滤结果"""
        query = self.search_var.get().strip().lower()
        if not hasattr(self, '_all_tree_data') or not self._all_tree_data:
            return

        # 清空显示
        for item in self.tree.get_children():
            self.tree.delete(item)

        # 插入匹配项
        count = 0
        for i, data in enumerate(self._all_tree_data):
            if not query or any(query in str(v).lower() for v in data['values']):
                self.tree.insert('', END, iid=str(i), values=data['values'])
                count += 1

        self.result_count_var.set(f'显示 {count} / {len(self._all_tree_data)} 条')

    def _sort_by_column(self, column: str):
        """点击列头排序"""
        if not hasattr(self, '_all_tree_data') or not self._all_tree_data:
            return

        # 列索引映射
        col_idx = {'文件名': 0, '扩展名': 1, '文件大小': 2, '修改时间': 3,
                    '字符数': 4, '字数': 5, '时长': 6, '时长(分钟)': 7, 'MD5': 8}

        idx = col_idx.get(column, 0)

        # 切换排序方向
        if self.sort_column == column:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_column = column
            self.sort_reverse = False

        # 排序（按字符串排序，文件大小特殊处理为数字）
        def sort_key(data):
            val = data['values'][idx]
            if idx == 2:  # 文件大小 —— 尝试按字节排序
                raw_size = data['raw'].get('文件大小(字节)', 0)
                return raw_size if isinstance(raw_size, (int, float)) else 0
            if idx == 4 or idx == 5:  # 字符数或字数
                try:
                    return int(val) if val else 0
                except (ValueError, TypeError):
                    return 0
            return str(val).lower()

        self._all_tree_data.sort(key=sort_key, reverse=self.sort_reverse)

        # 重新显示
        for item in self.tree.get_children():
            self.tree.delete(item)
        for i, data in enumerate(self._all_tree_data):
            self.tree.insert('', END, iid=str(i), values=data['values'])

        # 更新列头箭头
        for col in col_idx:
            text = col
            if col == column:
                text += ' ▼' if self.sort_reverse else ' ▲'
            self.tree.heading(col, text=text)

    def _update_summary(self, results: list):
        """更新统计摘要"""
        if not results:
            return

        total = len(results)
        ext_counts = {}
        total_size = 0

        text_count = 0
        total_chars = 0
        video_count = 0
        total_duration = 0
        audio_count = 0
        total_audio_duration = 0

        for r in results:
            ext = r.get('扩展名', '?')
            ext_counts[ext] = ext_counts.get(ext, 0) + 1

            size = r.get('文件大小(字节)', 0)
            if isinstance(size, (int, float)):
                total_size += size

            if '字符数' in r and isinstance(r.get('字符数'), int):
                text_count += 1
                total_chars += r['字符数']

            if '视频时长(秒)' in r and isinstance(r.get('视频时长(秒)'), (int, float)):
                video_count += 1
                total_duration += r['视频时长(秒)']
            if '音频时长(秒)' in r and isinstance(r.get('音频时长(秒)'), (int, float)):
                audio_count += 1
                total_audio_duration += r['音频时长(秒)']

        lines = [
            f'📋 总文件: {total}  |  总大小: {format_file_size(total_size)}',
        ]
        if text_count:
            lines.append(f'📝 文本: {text_count} 个  |  总字符: {total_chars:,}')
        if video_count:
            lines.append(f'🎬 视频: {video_count} 个  |  总时长: {format_duration(total_duration)}')
        if audio_count:
            lines.append(f'🎵 音频: {audio_count} 个  |  总时长: {format_duration(total_audio_duration)}')

        # Top 5 扩展名
        top_exts = sorted(ext_counts.items(), key=lambda x: x[1], reverse=True)[:5]
        ext_str = '  |  '.join(f'{e}: {c}' for e, c in top_exts)
        lines.append(f'📊 {ext_str}')

        self.summary_var.set('\n'.join(lines))

    # ============================================================
    # 右键菜单 & 双击操作
    # ============================================================

    def _on_tree_right_click(self, event):
        """右键点击"""
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.tree_menu.post(event.x_root, event.y_root)

    def _get_selected_file_info(self) -> Optional[dict]:
        """获取当前选中文件的完整信息"""
        selection = self.tree.selection()
        if not selection:
            return None
        iid = selection[0]
        if hasattr(self, '_all_tree_data'):
            try:
                idx = int(iid)
                if 0 <= idx < len(self._all_tree_data):
                    return self._all_tree_data[idx]
            except (ValueError, IndexError):
                pass
        return None

    def _open_file_location(self):
        """在资源管理器中打开文件"""
        info = self._get_selected_file_info()
        if info:
            filepath = info['full_path']
            if os.path.exists(filepath):
                if IS_WINDOWS:
                    subprocess = __import__('subprocess')
                    subprocess.Popen(f'explorer /select,"{filepath}"')
                else:
                    directory = os.path.dirname(filepath)
                    webbrowser.open(directory)
            else:
                messagebox.showwarning('提示', '文件不存在或已被移动。')

    def _copy_file_path(self):
        """复制文件路径"""
        info = self._get_selected_file_info()
        if info:
            self.root.clipboard_clear()
            self.root.clipboard_append(info['full_path'])
            self._set_status('已复制文件路径')

    def _copy_file_name(self):
        """复制文件名"""
        info = self._get_selected_file_info()
        if info:
            self.root.clipboard_clear()
            self.root.clipboard_append(info['values'][0])
            self._set_status('已复制文件名')

    def _show_file_detail(self):
        """显示文件详情"""
        info = self._get_selected_file_info()
        if not info:
            return

        raw = info['raw']
        detail = Toplevel(self.root)
        detail.title('文件详情')
        detail.resizable(False, False)
        detail.transient(self.root)

        frame = ttk.Frame(detail, padding=20)
        frame.pack(fill=BOTH, expand=True)

        ttk.Label(frame, text='📄 文件详细信息', font=('Microsoft YaHei', 12, 'bold')).pack(pady=(0, 10))

        # 用 Treeview 展示键值对
        tv = ttk.Treeview(frame, columns=('key', 'value'), show='headings', height=15)
        tv.heading('key', text='属性')
        tv.heading('value', text='值')
        tv.column('key', width=140)
        tv.column('value', width=420)

        priority_order = ['文件名', '文件路径', '扩展名', '文件大小', '文件大小(字节)',
                          '创建时间', '修改时间', '访问时间',
                          '字符数', '字符数(不含空白)', '行数', '字数',
                          '视频时长', '视频时长(秒)', '音频时长', '音频时长(秒)', '时长(分钟)', 'MD5']

        displayed = set()
        for key in priority_order:
            if key in raw:
                tv.insert('', END, values=(key, str(raw[key])))
                displayed.add(key)

        for key, value in raw.items():
            if key not in displayed:
                tv.insert('', END, values=(key, str(value)))

        tv.pack(fill=BOTH, expand=True, pady=(0, 10))

        ttk.Button(detail, text='关闭', command=detail.destroy).pack()

        center_window(detail, 600, 420)
        detail.wait_window()

    # ============================================================
    # 导出
    # ============================================================

    def _export(self, fmt: str):
        """导出结果"""
        if not self.scan_results:
            messagebox.showwarning('提示', '没有可导出的数据。')
            return

        ext_map = {
            'csv':  ('CSV 文件', '*.csv'),
            'json': ('JSON 文件', '*.json'),
            'txt':  ('文本文件', '*.txt'),
            'xlsx': ('Excel 文件', '*.xlsx'),
        }

        filetypes = [ext_map.get(fmt, ('All', '*.*'))]
        default_name = f'file_scan_result.{fmt}'

        output_path = filedialog.asksaveasfilename(
            title=f'导出为 {fmt.upper()}',
            defaultextension=f'.{fmt}',
            initialfile=default_name,
            filetypes=filetypes,
        )

        if output_path:
            try:
                save_results(self.scan_results, output_path, output_format=fmt)
                self._set_status(f'已导出: {output_path}')
                messagebox.showinfo('导出成功', f'结果已保存到:\n{output_path}')
            except Exception as e:
                messagebox.showerror('导出失败', str(e))

    # ============================================================
    # 状态栏 & 清理
    # ============================================================

    def _copy_summary(self):
        """复制摘要到剪贴板"""
        text = self.summary_var.get()
        if text:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
            self._set_status('摘要已复制')

    def _set_status(self, message: str, level: str = 'info'):
        """设置状态栏"""
        colors = {'info': COLORS['text_light'], 'error': COLORS['error'],
                  'success': COLORS['success'], 'warning': COLORS['warning']}
        self.status_bar_var.set(message)
        # 通过 label 的 foreground 设置颜色（此处简化处理）
        # 实际实现中可以切换 label 的 foreground

    def _on_close(self):
        """关闭窗口"""
        if self.scanning:
            if not messagebox.askyesno('确认', '扫描正在进行中，确定要退出吗？'):
                return
            self.scanning = False
        self.root.destroy()

    def run(self):
        """启动 GUI"""
        self.root.mainloop()


# ============================================================================
# 入口
# ============================================================================

def main():
    app = FileScannerApp()
    app.run()


if __name__ == '__main__':
    main()
