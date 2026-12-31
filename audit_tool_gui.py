#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""审计底稿自动填写工具 - 图形界面（Windows）
双击 exe 或 audit_gui.bat 启动。依赖: Python 3 + openpyxl（启动器会自动安装）。
数据只在本地运行，不上传。

用法:
  1. 选科目余额表（必填）、序时账（可选，用于账龄/月度分析/抽样/截止测试）。
     或选"批量文件夹"模式：文件夹下每家公司一个子文件夹。
  2. 填被审计单位、会计报表截止日。
  3. 在下方勾选要出的底稿（按循环分组，可全选/全不选/搜索过滤）。
  4. 点"开始填写"，跑完点"打开输出文件夹"查看。
  5. 出错时看运行日志（exe 旁边的 run.log，或点"查看运行日志"）。

界面说明（v1.0.5 重设计）:
  - 只用 Python 标准库 tkinter（clam 主题 + 自定义样式），PyInstaller
    --onefile --windowed 可直接打包，不引入第三方依赖。
  - 复选框不用 ttk.Checkbutton：clam 主题在 Windows 上把选中态画成
    交叉的 ×，且字号小时难以辨认。这里用 Canvas 手绘圆角方框 +
    白色对勾折线（✓），选中态明确无歧义。
  - 分组可收缩：每个循环分组标题带 ▾/▸ 切换箭头，点标题收起/展开
    该组；收起只隐藏行，不丢失勾选状态，折叠状态记入 settings.json；
    搜索时有匹配的分组自动展开，滚动区域每次重建后都重新计算。
  - 滚轮：旧版只在 Canvas 本体上绑了 <MouseWheel>，鼠标停在复选框、
    标签等子控件上时事件根本到不了 Canvas，所以"滑不动"。
    新版用 bind_all 拦截滚轮事件，再用 winfo_containing 判断指针
    是否在清单区域内，命中才滚动清单并 return "break"。
"""
import datetime
import json
import os
import queue
import re
import subprocess
import sys
import threading
import tkinter as tk
import traceback
from tkinter import filedialog, messagebox, ttk

if getattr(sys, "frozen", False):
    # PyInstaller --onefile: bundled data lives in the temp _MEIPASS dir
    BASE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))


# Frozen exe: user files (output) go next to the exe, not into _MEIPASS temp dir
APP_DIR = (os.path.dirname(sys.executable) if getattr(sys, "frozen", False)
           else BASE_DIR)

LOG_PATH = os.path.join(APP_DIR, "run.log")
SETTINGS_PATH = os.path.join(APP_DIR, "settings.json")
VERSION = "v1.0.6"

# ---------------- 配色（现代扁平、克制） ----------------
C_BG = "#eef2f7"        # 页面底色
C_CARD = "#ffffff"      # 卡片底色
C_NAVY = "#16324f"      # 顶栏 / 标题
C_NAVY_SUB = "#a9c2da"  # 顶栏副标题
C_ACCENT = "#2563eb"    # 主色
C_ACCENT_DARK = "#1d4ed8"
C_ACCENT_SOFT = "#e8eefc"  # 前缀徽章底
C_TEXT = "#1f2937"
C_MUTED = "#64748b"
C_BORDER = "#dbe2ea"
C_HOVER = "#f1f5f9"
C_ROW_LINE = "#eef2f7"
C_LOG_BG = "#1e293b"
C_LOG_FG = "#e2e8f0"
C_OK = "#15803d"


def log_to_file(text):
    """Append a line to run.log next to the exe (always works, even if
    the GUI log area / messagebox is not visible)."""
    try:
        with open(LOG_PATH, "a", encoding="utf-8", errors="replace") as f:
            f.write(text.rstrip("\n") + "\n")
    except OSError:
        pass


def templates_search_dirs():
    """All places templates/ is looked for, in priority order."""
    dirs = [os.path.join(BASE_DIR, "templates")]
    if getattr(sys, "frozen", False):
        dirs.append(os.path.join(os.path.dirname(sys.executable), "templates"))
    dirs.append(os.path.join(os.getcwd(), "templates"))
    return dirs


def templates_dir():
    """Find templates/: bundled (_MEIPASS), next to the exe, or next to source."""
    for d in templates_search_dirs():
        if os.path.isdir(d):
            return d
    return templates_search_dirs()[0]


sys.path.insert(0, BASE_DIR)

import audit_pilot_fill as engine  # noqa: E402

# 循环分组: 前缀首字母 -> 组名
CYCLES = [
    ("CG", "采购与付款"),
    ("GX", "工薪与人事"),
    ("SC", "生产与仓储"),
    ("SX", "销售与收款"),
    ("CZ", "筹资与投资"),
    ("TZ", "筹资与投资"),
    ("GZ", "固定资产及其他长期资产"),
    ("ZJ", "货币资金"),
]
CYCLE_ORDER = ["采购与付款", "工薪与人事", "生产与仓储", "销售与收款",
               "筹资与投资", "固定资产及其他长期资产", "货币资金"]
CYCLE_OF = {p: name for p, name in CYCLES}
MANUAL_NOTE = "手工模板，暂不支持自动填写"
MANUAL_PREFIXES = {"GX3", "SX6", "SX10", "SX15"}


def cycle_of(prefix):
    m = re.match(r"[A-Z]+", prefix)
    return CYCLE_OF.get(m.group(0), "其他") if m else "其他"


def template_display_name(prefix):
    path = engine.find_template_file(templates_dir(), prefix)
    if path:
        return os.path.splitext(os.path.basename(path))[0]
    return prefix


def load_settings():
    try:
        with open(SETTINGS_PATH, encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(data):
    try:
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except OSError:
        pass


class QueueWriter:
    """把引擎的 print 输出转到 GUI 日志队列。"""

    def __init__(self, q):
        self.q = q

    def write(self, text):
        for line in text.splitlines():
            if line.strip():
                log_to_file(line)
                self.q.put(("log", line))

    def flush(self):
        pass


class CheckRow(tk.Frame):
    """一行底稿：手绘复选框（圆角方框 + 白色对勾折线，绝不是 ×）
    + 前缀徽章 + 名称。整行可点，悬停高亮。"""

    BOX = 22  # 复选框边长

    def __init__(self, parent, prefix, name, var, manual, on_toggle):
        super().__init__(parent, bg=C_CARD)
        self.var = var
        self.manual = manual
        self.on_toggle = on_toggle
        self._hover = False

        self.box = tk.Canvas(self, width=self.BOX, height=self.BOX,
                             bg=C_CARD, highlightthickness=0)
        self.box.pack(side="left", padx=(10, 2), pady=5)
        badge = tk.Label(self, text=prefix, bg=C_ACCENT_SOFT,
                         fg=C_ACCENT_DARK, font=("", 10, "bold"),
                         width=5, anchor="center")
        badge.pack(side="left", padx=(6, 2))
        fg = C_MUTED if manual else C_TEXT
        self.name_lbl = tk.Label(self, text=name, bg=C_CARD, fg=fg,
                                 font=("", 10), anchor="w")
        self.name_lbl.pack(side="left", fill="x", expand=True, padx=(6, 4))
        if manual:
            tk.Label(self, text=MANUAL_NOTE, bg=C_CARD, fg="#94a3b8",
                     font=("", 9)).pack(side="right", padx=(4, 12))
        self._draw()
        self.var.trace_add("write", lambda *a: self._draw())
        if not manual:
            for w in (self, self.box, badge, self.name_lbl):
                w.bind("<Button-1>", lambda e: self.toggle())
                w.bind("<Enter>", lambda e: self._set_hover(True))
                w.bind("<Leave>", lambda e: self._set_hover(False))

    def toggle(self):
        self.var.set(not self.var.get())
        if self.on_toggle:
            self.on_toggle()

    def _set_hover(self, on):
        self._hover = on
        bg = C_HOVER if on else C_CARD
        self.configure(bg=bg)
        self.box.configure(bg=bg)
        # 前缀徽章保持浅蓝底不变，只改行底色和名称底色
        self.name_lbl.configure(bg=bg)

    def _draw(self):
        # 清单重建会销毁旧行，但 BooleanVar 的 trace 可能随后仍被触发
        # （如全选时对已销毁行 set）；已销毁直接跳过。
        if not self.box.winfo_exists():
            return
        c = self.box
        c.delete("all")
        checked = bool(self.var.get())
        if self.manual:
            # 手工模板：灰色空框，不可点
            c.create_rectangle(2, 2, self.BOX - 1, self.BOX - 1,
                               outline="#cbd5e1", width=1.5, fill="#f8fafc")
            return
        if checked:
            c.create_rectangle(2, 2, self.BOX - 1, self.BOX - 1,
                               outline=C_ACCENT, width=1.5, fill=C_ACCENT)
            # 白色对勾：两段折线，明确不是 ×
            c.create_line(6, 12, 10, 16, 16, 8, fill="white",
                          width=2.5, capstyle="round", joinstyle="round")
        else:
            c.create_rectangle(2, 2, self.BOX - 1, self.BOX - 1,
                               outline="#94a3b8", width=1.5, fill="white")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("审计底稿自动填写工具")
        self.geometry("1080x880")
        self.minsize(920, 720)
        self.configure(background=C_BG)
        self._setup_style()
        self.log_q = queue.Queue()
        self.running = False
        self.templates = []  # (prefix, display, cycle, manual, var)
        # 每组是否收起（默认全部展开；_apply_settings 会从 settings 恢复）
        self.collapsed = {cycle: False for cycle in CYCLE_ORDER}
        self.settings = load_settings()
        self._build_templates()
        self._build_ui()
        self._apply_settings()
        self.after(100, self._poll_log)
        # 滚轮：全局拦截，指针在清单区域内才滚动清单（见 _on_wheel）。
        self.bind_all("<MouseWheel>", self._on_wheel, add="+")
        self.bind_all("<Button-4>", self._on_wheel, add="+")
        self.bind_all("<Button-5>", self._on_wheel, add="+")

    def _setup_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background=C_BG)
        style.configure("Card.TFrame", background=C_CARD)
        style.configure("TLabel", background=C_BG, foreground=C_TEXT,
                        font=("", 10))
        style.configure("Card.TLabel", background=C_CARD, foreground=C_TEXT,
                        font=("", 10))
        style.configure("Muted.TLabel", background=C_BG, foreground=C_MUTED,
                        font=("", 9))
        style.configure("CardMuted.TLabel", background=C_CARD,
                        foreground=C_MUTED, font=("", 9))
        style.configure("TEntry", padding=6, font=("", 10),
                        fieldbackground="white")
        style.configure("TRadiobutton", background=C_CARD, font=("", 10))
        style.configure("TButton", padding=(12, 6), font=("", 10))
        style.configure("Accent.TButton", background=C_ACCENT,
                        foreground="white", font=("", 11, "bold"))
        style.map("Accent.TButton",
                  background=[("active", C_ACCENT_DARK),
                              ("disabled", "#93c5fd")],
                  foreground=[("disabled", "#e0e7ff")])
        style.configure("Link.TButton", padding=(4, 2), font=("", 9),
                        foreground=C_ACCENT, background=C_CARD,
                        borderwidth=0, relief="flat")
        style.map("Link.TButton", foreground=[("active", C_ACCENT_DARK)],
                  background=[("active", C_HOVER)])
        style.configure("Horizontal.TProgressbar", background=C_ACCENT,
                        troughcolor="#e2e8f0", thickness=10)
        style.configure("TScrollbar", background="#cbd5e1",
                        troughcolor="#f1f5f9", arrowcolor="#64748b")

    # ---------------- 模板清单 ----------------
    def _build_templates(self):
        for cfg in engine.CONFIG:
            prefix = cfg["prefix"]
            manual = cfg.get("type") == "skip"
            self.templates.append({
                "prefix": prefix,
                "display": template_display_name(prefix),
                "cycle": cycle_of(prefix),
                "manual": manual,
                "var": tk.BooleanVar(value=not manual),
            })

    # ---------------- 界面 ----------------
    def _build_ui(self):
        self._run_controls = []  # 运行期间禁用的控件，跑完恢复

        # ===== 顶栏 =====
        header = tk.Frame(self, bg=C_NAVY, height=66)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header, text="审计底稿自动填写工具", bg=C_NAVY, fg="white",
                 font=("", 16, "bold")).pack(side="left", padx=(18, 10),
                                              pady=14)
        tk.Label(header, text="金蝶序时账 + 科目余额表  →  审计底稿",
                 bg=C_NAVY, fg=C_NAVY_SUB, font=("", 10)).pack(
            side="left", pady=18)
        tk.Label(header, text=VERSION, bg="#24466b", fg="#dbeafe",
                 font=("", 9, "bold"), padx=8, pady=3).pack(
            side="right", padx=18, pady=20)

        # ===== 步骤条 =====
        steps = tk.Frame(self, bg=C_BG)
        steps.pack(fill="x", padx=16, pady=(12, 4))
        for i, txt in enumerate(("1  选择文件", "2  选择底稿", "3  开始填写")):
            pill = tk.Label(steps, text=txt, bg=C_ACCENT_SOFT,
                            fg=C_ACCENT_DARK, font=("", 10, "bold"),
                            padx=12, pady=4)
            pill.pack(side="left")
            if i < 2:
                tk.Label(steps, text="─ ─ ›", bg=C_BG, fg="#94a3b8",
                         font=("", 10)).pack(side="left", padx=6)

        main = tk.Frame(self, bg=C_BG)
        main.pack(fill="both", expand=True, padx=16, pady=8)
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=1)  # 底稿清单占满剩余高度

        # ===== 卡片 1：输入文件 =====
        card1 = tk.Frame(main, bg=C_CARD, highlightbackground=C_BORDER,
                         highlightthickness=1)
        card1.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        card1.grid_columnconfigure(1, weight=1)
        tk.Label(card1, text="输入文件", bg=C_CARD, fg=C_NAVY,
                 font=("", 12, "bold")).grid(row=0, column=0, sticky="w",
                                             padx=14, pady=(10, 2))
        # 模式切换：分段按钮
        mode_box = tk.Frame(card1, bg=C_CARD)
        mode_box.grid(row=0, column=1, sticky="e", padx=14, pady=(10, 2))
        self._mode_single_btn = tk.Button(
            mode_box, text="单家公司", font=("", 10, "bold"),
            relief="flat", padx=14, pady=5,
            command=lambda: self._set_mode("single"))
        self._mode_single_btn.pack(side="left")
        self._mode_batch_btn = tk.Button(
            mode_box, text="多公司批量", font=("", 10, "bold"),
            relief="flat", padx=14, pady=5,
            command=lambda: self._set_mode("batch"))
        self._mode_batch_btn.pack(side="left")
        self.mode = tk.StringVar(value="single")

        self.balance_var = tk.StringVar()
        self.journal_var = tk.StringVar()
        self.batch_var = tk.StringVar()
        self.company_var = tk.StringVar(value="示例公司")
        self.cutoff_var = tk.StringVar(value="2026-12-31")
        self.out_var = tk.StringVar(value=os.path.join(APP_DIR, "output"))

        self.single_frame = tk.Frame(card1, bg=C_CARD)
        self.single_frame.grid(row=1, column=0, columnspan=2, sticky="ew")
        self.single_frame.grid_columnconfigure(1, weight=1)
        tk.Label(self.single_frame, text="科目余额表", bg=C_CARD,
                 fg=C_TEXT, font=("", 10)).grid(row=0, column=0, sticky="e",
                                                padx=(14, 6), pady=5)
        ttk.Entry(self.single_frame, textvariable=self.balance_var).grid(
            row=0, column=1, sticky="ew", padx=2, pady=5)
        b1 = ttk.Button(self.single_frame, text="浏览…",
                        command=self._pick_balance)
        b1.grid(row=0, column=2, padx=(6, 14), pady=5)
        tk.Label(self.single_frame, text="序时账（可选）", bg=C_CARD,
                 fg=C_TEXT, font=("", 10)).grid(row=1, column=0, sticky="e",
                                                padx=(14, 6), pady=5)
        ttk.Entry(self.single_frame, textvariable=self.journal_var).grid(
            row=1, column=1, sticky="ew", padx=2, pady=5)
        b2 = ttk.Button(self.single_frame, text="浏览…",
                        command=self._pick_journal)
        b2.grid(row=1, column=2, padx=(6, 14), pady=5)
        tk.Label(self.single_frame,
                 text="序时账用于账龄、月度分析、抽样、截止测试；不选也能出明细底稿。",
                 bg=C_CARD, fg=C_MUTED, font=("", 9)).grid(
            row=2, column=1, sticky="w", padx=2, pady=(0, 8))
        self._run_controls += [b1, b2]

        self.batch_frame = tk.Frame(card1, bg=C_CARD)
        self.batch_frame.grid(row=1, column=0, columnspan=2, sticky="ew")
        self.batch_frame.grid_columnconfigure(1, weight=1)
        tk.Label(self.batch_frame, text="批量文件夹", bg=C_CARD,
                 fg=C_TEXT, font=("", 10)).grid(row=0, column=0, sticky="e",
                                                padx=(14, 6), pady=5)
        ttk.Entry(self.batch_frame, textvariable=self.batch_var).grid(
            row=0, column=1, sticky="ew", padx=2, pady=5)
        b3 = ttk.Button(self.batch_frame, text="浏览…",
                        command=self._pick_batch)
        b3.grid(row=0, column=2, padx=(6, 14), pady=5)
        tk.Label(self.batch_frame,
                 text="每家一个子文件夹，内放余额表 + 序时账；文件夹名可带 _YYYY-MM-DD 作截止日。",
                 bg=C_CARD, fg=C_MUTED, font=("", 9)).grid(
            row=1, column=1, sticky="w", padx=2, pady=(0, 8))
        self.batch_frame.grid_remove()
        self._run_controls += [b3]

        info = tk.Frame(card1, bg=C_CARD)
        info.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(2, 10))
        info.grid_columnconfigure(1, weight=1)
        info.grid_columnconfigure(3, weight=1)
        tk.Label(info, text="被审计单位", bg=C_CARD, fg=C_TEXT,
                 font=("", 10)).grid(row=0, column=0, sticky="e",
                                     padx=(14, 6), pady=5)
        ttk.Entry(info, textvariable=self.company_var).grid(
            row=0, column=1, sticky="ew", padx=2, pady=5)
        tk.Label(info, text="截止日", bg=C_CARD, fg=C_TEXT,
                 font=("", 10)).grid(row=0, column=2, sticky="e",
                                     padx=(10, 6), pady=5)
        ttk.Entry(info, textvariable=self.cutoff_var, width=14).grid(
            row=0, column=3, sticky="w", padx=2, pady=5)
        tk.Label(info, text="输出目录", bg=C_CARD, fg=C_TEXT,
                 font=("", 10)).grid(row=1, column=0, sticky="e",
                                     padx=(14, 6), pady=5)
        ttk.Entry(info, textvariable=self.out_var).grid(
            row=1, column=1, columnspan=2, sticky="ew", padx=2, pady=5)
        b4 = ttk.Button(info, text="浏览…", command=self._pick_out)
        b4.grid(row=1, column=3, sticky="w", padx=(6, 14), pady=5)
        self._run_controls += [b4]

        # ===== 卡片 2：选择底稿（占满剩余高度） =====
        card2 = tk.Frame(main, bg=C_CARD, highlightbackground=C_BORDER,
                         highlightthickness=1)
        card2.grid(row=1, column=0, sticky="nsew")
        card2.grid_columnconfigure(0, weight=1)
        card2.grid_rowconfigure(1, weight=1)
        head = tk.Frame(card2, bg=C_CARD)
        head.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 6))
        tk.Label(head, text="选择要出的底稿", bg=C_CARD, fg=C_NAVY,
                 font=("", 12, "bold")).pack(side="left")
        self.count_var = tk.StringVar()
        tk.Label(head, textvariable=self.count_var, bg=C_CARD,
                 fg=C_MUTED, font=("", 10)).pack(side="left", padx=(10, 0))
        ttk.Button(head, text="全部收起",
                   command=self._collapse_all).pack(side="right", padx=(4, 0))
        ttk.Button(head, text="全部展开",
                   command=self._expand_all).pack(side="right", padx=(4, 0))
        ttk.Button(head, text="全不选",
                   command=self._select_none).pack(side="right", padx=(4, 0))
        ttk.Button(head, text="全选",
                   command=self._select_all).pack(side="right")
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *a: self._rebuild_checklist())
        search = ttk.Entry(head, textvariable=self.search_var, width=24)
        search.pack(side="right", padx=(0, 10))
        tk.Label(head, text="搜索", bg=C_CARD, fg=C_MUTED,
                 font=("", 10)).pack(side="right", padx=(0, 4))
        self._update_count()

        list_wrap = tk.Frame(card2, bg=C_CARD)
        list_wrap.grid(row=1, column=0, sticky="nsew", padx=(6, 2), pady=(0, 8))
        list_wrap.grid_columnconfigure(0, weight=1)
        list_wrap.grid_rowconfigure(0, weight=1)
        self._check_canvas = tk.Canvas(list_wrap, bg=C_CARD,
                                       highlightthickness=0)
        self._check_scrollbar = ttk.Scrollbar(
            list_wrap, orient="vertical",
            command=self._check_canvas.yview)
        self.check_frame = tk.Frame(self._check_canvas, bg=C_CARD)
        self._check_win = self._check_canvas.create_window(
            (0, 0), window=self.check_frame, anchor="nw")
        self.check_frame.bind(
            "<Configure>",
            lambda e: self._check_canvas.configure(
                scrollregion=self._check_canvas.bbox("all")))
        self._check_canvas.bind(
            "<Configure>",
            lambda e: self._check_canvas.itemconfig(
                self._check_win, width=e.width))
        self._check_canvas.configure(yscrollcommand=self._check_scrollbar.set)
        self._check_canvas.grid(row=0, column=0, sticky="nsew")
        self._check_scrollbar.grid(row=0, column=1, sticky="ns")
        self._rebuild_checklist()

        # ===== 底部操作条 =====
        action = tk.Frame(main, bg=C_CARD, highlightbackground=C_BORDER,
                          highlightthickness=1)
        action.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        action.grid_columnconfigure(2, weight=1)
        self.run_btn = tk.Button(action, text="▶  开始填写",
                                 bg=C_ACCENT, fg="white",
                                 activebackground=C_ACCENT_DARK,
                                 activeforeground="white",
                                 font=("", 11, "bold"), relief="flat",
                                 padx=22, pady=9, command=self._run)
        self.run_btn.pack(side="left", padx=14, pady=10)
        ttk.Button(action, text="打开输出文件夹",
                   command=self._open_out).pack(side="left", padx=4)
        ttk.Button(action, text="查看运行日志",
                   command=self._open_log).pack(side="left", padx=4)
        self.progress = ttk.Progressbar(action, mode="determinate",
                                        length=200, maximum=100)
        self.progress.pack(side="left", padx=(14, 6), pady=10)
        self.pct_var = tk.StringVar(value="")
        tk.Label(action, textvariable=self.pct_var, bg=C_CARD,
                 fg=C_MUTED, font=("", 9), width=5).pack(side="left")
        self.status_var = tk.StringVar(value="就绪")
        tk.Label(action, textvariable=self.status_var, bg=C_CARD,
                 fg=C_NAVY, font=("", 10)).pack(side="left", padx=(8, 4))

        # ===== 运行日志（深色终端风，固定高度不抢空间） =====
        log_card = tk.Frame(main, bg=C_CARD, highlightbackground=C_BORDER,
                            highlightthickness=1)
        log_card.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        log_head = tk.Frame(log_card, bg=C_CARD)
        log_head.pack(fill="x")
        tk.Label(log_head, text="运行日志", bg=C_CARD, fg=C_NAVY,
                 font=("", 11, "bold")).pack(side="left", padx=14, pady=(8, 4))
        tk.Label(log_head, text="出错时先看这里，或点“查看运行日志”打开 run.log",
                 bg=C_CARD, fg=C_MUTED, font=("", 9)).pack(side="left",
                                                           pady=(8, 4))
        self.log_text = tk.Text(log_card, height=7, state="disabled",
                                font=("Consolas", 10), bg=C_LOG_BG,
                                fg=C_LOG_FG, relief="flat",
                                insertbackground="white")
        self.log_text.pack(fill="x", padx=10, pady=(0, 10))

        # ===== 底栏 =====
        tk.Label(self, text="数据仅在本地运行，不上传  ·  4 个手工模板（股份支付、递延所得税资产/负债、所得税费用）暂不支持自动填写",
                 bg=C_BG, fg=C_MUTED, font=("", 9)).pack(fill="x", padx=16,
                                                         pady=(0, 8))
        self._update_mode_buttons()

    # ---------------- 滚轮（核心修复） ----------------
    def _on_wheel(self, event):
        """全局滚轮拦截：只有指针落在清单区域内才滚动清单。
        旧版只在 Canvas 上绑 <MouseWheel>，鼠标停在复选框/标签上时
        事件到不了 Canvas，所以清单滑不动。"""
        if not hasattr(self, "_check_canvas"):
            return
        w = self.winfo_containing(event.x_root, event.y_root)
        if w is None:
            return
        cur = w
        inside = False
        while cur is not None:
            if cur is self._check_canvas or cur is self.check_frame:
                inside = True
                break
            if cur is self._check_scrollbar:
                return  # 停在滚动条上：让滚动条自己处理
            cur = getattr(cur, "master", None)
        if not inside:
            return
        if event.num == 4:
            delta = -1
        elif event.num == 5:
            delta = 1
        else:
            delta = -1 * (event.delta // 120) if event.delta else 0
        if delta:
            self._check_canvas.yview_scroll(delta, "units")
        return "break"

    def _set_mode(self, mode):
        self.mode.set(mode)
        self._on_mode()
        self._update_mode_buttons()

    def _update_mode_buttons(self):
        active = {"bg": C_ACCENT, "fg": "white"}
        inactive = {"bg": "#e8edf3", "fg": "#334155"}
        if self.mode.get() == "batch":
            self._mode_batch_btn.configure(**active)
            self._mode_single_btn.configure(**inactive)
        else:
            self._mode_single_btn.configure(**active)
            self._mode_batch_btn.configure(**inactive)

    def _apply_settings(self):
        """恢复上次使用的文件/截止日/单位/勾选（只恢复仍存在的文件路径）。"""
        s = self.settings
        if s.get("mode") in ("single", "batch"):
            self.mode.set(s["mode"])
            self._on_mode()
            self._update_mode_buttons()
        for var, key in ((self.balance_var, "balance"),
                         (self.journal_var, "journal"),
                         (self.batch_var, "batch"),
                         (self.out_var, "out")):
            val = s.get(key)
            if val and (os.path.isfile(val) or os.path.isdir(val)):
                var.set(val)
        if s.get("company"):
            self.company_var.set(s["company"])
        if s.get("cutoff"):
            self.cutoff_var.set(s["cutoff"])
        saved = s.get("selected")
        if isinstance(saved, list):
            wanted = set(saved)
            for t in self.templates:
                if not t["manual"]:
                    t["var"].set(t["prefix"] in wanted)
        collapsed = s.get("collapsed")
        if isinstance(collapsed, list):
            hidden = set(collapsed)
            for cycle in CYCLE_ORDER:
                self.collapsed[cycle] = cycle in hidden
            self._rebuild_checklist()
        self._update_count()

    def _persist_settings(self, selected):
        save_settings({
            "mode": self.mode.get(),
            "balance": self.balance_var.get().strip(),
            "journal": self.journal_var.get().strip(),
            "batch": self.batch_var.get().strip(),
            "company": self.company_var.get().strip(),
            "cutoff": self.cutoff_var.get().strip(),
            "out": self.out_var.get().strip(),
            "selected": selected,
            "collapsed": [c for c in CYCLE_ORDER if self.collapsed.get(c)],
        })

    # ---------------- 勾选清单（分组可收缩） ----------------
    def _save_collapsed_state(self):
        """折叠状态单独记入 settings.json（不依赖点开始填写才保存）。"""
        data = load_settings()
        data["collapsed"] = [c for c in CYCLE_ORDER if self.collapsed.get(c)]
        save_settings(data)

    def _toggle_cycle(self, cycle):
        self.collapsed[cycle] = not self.collapsed.get(cycle, False)
        self._save_collapsed_state()
        self._rebuild_checklist(preserve_scroll=True)

    def _expand_all(self):
        for cycle in CYCLE_ORDER:
            self.collapsed[cycle] = False
        self._save_collapsed_state()
        self._rebuild_checklist(preserve_scroll=True)

    def _collapse_all(self):
        for cycle in CYCLE_ORDER:
            self.collapsed[cycle] = True
        self._save_collapsed_state()
        self._rebuild_checklist(preserve_scroll=True)

    def _rebuild_checklist(self, preserve_scroll=False):
        # 记住当前滚动位置：点收起/展开时不跳回顶部；搜索时重置到顶部。
        try:
            yview = self._check_canvas.yview()[0] if preserve_scroll else 0.0
        except (tk.TclError, AttributeError):
            yview = 0.0
        for w in self.check_frame.winfo_children():
            w.destroy()
        keyword = self.search_var.get().strip().lower()
        for cycle in CYCLE_ORDER:
            items = [t for t in self.templates if t["cycle"] == cycle]
            if keyword:
                items = [t for t in items
                         if keyword in t["display"].lower()
                         or keyword in t["prefix"].lower()]
            if not items:
                continue
            # 搜索时有匹配的组自动展开（不改保存的折叠状态，清掉搜索即恢复）
            is_collapsed = bool(self.collapsed.get(cycle)) and not keyword
            arrow = "▸" if is_collapsed else "▾"
            head = tk.Frame(self.check_frame, bg=C_CARD)
            head.pack(fill="x", padx=4, pady=(8, 2))
            tk.Frame(head, bg=C_ACCENT, width=4).pack(side="left",
                                                      fill="y", padx=(6, 0))
            arrow_lbl = tk.Label(head, text=arrow, bg=C_CARD, fg=C_ACCENT,
                                 font=("", 11, "bold"), width=2)
            arrow_lbl.pack(side="left")
            n_sel = sum(1 for t in items if t["var"].get())
            n_tot = sum(1 for t in items if not t["manual"])
            name_lbl = tk.Label(head, text=f"{cycle}", bg=C_CARD, fg=C_NAVY,
                                font=("", 11, "bold"))
            name_lbl.pack(side="left", padx=(2, 4))
            count_lbl = tk.Label(head, text=f"已选 {n_sel}/{n_tot}", bg=C_CARD,
                                 fg=C_MUTED, font=("", 9))
            count_lbl.pack(side="left")
            ttk.Button(head, text="全选本组", style="Link.TButton",
                       command=lambda c=cycle: self._select_group(c, True)).pack(
                side="right", padx=2)
            ttk.Button(head, text="清空本组", style="Link.TButton",
                       command=lambda c=cycle: self._select_group(c, False)).pack(
                side="right", padx=2)
            # 点标题区（箭头/组名/已选数）收起或展开该组；
            # 全选/清空按钮是独立控件，点的不是标题，不触发切换。
            for w in (head, arrow_lbl, name_lbl, count_lbl):
                w.bind("<Button-1>",
                       lambda e, c=cycle: self._toggle_cycle(c))
                w.configure(cursor="hand2")
            if is_collapsed:
                # 收起：只隐藏本组行，勾选状态存在 templates 的 BooleanVar 里，
                # 不会被销毁/重建影响。
                continue
            for t in items:
                label = t["display"]
                if label.startswith(t["prefix"]):
                    label = label[len(t["prefix"]):].lstrip(" -_")
                row = CheckRow(self.check_frame, t["prefix"], label,
                               t["var"], t["manual"], self._update_count)
                row.pack(fill="x", padx=4)
                tk.Frame(self.check_frame, bg=C_ROW_LINE,
                         height=1).pack(fill="x", padx=14)
        self._update_count()
        # 重建后立即重算滚动区域，否则收起后画布还按旧高度滚动，
        # 会出现大片空白或滚不到底；再恢复滚动位置。
        self.check_frame.update_idletasks()
        self._check_canvas.configure(
            scrollregion=self._check_canvas.bbox("all"))
        self._check_canvas.yview_moveto(min(max(yview, 0.0), 1.0))

    def _update_count(self):
        n = sum(1 for t in self.templates if t["var"].get())
        total = sum(1 for t in self.templates if not t["manual"])
        self.count_var.set(f"已选 {n} / {total}  ·  手工模板 {len(MANUAL_PREFIXES)} 个不可选")

    def _select_all(self):
        for t in self.templates:
            if not t["manual"]:
                t["var"].set(True)
        self._rebuild_checklist()

    def _select_none(self):
        for t in self.templates:
            if not t["manual"]:
                t["var"].set(False)
        self._rebuild_checklist()

    def _select_group(self, cycle, value):
        for t in self.templates:
            if t["cycle"] == cycle and not t["manual"]:
                t["var"].set(value)
        self._rebuild_checklist()

    # ---------------- 文件选择 ----------------
    def _on_mode(self):
        if self.mode.get() == "batch":
            self.single_frame.grid_remove()
            self.batch_frame.grid()
        else:
            self.batch_frame.grid_remove()
            self.single_frame.grid()

    def _pick_balance(self):
        path = filedialog.askopenfilename(
            title="选择科目余额表", filetypes=[("Excel", "*.xlsx"), ("全部", "*.*")])
        if path:
            self.balance_var.set(path)

    def _pick_journal(self):
        path = filedialog.askopenfilename(
            title="选择序时账", filetypes=[("Excel", "*.xlsx"), ("全部", "*.*")])
        if path:
            self.journal_var.set(path)

    def _pick_batch(self):
        path = filedialog.askdirectory(title="选择批量文件夹")
        if path:
            self.batch_var.set(path)

    def _pick_out(self):
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.out_var.set(path)

    def _open_path(self, path):
        """不用 shell 打开文件/文件夹（避免路径里的引号、& 等字符被执行）。"""
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa: S606
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])

    def _open_log(self):
        if not os.path.isfile(LOG_PATH):
            self._warn("提示", "还没有运行日志（run.log），先点“开始填写”。")
            return
        self._open_path(LOG_PATH)

    def _open_out(self):
        out = self.out_var.get().strip()
        if not os.path.isdir(out):
            messagebox.showinfo("提示", "输出文件夹还不存在，先运行一次。",
                                parent=self)
            return
        self._open_path(out)

    # ---------------- 运行 ----------------
    def _append_log(self, text):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", text + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _set_status(self, text):
        self.status_var.set(text)

    def _poll_log(self):
        try:
            while True:
                kind, text = self.log_q.get_nowait()
                if kind == "log":
                    self._append_log(text)
                    # 引擎每张底稿打印 "  [i/N] 前缀 ..."：据此推进进度条
                    m = re.match(r"\s*\[(\d+)/(\d+)\]\s*(\S+)", text)
                    if m:
                        i, n, prefix = int(m.group(1)), int(m.group(2)), m.group(3)
                        self.progress["maximum"] = n
                        self.progress["value"] = i
                        self.pct_var.set(f"{int(i * 100 / n)}%")
                        self._set_status(f"正在填 {prefix}（{i}/{n}）…")
                elif kind == "done":
                    self._on_done(text)
        except queue.Empty:
            pass
        except Exception:  # noqa: BLE001 - 日志轮询绝不能把界面卡死
            log_to_file("日志轮询出错：\n" + traceback.format_exc())
        self.after(100, self._poll_log)

    def _set_running(self, running):
        self.running = running
        state = "disabled" if running else "normal"
        self.run_btn.configure(state=state)
        if running:
            self.run_btn.configure(bg="#93c5fd")
        else:
            self.run_btn.configure(bg=C_ACCENT)
        for w in self._run_controls:
            w.configure(state=state)

    def _on_done(self, text):
        self._set_running(False)
        # 注意：不要调 progress.stop()——它会把确定模式进度条的值清零。
        self.progress["value"] = self.progress["maximum"]
        self.pct_var.set("100%")
        self._append_log(text)
        log_to_file(text)
        self._set_status("完成" if not text.startswith("运行出错") else "出错，见运行日志")
        self._bring_to_front()
        if text.startswith("运行出错"):
            messagebox.showerror("出错", text, parent=self)
        else:
            messagebox.showinfo("完成", text, parent=self)

    def _bring_to_front(self):
        try:
            self.deiconify()
            self.lift()
            self.attributes("-topmost", True)
            self.after(500, lambda: self.attributes("-topmost", False))
            self.focus_force()
        except tk.TclError:
            pass

    def _warn(self, title, text):
        """Validation error: visible in the log area + run.log, not only
        in a messagebox (a messagebox can hide behind the main window in
        the --windowed exe, which looked like 'no response')."""
        self._append_log(f"【{title}】{text}")
        log_to_file(f"【{title}】{text}")
        self._set_status(f"{title}：{text.splitlines()[0][:40]}")
        self._bring_to_front()
        messagebox.showwarning(title, text, parent=self)

    def _valid_cutoff(self, cutoff):
        """YYYY-MM-DD 且是真实日期（2026-13-99 这类也要拦住）。"""
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", cutoff):
            return False
        try:
            datetime.date.fromisoformat(cutoff)
        except ValueError:
            return False
        return True

    def _run(self):
        if self.running:
            return
        selected = [t["prefix"] for t in self.templates if t["var"].get()]
        if not selected:
            self._warn("提示", "请至少勾选一个底稿。")
            return
        cutoff = self.cutoff_var.get().strip()
        if not self._valid_cutoff(cutoff):
            self._warn("提示", "截止日应为真实日期，格式 YYYY-MM-DD，如 2026-12-31。")
            return
        tpl_dir = templates_dir()
        log_to_file(f"开始填写：模板目录 {tpl_dir} "
                    f"({'存在' if os.path.isdir(tpl_dir) else '不存在'})")
        if not os.path.isdir(tpl_dir):
            searched = "\n".join("- " + d for d in templates_search_dirs())
            self._warn("错误",
                       "找不到 templates 模板目录，请确认 exe 和 templates 文件夹"
                       "在同一目录下。\n已查找：\n" + searched)
            return
        out_dir = self.out_var.get().strip() or os.path.join(APP_DIR, "output")
        try:
            os.makedirs(out_dir, exist_ok=True)
            probe = os.path.join(out_dir, ".write_test")
            with open(probe, "w", encoding="utf-8") as f:
                f.write("ok")
            os.remove(probe)
        except OSError:
            self._warn("错误", f"输出目录不可写：{out_dir}\n请换一个输出目录，或关闭正在占用它的 Excel。")
            return
        only = ",".join(selected)
        if self.mode.get() == "batch":
            batch_dir = self.batch_var.get().strip()
            if not batch_dir or not os.path.isdir(batch_dir):
                self._warn("提示", "请选择批量文件夹。")
                return
            job = ("batch", batch_dir, tpl_dir, out_dir, cutoff, only)
        else:
            balance = self.balance_var.get().strip()
            if not balance or not os.path.isfile(balance):
                self._warn("提示", "请选择科目余额表文件（点“选择…”按钮选文件）。")
                return
            journal = self.journal_var.get().strip() or None
            if journal and not os.path.isfile(journal):
                self._warn("提示", "序时账文件不存在，请重新选择。")
                return
            if journal and os.path.abspath(balance) == os.path.abspath(journal):
                self._warn("提示", "科目余额表和序时账选了同一个文件，请重新选择。")
                return
            job = ("single", balance, journal, tpl_dir, out_dir,
                   cutoff, self.company_var.get().strip() or "（示例）", only)
        # 输出目录里已有上次的底稿：先确认再覆盖
        existing = [p for p in os.listdir(out_dir)
                    if p.endswith(".xlsx")] if os.path.isdir(out_dir) else []
        if existing:
            self._bring_to_front()
            if not messagebox.askyesno(
                    "确认覆盖",
                    f"输出目录已有 {len(existing)} 个 xlsx 文件，"
                    "开始填写会覆盖同名底稿。\n确定继续吗？", parent=self):
                self._append_log("已取消（输出目录已有文件）。")
                return
        self._persist_settings(selected)
        self._set_running(True)
        self.progress["maximum"] = len(selected)
        self.progress["value"] = 0
        self.pct_var.set("0%")
        self._set_status(f"开始填写，已选 {len(selected)} 个底稿…")
        self._append_log(f"开始填写，已选 {len(selected)} 个底稿…")
        threading.Thread(target=self._worker, args=(job,), daemon=True).start()

    def _worker(self, job):
        log_to_file("工作线程已启动")
        if job[0] == "batch":
            log_to_file(f"正在读取批量文件夹：{job[1]}")
        else:
            log_to_file(f"正在读取余额表：{job[1]}")
            if job[2]:
                log_to_file(f"正在读取序时账：{job[2]}")
        writer = QueueWriter(self.log_q)
        old_stdout = sys.stdout
        sys.stdout = writer
        try:
            if job[0] == "batch":
                _, batch_dir, tpl_dir, out_dir, cutoff, only = job
                agg = engine.run_batch(batch_dir, tpl_dir, out_dir,
                                       cutoff, only=only)
                ok = len(agg["companies"])
                failed = len(agg["failed"])
                msg = (f"批量完成：{ok} 家成功，{failed} 家失败。"
                       f"汇总见 output/填写汇总-全部公司.json")
                if failed:
                    msg += " 失败：" + "；".join(
                        f"{k}：{v}" for k, v in agg["failed"].items())
            else:
                (_, balance, journal, tpl_dir, out_dir,
                 cutoff, company, only) = job
                summary, _ = engine.run_company(
                    balance, journal, tpl_dir, out_dir, cutoff, company,
                    only=only, progress=True)
                msg = (f"完成：填好 {len(summary['filled'])} 个底稿，"
                       f"跳过 {len(summary['skipped'])} 个。"
                       f"汇总见 output/填写汇总.json")
                if summary["skipped"]:
                    msg += " 跳过原因见汇总文件。"
            self.log_q.put(("done", msg))
        except Exception as e:  # noqa: BLE001
            tb = traceback.format_exc()
            log_to_file("运行出错（完整堆栈）：\n" + tb)
            self.log_q.put(("done", f"运行出错：{e}\n详情见 run.log"))
        finally:
            sys.stdout = old_stdout


if __name__ == "__main__":
    log_to_file("=" * 60)
    log_to_file("审计底稿自动填写工具启动")
    log_to_file(f"模板目录：{templates_dir()} "
                f"({'存在' if os.path.isdir(templates_dir()) else '不存在'})")
    App().mainloop()
