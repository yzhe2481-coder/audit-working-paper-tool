#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""审计底稿自动填写工具 - 图形界面（Windows）
双击 exe 或 audit_gui.bat 启动。依赖: Python 3 + openpyxl + customtkinter
（启动器会自动安装）。数据只在本地运行，不上传。

用法:
  1. 选科目余额表（必填）、序时账（可选，用于账龄/月度分析/抽样/截止测试）。
     或选"批量文件夹"模式：文件夹下每家公司一个子文件夹。
  2. 填被审计单位、会计报表截止日。
  3. 在下方勾选要出的底稿（按循环分组，可全选/全不选/搜索过滤）。
  4. 点"开始填写"，跑完点"打开输出文件夹"查看。
  5. 出错时看运行日志（exe 旁边的 run.log，或点"查看运行日志"）。

界面说明（v1.0.8，CustomTkinter 重设计）:
  v1.0.7 的 tkinter/Fluent 风格已经走到天花板：手绘复选框、Canvas 滚轮
  拦截、ttk 样式补丁都是在给 tkinter 打补丁。v1.0.8 改用 CustomTkinter：
  - 原生圆角控件：CTkButton / CTkEntry / CTkCheckBox / CTkProgressBar /
    CTkTextbox / CTkScrollableFrame，圆角、悬停、选中态都是框架自带的，
    不再手绘、不再拦截滚轮（CTkScrollableFrame 自带滚轮滚动）。
  - 一套克制的配色：浅灰冷色页面底 #f4f6f8、白色卡片 + 1px 细边、
    唯一主色现代蓝 #2563eb、选中卡片浅蓝底 #e8effd + 蓝边。
  - 字号层级 20 标题 / 12 分组 / 11 正文 / 10 辅助，Segoe UI（Win11）
    / 系统默认字体回退。
  - 底稿选择仍是响应式卡片网格：超宽屏 5 列、宽屏 4 列、常规 3 列、
    中屏 2 列、窄屏 1 列，整张卡可点，选中态整卡变浅蓝底 + 蓝边；
    分组可收缩，折叠状态记入 settings.json；搜索时有匹配的分组自动展开。
    全屏/最大化时网格按新宽度重排（防抖 + 防重入，勾选与滚动位置保留），
    清单可视区随窗口长高，不重叠、不留白、不抛错。
  - 打包：PyInstaller 需加 --collect-all customtkinter（见
    BUILD-WINDOWS-EXE.md 里的新 workflow YAML）。
"""
import datetime
import json
import os
import queue
import re
import subprocess
import sys
import threading
import traceback
from tkinter import filedialog, messagebox

import customtkinter as ctk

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
VERSION = "v1.0.9"

# ---------------- 配色：浅灰冷色底 + 白卡 + 现代蓝主色 ----------------
C_BG = "#f4f6f8"        # 页面底色
C_CARD = "#ffffff"      # 卡片底色
C_ACCENT = "#2563eb"    # 主色（现代蓝）
C_ACCENT_HOVER = "#1d4ed8"
C_ACCENT_DARK = "#1e40af"
C_ACCENT_SOFT = "#e8effd"  # 选中卡片 / 徽章底
C_ACCENT_BORDER = "#93b4f5"
C_TEXT = "#111827"
C_MUTED = "#6b7280"
C_BORDER = "#e3e8ee"
C_HOVER = "#f8fafc"
C_LOG_BG = "#0f172a"
C_LOG_FG = "#e2e8f0"
C_DISABLED_BG = "#f1f5f9"

FONT_FAMILY = "Segoe UI"


def _font(size, weight="normal"):
    return ctk.CTkFont(family=FONT_FAMILY, size=size, weight=weight)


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
MANUAL_NOTE = "手工模板"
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


class CheckCard(ctk.CTkFrame):
    """一张底稿卡片：CTkCheckBox + 前缀徽章 + 名称。
    选中态整张卡变浅蓝底 + 蓝边。整卡可点，悬停高亮。"""

    def __init__(self, parent, prefix, name, var, manual, on_toggle):
        super().__init__(parent, fg_color=C_CARD, border_width=1,
                         border_color=C_BORDER, corner_radius=10)
        self.var = var
        self.manual = manual
        self.on_toggle = on_toggle
        self._hover = False

        self.checkbox = ctk.CTkCheckBox(
            self, text="", variable=var, width=20, height=20,
            checkbox_width=20, checkbox_height=20, border_width=2,
            fg_color=C_ACCENT, hover_color=C_ACCENT_HOVER,
            checkmark_color="white", border_color="#94a3b8",
            state="disabled" if manual else "normal",
            command=self._on_check)
        self.checkbox.grid(row=0, column=0, padx=(12, 2), pady=12, sticky="w")
        self.badge = ctk.CTkLabel(
            self, text=prefix, font=_font(11, "bold"),
            text_color=C_ACCENT_DARK if not manual else C_MUTED,
            fg_color=C_ACCENT_SOFT if not manual else "#f1f5f9",
            corner_radius=6, width=52, height=24)
        self.badge.grid(row=0, column=1, padx=(4, 2), pady=12, sticky="w")
        fg = C_MUTED if manual else C_TEXT
        self.name_lbl = ctk.CTkLabel(
            self, text=name, font=_font(11), text_color=fg,
            anchor="w", wraplength=210, justify="left")
        self.name_lbl.grid(row=0, column=2, padx=(4, 6), pady=12,
                           sticky="w")
        self.grid_columnconfigure(2, weight=1)
        if manual:
            ctk.CTkLabel(self, text=MANUAL_NOTE, font=_font(10),
                         text_color="#9ca3af").grid(
                row=0, column=3, padx=(2, 12), pady=12, sticky="e")
        self._apply_state()
        if not manual:
            # 注意：不要给 checkbox 本身绑 <Button-1>——CTkCheckBox 自己
            # 处理点击并翻转 var，再绑一次会翻两次等于没选。
            for w in (self, self.badge, self.name_lbl):
                w.bind("<Button-1>", lambda e: self.toggle(), add="+")
                w.bind("<Enter>", lambda e: self._set_hover(True), add="+")
                w.bind("<Leave>", lambda e: self._set_hover(False), add="+")

    def _on_check(self):
        # CTkCheckBox 已自己翻转了 var；只刷新卡片样式并通知计数。
        self._apply_state()
        if self.on_toggle:
            self.on_toggle()

    def toggle(self):
        self.var.set(not self.var.get())
        self._apply_state()
        if self.on_toggle:
            self.on_toggle()

    def _set_hover(self, on):
        self._hover = on
        self._apply_state()

    def _apply_state(self):
        if not self.winfo_exists():
            return
        checked = bool(self.var.get()) and not self.manual
        if self.manual:
            bg, border = C_DISABLED_BG, "#e8e8e8"
        elif checked:
            bg, border = C_ACCENT_SOFT, C_ACCENT
        elif self._hover:
            bg, border = C_HOVER, "#cbd5e1"
        else:
            bg, border = C_CARD, C_BORDER
        self.configure(fg_color=bg, border_color=border)


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("审计底稿自动填写工具")
        self.geometry("1160x900")
        self.minsize(860, 680)
        self.configure(fg_color=C_BG)
        self.log_q = queue.Queue()
        self.running = False
        self.templates = []  # (prefix, display, cycle, manual, var)
        # 每组是否收起（默认全部展开；_apply_settings 会从 settings 恢复）
        self.collapsed = {cycle: False for cycle in CYCLE_ORDER}
        self.settings = load_settings()
        self._grid_cols_cached = 3
        self._relayout_after = None
        self._relayout_busy = False  # 防重入：重建清单时不再触发新的重建
        self._relayout_pending = False  # 重建期间又有尺寸变化：重建完再补一次
        self._build_templates()
        self._build_ui()
        self._apply_settings()
        self.after(100, self._poll_log)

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
                "var": ctk.BooleanVar(value=not manual),
            })

    # ---------------- 界面 ----------------
    def _build_ui(self):
        self._run_controls = []  # 运行期间禁用的控件，跑完恢复

        # ===== 顶栏：白底 + 标题 + 版本徽章 =====
        header = ctk.CTkFrame(self, fg_color=C_CARD, border_width=1,
                              border_color=C_BORDER, corner_radius=0,
                              height=64)
        header.pack(fill="x")
        header.pack_propagate(False)
        ctk.CTkLabel(header, text="审计底稿自动填写工具",
                     font=_font(20, "bold"), text_color=C_TEXT).pack(
            side="left", padx=(20, 12), pady=16)
        ctk.CTkLabel(header, text="金蝶序时账 + 科目余额表  →  审计底稿",
                     font=_font(11), text_color=C_MUTED).pack(
            side="left", pady=20)
        ctk.CTkLabel(header, text=VERSION, font=_font(10, "bold"),
                     text_color=C_ACCENT_DARK, fg_color=C_ACCENT_SOFT,
                     corner_radius=8, padx=10, pady=4).pack(
            side="right", padx=20, pady=20)

        # ===== 步骤指示：数字 + 文字，轻量不抢戏 =====
        steps = ctk.CTkFrame(self, fg_color="transparent")
        steps.pack(fill="x", padx=20, pady=(14, 4))
        for i, txt in enumerate(("选择文件", "选择底稿", "开始填写")):
            ctk.CTkLabel(steps, text=str(i + 1), font=_font(11, "bold"),
                         text_color="white", fg_color=C_ACCENT,
                         corner_radius=11, width=22, height=22).pack(
                side="left")
            ctk.CTkLabel(steps, text=txt, font=_font(11, "bold"),
                         text_color=C_TEXT).pack(side="left", padx=(6, 2))
            if i < 2:
                ctk.CTkLabel(steps, text="───", font=_font(11),
                             text_color="#cbd5e1").pack(side="left", padx=10)

        main = ctk.CTkFrame(self, fg_color="transparent")
        main.pack(fill="both", expand=True, padx=20, pady=8)
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=1)  # 底稿清单占满剩余高度

        # ===== 卡片 1：输入文件 =====
        card1 = ctk.CTkFrame(main, fg_color=C_CARD, border_width=1,
                             border_color=C_BORDER, corner_radius=12)
        card1.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        card1.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(card1, text="输入文件", font=_font(13, "bold"),
                     text_color=C_TEXT).grid(row=0, column=0, sticky="w",
                                             padx=16, pady=(14, 6))
        # 模式切换：分段式切换。CTkSegmentedButton 只有一个 text_color，
        # 选中段白字/未选中段深灰字做不到，所以用两个 CTkButton 自己拼，
        # 选中态蓝底白字，未选中态浅灰底深灰字。
        mode_box = ctk.CTkFrame(card1, fg_color="#eef2f7", corner_radius=8)
        mode_box.grid(row=0, column=1, sticky="e", padx=16, pady=(14, 6))
        self._mode_single_btn = ctk.CTkButton(
            mode_box, text="单家公司", font=_font(11, "bold"),
            corner_radius=7, height=30, width=96,
            command=lambda: self._set_mode("single"))
        self._mode_single_btn.pack(side="left", padx=2, pady=2)
        self._mode_batch_btn = ctk.CTkButton(
            mode_box, text="多公司批量", font=_font(11, "bold"),
            corner_radius=7, height=30, width=96,
            command=lambda: self._set_mode("batch"))
        self._mode_batch_btn.pack(side="left", padx=2, pady=2)
        self.mode = ctk.StringVar(value="single")

        self.balance_var = ctk.StringVar()
        self.journal_var = ctk.StringVar()
        self.batch_var = ctk.StringVar()
        self.company_var = ctk.StringVar(value="示例公司")
        self.cutoff_var = ctk.StringVar(value="2026-12-31")
        self.out_var = ctk.StringVar(value=os.path.join(APP_DIR, "output"))

        self.single_frame = ctk.CTkFrame(card1, fg_color="transparent")
        self.single_frame.grid(row=1, column=0, columnspan=2, sticky="ew")
        self.single_frame.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(self.single_frame, text="科目余额表",
                     font=_font(11), text_color=C_TEXT).grid(
            row=0, column=0, sticky="e", padx=(16, 8), pady=6)
        ctk.CTkEntry(self.single_frame, textvariable=self.balance_var,
                     font=_font(11), height=34, corner_radius=8,
                     border_color=C_BORDER).grid(row=0, column=1,
                                                 sticky="ew", padx=2, pady=6)
        b1 = self._ghost_button(self.single_frame, "浏览…", self._pick_balance)
        b1.grid(row=0, column=2, padx=(8, 16), pady=6)
        ctk.CTkLabel(self.single_frame, text="序时账（可选）",
                     font=_font(11), text_color=C_TEXT).grid(
            row=1, column=0, sticky="e", padx=(16, 8), pady=6)
        ctk.CTkEntry(self.single_frame, textvariable=self.journal_var,
                     font=_font(11), height=34, corner_radius=8,
                     border_color=C_BORDER).grid(row=1, column=1,
                                                 sticky="ew", padx=2, pady=6)
        b2 = self._ghost_button(self.single_frame, "浏览…", self._pick_journal)
        b2.grid(row=1, column=2, padx=(8, 16), pady=6)
        ctk.CTkLabel(self.single_frame,
                     text="序时账用于账龄、月度分析、抽样、截止测试；不选也能出明细底稿。",
                     font=_font(10), text_color=C_MUTED).grid(
            row=2, column=1, sticky="w", padx=2, pady=(0, 10))
        self._run_controls += [b1, b2]

        self.batch_frame = ctk.CTkFrame(card1, fg_color="transparent")
        self.batch_frame.grid(row=1, column=0, columnspan=2, sticky="ew")
        self.batch_frame.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(self.batch_frame, text="批量文件夹",
                     font=_font(11), text_color=C_TEXT).grid(
            row=0, column=0, sticky="e", padx=(16, 8), pady=6)
        ctk.CTkEntry(self.batch_frame, textvariable=self.batch_var,
                     font=_font(11), height=34, corner_radius=8,
                     border_color=C_BORDER).grid(row=0, column=1,
                                                 sticky="ew", padx=2, pady=6)
        b3 = self._ghost_button(self.batch_frame, "浏览…", self._pick_batch)
        b3.grid(row=0, column=2, padx=(8, 16), pady=6)
        ctk.CTkLabel(self.batch_frame,
                     text="每家一个子文件夹，内放余额表 + 序时账；文件夹名可带 _YYYY-MM-DD 作截止日。",
                     font=_font(10), text_color=C_MUTED).grid(
            row=1, column=1, sticky="w", padx=2, pady=(0, 10))
        self.batch_frame.grid_remove()
        self._run_controls += [b3]

        info = ctk.CTkFrame(card1, fg_color="transparent")
        info.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(2, 12))
        info.grid_columnconfigure(1, weight=1)
        info.grid_columnconfigure(3, weight=1)
        ctk.CTkLabel(info, text="被审计单位", font=_font(11),
                     text_color=C_TEXT).grid(row=0, column=0, sticky="e",
                                             padx=(16, 8), pady=6)
        ctk.CTkEntry(info, textvariable=self.company_var, font=_font(11),
                     height=34, corner_radius=8,
                     border_color=C_BORDER).grid(row=0, column=1, sticky="ew",
                                                 padx=2, pady=6)
        ctk.CTkLabel(info, text="截止日", font=_font(11),
                     text_color=C_TEXT).grid(row=0, column=2, sticky="e",
                                             padx=(12, 8), pady=6)
        ctk.CTkEntry(info, textvariable=self.cutoff_var, width=130,
                     font=_font(11), height=34, corner_radius=8,
                     border_color=C_BORDER).grid(row=0, column=3, sticky="w",
                                                 padx=2, pady=6)
        ctk.CTkLabel(info, text="输出目录", font=_font(11),
                     text_color=C_TEXT).grid(row=1, column=0, sticky="e",
                                             padx=(16, 8), pady=6)
        ctk.CTkEntry(info, textvariable=self.out_var, font=_font(11),
                     height=34, corner_radius=8,
                     border_color=C_BORDER).grid(row=1, column=1,
                                                 columnspan=2, sticky="ew",
                                                 padx=2, pady=6)
        b4 = self._ghost_button(info, "浏览…", self._pick_out)
        b4.grid(row=1, column=3, sticky="w", padx=(8, 16), pady=6)
        self._run_controls += [b4]

        # ===== 卡片 2：选择底稿（占满剩余高度） =====
        card2 = ctk.CTkFrame(main, fg_color=C_CARD, border_width=1,
                             border_color=C_BORDER, corner_radius=12)
        card2.grid(row=1, column=0, sticky="nsew")
        card2.grid_columnconfigure(0, weight=1)
        card2.grid_rowconfigure(1, weight=1)
        head = ctk.CTkFrame(card2, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 8))
        ctk.CTkLabel(head, text="选择要出的底稿", font=_font(13, "bold"),
                     text_color=C_TEXT).pack(side="left")
        self.count_var = ctk.StringVar()
        ctk.CTkLabel(head, textvariable=self.count_var, font=_font(11),
                     text_color=C_MUTED).pack(side="left", padx=(10, 0))
        self._link_button(head, "全部收起", self._collapse_all).pack(
            side="right", padx=(2, 0))
        self._link_button(head, "全部展开", self._expand_all).pack(
            side="right", padx=(2, 0))
        self._link_button(head, "全不选", self._select_none).pack(
            side="right", padx=(2, 0))
        self._link_button(head, "全选", self._select_all).pack(side="right")
        self.search_var = ctk.StringVar()
        self.search_var.trace_add("write", lambda *a: self._rebuild_checklist())
        search = ctk.CTkEntry(head, textvariable=self.search_var, width=200,
                              font=_font(11), height=32, corner_radius=8,
                              border_color=C_BORDER,
                              placeholder_text="搜索底稿，如 应收 / SX2")
        search.pack(side="right", padx=(0, 12))
        self._update_count()

        # CTkScrollableFrame 自带滚轮滚动，不再需要 Canvas + 全局滚轮拦截
        self.check_scroll = ctk.CTkScrollableFrame(
            card2, fg_color="transparent", corner_radius=0,
            scrollbar_button_color="#cbd5e1",
            scrollbar_button_hover_color="#94a3b8")
        self.check_scroll.grid(row=1, column=0, sticky="nsew",
                               padx=(8, 2), pady=(0, 10))
        self.check_frame = self.check_scroll  # 子控件直接挂在可滚动帧上
        # 注意：必须 add="+"——CTkScrollableFrame 自己也在 <Configure> 上
        # 绑了更新 scrollregion 的回调，不加会把它覆盖掉，清单就滚不动了。
        self.check_scroll.bind("<Configure>", self._on_scroll_resize, add="+")
        self._rebuild_checklist()

        # ===== 底部操作条 =====
        action = ctk.CTkFrame(main, fg_color=C_CARD, border_width=1,
                              border_color=C_BORDER, corner_radius=12)
        action.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        action.grid_columnconfigure(2, weight=1)
        self.run_btn = ctk.CTkButton(
            action, text="▶  开始填写", font=_font(12, "bold"),
            fg_color=C_ACCENT, hover_color=C_ACCENT_HOVER,
            text_color="white", corner_radius=10, height=42, width=150,
            command=self._run)
        self.run_btn.pack(side="left", padx=16, pady=12)
        self._ghost_button(action, "打开输出文件夹",
                           self._open_out).pack(side="left", padx=4)
        self._ghost_button(action, "查看运行日志",
                           self._open_log).pack(side="left", padx=4)
        self.progress = ctk.CTkProgressBar(action, width=220, height=8,
                                           corner_radius=4,
                                           fg_color="#e5e7eb",
                                           progress_color=C_ACCENT)
        self.progress.pack(side="left", padx=(16, 8), pady=12)
        self.progress.set(0)
        self.pct_var = ctk.StringVar(value="")
        ctk.CTkLabel(action, textvariable=self.pct_var, font=_font(10),
                     text_color=C_MUTED, width=42).pack(side="left")
        self.status_var = ctk.StringVar(value="就绪")
        ctk.CTkLabel(action, textvariable=self.status_var, font=_font(11),
                     text_color=C_TEXT).pack(side="left", padx=(8, 4))

        # ===== 运行日志（深色终端风，固定高度不抢空间） =====
        log_card = ctk.CTkFrame(main, fg_color=C_CARD, border_width=1,
                                border_color=C_BORDER, corner_radius=12)
        log_card.grid(row=3, column=0, sticky="ew", pady=(12, 0))
        log_head = ctk.CTkFrame(log_card, fg_color="transparent")
        log_head.pack(fill="x")
        ctk.CTkLabel(log_head, text="运行日志", font=_font(12, "bold"),
                     text_color=C_TEXT).pack(side="left", padx=16,
                                             pady=(12, 4))
        ctk.CTkLabel(log_head, text="出错时先看这里，或点“查看运行日志”打开 run.log",
                     font=_font(10), text_color=C_MUTED).pack(
            side="left", pady=(12, 4))
        self.log_text = ctk.CTkTextbox(log_card, height=88,
                                       font=("Consolas", 11),
                                       fg_color=C_LOG_BG,
                                       text_color=C_LOG_FG,
                                       corner_radius=8, border_width=0)
        self.log_text.pack(fill="x", padx=12, pady=(0, 12))
        self.log_text.configure(state="disabled")

        # ===== 底栏 =====
        self._update_mode_buttons()
        ctk.CTkLabel(self, text="数据仅在本地运行，不上传  ·  4 个手工模板（股份支付、递延所得税资产/负债、所得税费用）暂不支持自动填写",
                     font=_font(10), text_color=C_MUTED).pack(
            fill="x", padx=20, pady=(0, 10))

    def _ghost_button(self, parent, text, command):
        """次要按钮：白底 + 1px 灰边。"""
        return ctk.CTkButton(parent, text=text, command=command,
                             font=_font(11), fg_color="white",
                             hover_color=C_HOVER, text_color=C_TEXT,
                             border_width=1, border_color="#cbd5e1",
                             corner_radius=8, height=32)

    def _link_button(self, parent, text, command):
        """文字链接式按钮：透明底 + 蓝字，悬停浅蓝底。"""
        return ctk.CTkButton(parent, text=text, command=command,
                             font=_font(11), fg_color="transparent",
                             hover_color=C_ACCENT_SOFT,
                             text_color=C_ACCENT, corner_radius=8,
                             height=28, width=64)

    # ---------------- 响应式网格：超宽 5 列 / 宽 4 列 / 常规 3 列 / 中 2 列 / 窄 1 列 ----------------
    def _calc_grid_cols(self):
        """按清单实际宽度算列数（卡片最小宽约 300px）。
        旧版上限 3 列：全屏 1920px 时每张卡被拉到 ~600px 宽，内容只占
        左边一小块，看起来像布局崩坏；2560px 时更甚。新版按宽度分档，
        全屏也能铺满，不留大片空白卡。"""
        try:
            w = self.check_scroll.winfo_width()
        except Exception:  # noqa: BLE001
            w = 0
        if w < 50:  # 刚启动、宽度还没量出来：按默认窗口宽估算
            w = 1080
        if w >= 2000:
            return 5
        if w >= 1500:
            return 4
        if w >= 1050:
            return 3
        if w >= 700:
            return 2
        return 1

    def _on_scroll_resize(self, event):
        # 只响应清单自身的尺寸变化；重建进行中不再排队新的重建
        # （重建会销毁/新建 90 多个子控件，每一步都触发 <Configure>，
        # 不设防会在全屏切换的尺寸跳变里反复重建、界面卡死）。
        # 忙时只记一个 pending，重建结束后再补一次，避免丢掉尺寸变化。
        if self._relayout_busy:
            self._relayout_pending = True
            return
        try:
            if event.widget is not self.check_scroll:
                return
        except Exception:  # noqa: BLE001
            pass
        # 窗口拉宽/拉窄可能改变列数：防抖 200ms 后重排（不丢勾选、不跳滚动）
        if self._relayout_after is not None:
            try:
                self.after_cancel(self._relayout_after)
            except Exception:  # noqa: BLE001
                pass
        self._relayout_after = self.after(200, self._maybe_relayout_grid)

    def _maybe_relayout_grid(self):
        self._relayout_after = None
        if self._relayout_busy:
            return
        self._relayout_busy = True
        try:
            cols = self._calc_grid_cols()
            if cols != self._grid_cols_cached:
                self._rebuild_checklist(preserve_scroll=True)
        except Exception:  # noqa: BLE001 - 尺寸变化时的异常绝不能把界面卡死
            log_to_file("重排网格出错：\n" + traceback.format_exc())
        finally:
            self._relayout_busy = False

    def _set_mode(self, mode):
        self.mode.set(mode)
        self._on_mode()
        self._update_mode_buttons()

    def _update_mode_buttons(self):
        if self.mode.get() == "batch":
            self._mode_batch_btn.configure(fg_color=C_ACCENT,
                                           hover_color=C_ACCENT_HOVER,
                                           text_color="white")
            self._mode_single_btn.configure(fg_color="transparent",
                                            hover_color="#e2e8f0",
                                            text_color=C_TEXT)
        else:
            self._mode_single_btn.configure(fg_color=C_ACCENT,
                                            hover_color=C_ACCENT_HOVER,
                                            text_color="white")
            self._mode_batch_btn.configure(fg_color="transparent",
                                           hover_color="#e2e8f0",
                                           text_color=C_TEXT)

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

    # ---------------- 勾选清单：分组可收缩 + 响应式卡片网格 ----------------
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
        # 重建期间把 _relayout_busy 置位：重建中触发的 <Configure> 不会
        # 再排队重建（见 _on_scroll_resize）；忙时攒下的尺寸变化在 finally
        # 里补一次防抖重排，不会丢。
        self._relayout_busy = True
        try:
            self._rebuild_checklist_inner(preserve_scroll)
        finally:
            self._relayout_busy = False
            if self._relayout_pending:
                self._relayout_pending = False
                self._relayout_after = self.after(
                    200, self._maybe_relayout_grid)

    def _rebuild_checklist_inner(self, preserve_scroll=False):
        # CTkScrollableFrame 的滚动位置用 _parent_canvas 的 yview 管理
        try:
            yview = (self.check_scroll._parent_canvas.yview()[0]
                     if preserve_scroll else 0.0)
        except Exception:  # noqa: BLE001
            yview = 0.0
        for w in self.check_frame.winfo_children():
            w.destroy()
        cols = self._calc_grid_cols()
        self._grid_cols_cached = cols
        for i in range(cols):
            self.check_frame.grid_columnconfigure(i, weight=1, uniform="col")
        keyword = self.search_var.get().strip().lower()
        grid_row = 0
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
            head = ctk.CTkFrame(self.check_frame, fg_color="transparent")
            head.grid(row=grid_row, column=0, columnspan=cols,
                      sticky="ew", padx=4, pady=(10, 4))
            grid_row += 1
            ctk.CTkFrame(head, fg_color=C_ACCENT, width=4, height=1,
                         corner_radius=2).pack(side="left", fill="y",
                                               padx=(6, 0))
            arrow_lbl = ctk.CTkLabel(head, text=arrow, font=_font(12, "bold"),
                                     text_color=C_ACCENT, width=22)
            arrow_lbl.pack(side="left")
            n_sel = sum(1 for t in items if t["var"].get())
            n_tot = sum(1 for t in items if not t["manual"])
            name_lbl = ctk.CTkLabel(head, text=cycle, font=_font(12, "bold"),
                                    text_color=C_TEXT)
            name_lbl.pack(side="left", padx=(2, 4))
            count_lbl = ctk.CTkLabel(head, text=f"已选 {n_sel}/{n_tot}",
                                     font=_font(10), text_color=C_MUTED)
            count_lbl.pack(side="left")
            self._link_button(head, "全选本组",
                              lambda c=cycle: self._select_group(c, True)).pack(
                side="right", padx=2)
            self._link_button(head, "清空本组",
                              lambda c=cycle: self._select_group(c, False)).pack(
                side="right", padx=2)
            # 点标题区（箭头/组名/已选数）收起或展开该组；
            # 全选/清空按钮是独立控件，点的不是标题，不触发切换。
            for w in (head, arrow_lbl, name_lbl, count_lbl):
                w.bind("<Button-1>",
                       lambda e, c=cycle: self._toggle_cycle(c), add="+")
                w.configure(cursor="hand2")
            if is_collapsed:
                # 收起：只隐藏本组行，勾选状态存在 templates 的 BooleanVar 里，
                # 不会被销毁/重建影响。
                continue
            # 卡片按行优先排进网格：宽屏 3 列，省掉 2/3 的纵向空间。
            for idx, t in enumerate(items):
                label = t["display"]
                if label.startswith(t["prefix"]):
                    label = label[len(t["prefix"]):].lstrip(" -_")
                card = CheckCard(self.check_frame, t["prefix"], label,
                                 t["var"], t["manual"], self._update_count)
                card.grid(row=grid_row + idx // cols, column=idx % cols,
                          sticky="nsew", padx=4, pady=4)
            grid_row += (len(items) + cols - 1) // cols
        self._update_count()
        self.check_frame.update_idletasks()
        try:
            self.check_scroll._parent_canvas.yview_moveto(
                min(max(yview, 0.0), 1.0))
        except Exception:  # noqa: BLE001
            pass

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
                        self.progress.set(i / n if n else 0)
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
        for w in self._run_controls:
            try:
                w.configure(state=state)
            except Exception:  # noqa: BLE001
                pass

    def _on_done(self, text):
        self._set_running(False)
        self.progress.set(1.0)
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
        except Exception:  # noqa: BLE001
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
        self.progress.set(0)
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
    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")
    log_to_file("=" * 60)
    log_to_file("审计底稿自动填写工具启动")
    log_to_file(f"模板目录：{templates_dir()} "
                f"({'存在' if os.path.isdir(templates_dir()) else '不存在'})")
    App().mainloop()
