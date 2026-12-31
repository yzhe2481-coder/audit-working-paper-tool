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
MANUAL_NOTE = "（手工模板，暂不支持自动填写）"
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


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("审计底稿自动填写工具")
        self.geometry("940x800")
        self._setup_style()
        self.log_q = queue.Queue()
        self.running = False
        self.templates = []  # (prefix, display, cycle, manual, var)
        self.settings = load_settings()
        self._build_templates()
        self._build_ui()
        self._apply_settings()
        self.after(100, self._poll_log)

    def _setup_style(self):
        """清爽配色：浅灰底 + 蓝色主按钮，分组标题加粗着色。"""
        self.configure(background="#f2f4f7")
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background="#f2f4f7")
        style.configure("Card.TFrame", background="#ffffff")
        style.configure("TLabelframe", background="#f2f4f7",
                        borderwidth=1, relief="solid")
        style.configure("TLabelframe.Label", background="#f2f4f7",
                        foreground="#1e3a5f", font=("", 10, "bold"))
        style.configure("TLabel", background="#f2f4f7",
                        font=("", 10))
        style.configure("TButton", padding=(10, 5), font=("", 10))
        style.configure("Accent.TButton", background="#2563eb",
                        foreground="white", font=("", 10, "bold"))
        style.map("Accent.TButton",
                  background=[("active", "#1d4ed8"), ("disabled", "#93c5fd")],
                  foreground=[("disabled", "#e0e7ff")])
        style.configure("TCheckbutton", background="#ffffff",
                        font=("", 10))
        style.configure("TRadiobutton", background="#f2f4f7",
                        font=("", 10))
        style.configure("TEntry", padding=4, font=("", 10))
        style.configure("Horizontal.TProgressbar", background="#2563eb",
                        troughcolor="#e2e8f0")
        style.configure("Group.TLabel", background="#ffffff",
                        foreground="#1e3a5f", font=("", 10, "bold"))
        style.configure("Title.TLabel", background="#f2f4f7",
                        foreground="#1e3a5f", font=("", 15, "bold"))
        style.configure("SubTitle.TLabel", background="#f2f4f7",
                        foreground="#64748b", font=("", 9))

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
        pad = {"padx": 6, "pady": 3}
        self._run_controls = []  # 运行期间禁用的控件，跑完恢复

        header = ttk.Frame(self)
        header.pack(fill="x", padx=10, pady=(8, 0))
        ttk.Label(header, text="审计底稿自动填写工具",
                  style="Title.TLabel").pack(side="left")
        ttk.Label(header, text="金蝶序时账 + 科目余额表  →  初步审计底稿",
                  style="SubTitle.TLabel").pack(side="left", padx=(12, 0),
                                                pady=(6, 0))

        top = ttk.LabelFrame(self, text="输入文件")
        top.pack(fill="x", **pad)

        self.mode = tk.StringVar(value="single")
        rb1 = ttk.Radiobutton(top, text="单家公司", variable=self.mode,
                              value="single", command=self._on_mode)
        rb1.grid(row=0, column=0, sticky="w", **pad)
        rb2 = ttk.Radiobutton(top, text="多公司批量文件夹", variable=self.mode,
                              value="batch", command=self._on_mode)
        rb2.grid(row=0, column=1, sticky="w", **pad)
        self._run_controls += [rb1, rb2]

        self.balance_var = tk.StringVar()
        self.journal_var = tk.StringVar()
        self.batch_var = tk.StringVar()
        self.company_var = tk.StringVar(value="示例公司")
        self.cutoff_var = tk.StringVar(value="2026-12-31")
        self.out_var = tk.StringVar(value=os.path.join(APP_DIR, "output"))

        self.single_frame = ttk.Frame(top)
        self.single_frame.grid(row=1, column=0, columnspan=4, sticky="ew")
        ttk.Label(self.single_frame, text="科目余额表：").grid(
            row=0, column=0, sticky="w", **pad)
        ttk.Entry(self.single_frame, textvariable=self.balance_var,
                  width=62).grid(row=0, column=1, **pad)
        b1 = ttk.Button(self.single_frame, text="选择…",
                        command=self._pick_balance)
        b1.grid(row=0, column=2, **pad)
        ttk.Label(self.single_frame, text="序时账（可选）：").grid(
            row=1, column=0, sticky="w", **pad)
        ttk.Entry(self.single_frame, textvariable=self.journal_var,
                  width=62).grid(row=1, column=1, **pad)
        b2 = ttk.Button(self.single_frame, text="选择…",
                        command=self._pick_journal)
        b2.grid(row=1, column=2, **pad)
        ttk.Label(self.single_frame,
                  text="序时账用于账龄、月度分析、抽样、截止测试；不选也能出明细底稿。",
                  foreground="gray").grid(row=2, column=1, sticky="w", **pad)
        self._run_controls += [b1, b2]

        self.batch_frame = ttk.Frame(top)
        self.batch_frame.grid(row=1, column=0, columnspan=4, sticky="ew")
        ttk.Label(self.batch_frame, text="批量文件夹：").grid(
            row=0, column=0, sticky="w", **pad)
        ttk.Entry(self.batch_frame, textvariable=self.batch_var,
                  width=62).grid(row=0, column=1, **pad)
        b3 = ttk.Button(self.batch_frame, text="选择…",
                        command=self._pick_batch)
        b3.grid(row=0, column=2, **pad)
        ttk.Label(self.batch_frame, text="每家一个子文件夹，内放余额表+序时账；"
                    "文件夹名可带 _YYYY-MM-DD 作截止日。").grid(
            row=1, column=0, columnspan=3, sticky="w", **pad)
        self.batch_frame.grid_remove()
        self._run_controls += [b3]

        info = ttk.Frame(top)
        info.grid(row=2, column=0, columnspan=4, sticky="ew")
        ttk.Label(info, text="被审计单位：").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(info, textvariable=self.company_var, width=28).grid(
            row=0, column=1, **pad)
        ttk.Label(info, text="截止日：").grid(row=0, column=2, sticky="w", **pad)
        ttk.Entry(info, textvariable=self.cutoff_var, width=14).grid(
            row=0, column=3, **pad)
        ttk.Label(info, text="输出目录：").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(info, textvariable=self.out_var, width=60).grid(
            row=1, column=1, columnspan=2, **pad)
        b4 = ttk.Button(info, text="选择…", command=self._pick_out)
        b4.grid(row=1, column=3, **pad)
        self._run_controls += [b4]

        # ---- 底稿勾选 ----
        sel = ttk.LabelFrame(self, text="选择要出的底稿")
        sel.pack(fill="both", expand=True, **pad)
        toolbar = ttk.Frame(sel)
        toolbar.pack(fill="x", **pad)
        ttk.Button(toolbar, text="全选", command=self._select_all).pack(
            side="left", padx=2)
        ttk.Button(toolbar, text="全不选", command=self._select_none).pack(
            side="left", padx=2)
        ttk.Label(toolbar, text="搜索：").pack(side="left", padx=(10, 2))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *a: self._rebuild_checklist())
        ttk.Entry(toolbar, textvariable=self.search_var, width=22).pack(
            side="left")
        self.count_var = tk.StringVar()
        ttk.Label(toolbar, textvariable=self.count_var).pack(side="right")
        self._update_count()

        canvas = tk.Canvas(sel, background="#ffffff",
                           highlightthickness=0)
        scrollbar = ttk.Scrollbar(sel, orient="vertical", command=canvas.yview)
        self.check_frame = ttk.Frame(canvas, style="Card.TFrame")
        self.check_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.check_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        # 鼠标滚轮滚动清单（Windows 上是 <MouseWheel>，Linux 上是 Button-4/5）
        canvas.bind("<MouseWheel>",
                    lambda e: canvas.yview_scroll(-1 * (e.delta // 120), "units"))
        canvas.bind("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
        canvas.bind("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))
        self._rebuild_checklist()

        # ---- 运行 ----
        run = ttk.Frame(self)
        run.pack(fill="x", **pad)
        self.run_btn = ttk.Button(run, text="▶  开始填写", command=self._run,
                                  style="Accent.TButton")
        self.run_btn.pack(side="left", padx=2)
        ttk.Button(run, text="打开输出文件夹",
                   command=self._open_out).pack(side="left", padx=2)
        ttk.Button(run, text="查看运行日志",
                   command=self._open_log).pack(side="left", padx=2)
        self.progress = ttk.Progressbar(run, mode="determinate", length=220,
                                        maximum=100)
        self.progress.pack(side="left", padx=8)
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(run, textvariable=self.status_var,
                  foreground="#1e3a5f").pack(side="left", padx=4)

        logf = ttk.LabelFrame(self, text="运行日志")
        logf.pack(fill="both", expand=True, **pad)
        self.log_text = tk.Text(logf, height=12, state="disabled",
                                font=("Consolas", 10),
                                background="#f8fafc", relief="flat")
        self.log_text.pack(fill="both", expand=True, padx=4, pady=4)

    def _apply_settings(self):
        """恢复上次使用的文件/截止日/单位/勾选（只恢复仍存在的文件路径）。"""
        s = self.settings
        if s.get("mode") in ("single", "batch"):
            self.mode.set(s["mode"])
            self._on_mode()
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
        })

    # ---------------- 勾选清单 ----------------
    def _rebuild_checklist(self):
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
            head = ttk.Frame(self.check_frame, style="Card.TFrame")
            head.pack(fill="x", padx=4, pady=(6, 0))
            ttk.Label(head, text=f"【{cycle}】", style="Group.TLabel").pack(
                side="left")
            ttk.Button(head, text="全选本组",
                       command=lambda c=cycle: self._select_group(c, True)).pack(
                side="left", padx=4)
            ttk.Button(head, text="全不选本组",
                       command=lambda c=cycle: self._select_group(c, False)).pack(
                side="left")
            for t in items:
                label = f"{t['prefix']} {t['display'][len(t['prefix']):]}" \
                    if t["display"].startswith(t["prefix"]) else \
                    f"{t['prefix']} {t['display']}"
                if t["manual"]:
                    label += MANUAL_NOTE
                cb = ttk.Checkbutton(self.check_frame, text=label,
                                     variable=t["var"],
                                     state="disabled" if t["manual"] else "normal",
                                     command=self._update_count)
                cb.pack(anchor="w", padx=18)
        self._update_count()

    def _update_count(self):
        n = sum(1 for t in self.templates if t["var"].get())
        total = sum(1 for t in self.templates if not t["manual"])
        self.count_var.set(f"已选 {n} / {total}（手工模板 {len(MANUAL_PREFIXES)} 个不可选）")

    def _select_all(self):
        for t in self.templates:
            if not t["manual"]:
                t["var"].set(True)
        self._update_count()

    def _select_none(self):
        for t in self.templates:
            if not t["manual"]:
                t["var"].set(False)
        self._update_count()

    def _select_group(self, cycle, value):
        for t in self.templates:
            if t["cycle"] == cycle and not t["manual"]:
                t["var"].set(value)
        self._update_count()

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
            w.configure(state=state)

    def _on_done(self, text):
        self._set_running(False)
        # 注意：不要调 progress.stop()——它会把确定模式进度条的值清零。
        self.progress["value"] = self.progress["maximum"]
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
