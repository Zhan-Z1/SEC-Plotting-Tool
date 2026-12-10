#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
sec_gui.py — SEC 出图工具的图形界面
====================================

把 UNICORN 导出的数据文件拖进来 → 看一眼右侧预览 → 点「出图」。

    python sec_gui.py

依赖：tkinter（自带）+ tkinterdnd2（拖拽）+ matplotlib + openpyxl
双高斯拟合用自实现的 LM（lmfit_self.py），不依赖 scipy。
预览走 matplotlib 出的 PNG，不需要 PyMuPDF。
"""
from __future__ import annotations

import os
import queue
import sys
import threading
import traceback

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

# ---------------------------------------------------------------- 打包相关
# 版本号与作者只在一处定义（sec_plot 是核心模块，xlsx 里也用它），
# 避免界面和导出表里写的版本对不上
try:
    from sec_plot import APP_NAME, APP_VER, AUTHOR
except Exception:                      # 极端情况下打包漏了模块
    APP_NAME, APP_VER, AUTHOR = "SEC Plotting Tool", "1.1.0", "ZHAN"
BUILD_DATE = "2026-12-10"
# 联系方式：QQ 邮箱与 GitHub 主页。
# 留空（""）时「关于」窗口不显示对应那一行，避免把占位符发给别人。
CONTACT_MAIL = "zhaoyb21@qq.com"
CONTACT_GITHUB = "https://github.com/Zhan-Z1/SEC-Plotting-Tool"

# PyInstaller 单文件模式下 __file__ 指向临时解包目录（_MEIPASS），
# 输出目录必须落在 exe 旁边，不能落在临时目录里——那目录退出就删了。
if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
    # 打包后 sec_plot 被打进同一份 exe，直接 import 即可；
    # 这里再补一次 _MEIPASS 以防走 one-dir 模式
    _mp = getattr(sys, "_MEIPASS", None)
    if _mp and _mp not in sys.path:
        sys.path.insert(0, _mp)
else:
    APP_DIR = HERE

# ---------------------------------------------------------------- 配色
C_BG = "#f4f3f1"
C_CARD = "#ffffff"
C_LINE = "#dcd8d2"
C_TEXT = "#262523"
C_MUTED = "#7d7770"
C_FAINT = "#a9a29a"
C_ACCENT = "#E8704D"
C_ACCENT_D = "#d05c39"
C_LINK = "#2E6FB7"          # 可点链接（与配色第 3 色同源）
C_OK = "#3f7a2e"
C_ERR = "#b03a2e"
C_TINT = "#fdf1ec"          # 拖入区悬停
C_SEL = "#fbe4da"

PALETTE = ["#559033", "#E8704D", "#2E6FB7", "#8B5CF6", "#B45309"]
SUPPORTED = (".csv", ".asc", ".xlsx", ".xlsm")
F_H = ("Microsoft YaHei UI", 9, "bold")
F_N = ("Microsoft YaHei UI", 9)
F_S = ("Microsoft YaHei UI", 8)
F_MONO = ("Consolas", 9)


def _card(parent, **kw):
    """带细边框的白色卡片（Tk 没有内建卡片，用 highlightthickness 模拟）。"""
    return tk.Frame(parent, bg=C_CARD, highlightthickness=1,
                    highlightbackground=C_LINE, **kw)


def _open_url(url):
    """用系统默认程序打开链接（邮件 / 网页）。失败时什么都不做，不弹错误框。"""
    try:
        if os.name == "nt":
            os.startfile(url)
        else:
            import webbrowser
            webbrowser.open(url)
    except Exception:
        pass


# ================================================================ 主窗口
class App:
    def __init__(self, root):
        self.root = root
        self.files = []          # [{path, zero, label, _state, _note}]
        self.q = queue.Queue()
        self.busy = False
        self.results = []        # 生成的 pdf 绝对路径
        self._preview_src = None  # PIL.Image，用于随窗口缩放
        self._preview_dir = os.path.join(APP_DIR, "_preview")
        self._photo = None       # 防止被 GC
        self._build()
        self._drain()

    # ------------------------------------------------------------ 布局
    def _build(self):
        r = self.root
        r.title(f"SEC 出图工具  ·  by {AUTHOR}")
        r.geometry("1180x800")
        r.minsize(1040, 700)
        r.configure(bg=C_BG)
        try:
            r.iconname("SEC")
        except Exception:
            pass

        # ---------- 顶部
        head = tk.Frame(r, bg=C_BG)
        head.pack(fill="x", padx=20, pady=(14, 8))
        tk.Label(head, text="SEC 出图工具", bg=C_BG, fg=C_TEXT,
                 font=("Microsoft YaHei UI", 15, "bold")).pack(side="left")
        tk.Label(head, text="ÄKTA / UNICORN  ·  Superdex 75 10/300 GL",
                 bg=C_BG, fg=C_MUTED, font=F_S).pack(side="left",
                                                     padx=(10, 0), pady=(7, 0))
        self.status = tk.Label(head, text="就绪", bg=C_BG, fg=C_FAINT, font=F_S)
        self.status.pack(side="right", pady=(7, 0))

        # ---------- 主体：左操作 / 右预览
        body = tk.Frame(r, bg=C_BG)
        body.pack(fill="both", expand=True, padx=20)
        body.columnconfigure(0, minsize=600, weight=0)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        left = tk.Frame(body, bg=C_BG, width=600)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        left.pack_propagate(False)

        right = tk.Frame(body, bg=C_BG)
        right.grid(row=0, column=1, sticky="nsew")

        self._build_left(left)
        self._build_right(right)

        # ---------- 底部动作条
        act = tk.Frame(r, bg=C_BG)
        act.pack(fill="x", padx=20, pady=(10, 12))
        self.go = tk.Button(act, text="出   图", command=self.run,
                            bg=C_ACCENT, fg="white", relief="flat", bd=0,
                            font=("Microsoft YaHei UI", 11, "bold"),
                            cursor="hand2", activebackground=C_ACCENT_D,
                            activeforeground="white")
        self.go.pack(side="left", ipadx=36, ipady=6)
        tk.Button(act, text="打开输出目录", command=self.open_out, relief="flat",
                  bd=0, bg=C_BG, fg=C_TEXT, activebackground=C_BG,
                  font=F_N, cursor="hand2").pack(side="left", padx=14)
        tk.Button(act, text="清空列表", command=self.clear_all, relief="flat",
                  bd=0, bg=C_BG, fg=C_MUTED, activebackground=C_BG,
                  font=F_N, cursor="hand2").pack(side="left")
        self.hint = tk.Label(act, text="", bg=C_BG, fg=C_ERR, font=F_S)
        self.hint.pack(side="left", padx=16)

        # ---------- 日志（放左栏底部，右栏留给预览）
        logc = _card(left)
        logc.pack(fill="x", pady=(10, 0))
        self.log = tk.Text(logc, bg=C_CARD, fg=C_TEXT, relief="flat",
                           font=F_MONO, wrap="none", padx=10, pady=6,
                           height=7, bd=0)
        sb = tk.Scrollbar(logc, command=self.log.yview, relief="flat", bd=0)
        self.log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.log.pack(side="left", fill="both", expand=True)
        for tag, col in (("ok", C_OK), ("err", C_ERR), ("dim", C_MUTED),
                         ("head", C_TEXT)):
            self.log.tag_config(tag, foreground=col)
        self.log.tag_config("head", font=F_H)
        self.log.configure(state="disabled")
        self.say("把 UNICORN 导出的 .xlsx / .csv / .asc 拖进上面的框里。", "dim")

    # ---------------------------------------------------------- 左栏
    def _build_left(self, p):
        # ===== 拖入区
        self.drop = tk.Frame(p, bg=C_CARD, height=104, cursor="hand2",
                             highlightthickness=1,
                             highlightbackground=C_LINE)
        self.drop.pack(fill="x", pady=(0, 10))
        self.drop.pack_propagate(False)

        self.drop_icon = tk.Label(self.drop, text="＋", bg=C_CARD, fg=C_ACCENT,
                                  font=("Microsoft YaHei UI", 16, "bold"))
        self.drop_icon.pack(pady=(10, 0))
        self.drop_txt = tk.Label(
            self.drop, text="把数据文件拖到这里     或     点击选择",
            bg=C_CARD, fg=C_TEXT, font=("Microsoft YaHei UI", 10))
        self.drop_txt.pack()
        self.drop_sub = tk.Label(
            self.drop, text=".csv   .asc   .xlsx      可一次拖入多个，合并到同一张图",
            bg=C_CARD, fg=C_FAINT, font=F_S)
        self.drop_sub.pack(pady=(2, 10))

        for w in (self.drop, self.drop_icon, self.drop_txt, self.drop_sub):
            w.bind("<Button-1>", lambda e: self.add_files())
        self.drop.bind("<Enter>", lambda e: self._hover(True))
        self.drop.bind("<Leave>", lambda e: self._hover(False))
        self._enable_dnd()

        # ===== 文件列表
        bar = tk.Frame(p, bg=C_BG)
        bar.pack(fill="x", pady=(0, 4))
        tk.Label(bar, text="待处理文件", bg=C_BG, fg=C_TEXT,
                 font=F_H).pack(side="left")
        self.count_lbl = tk.Label(bar, text="0", bg=C_BG, fg=C_MUTED, font=F_S)
        self.count_lbl.pack(side="left", padx=6)
        tk.Button(bar, text="重新判断上样位置", command=self._autofill_zero,
                  relief="flat", bd=0, bg=C_BG, fg=C_MUTED,
                  activebackground=C_BG, font=F_S,
                  cursor="hand2").pack(side="right")
        tk.Button(bar, text="移除选中", command=self.remove_sel, relief="flat",
                  bd=0, bg=C_BG, fg=C_MUTED, activebackground=C_BG,
                  font=F_S, cursor="hand2").pack(side="right", padx=(0, 10))

        wrap = _card(p)
        wrap.pack(fill="both", expand=True)

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Treeview", background=C_CARD, fieldbackground=C_CARD,
                        foreground=C_TEXT, rowheight=28, bd=0,
                        font=F_N)
        style.configure("Treeview.Heading", background="#f0ede9",
                        foreground=C_MUTED, relief="flat",
                        font=("Microsoft YaHei UI", 8, "bold"))
        style.map("Treeview", background=[("selected", C_SEL)],
                  foreground=[("selected", C_TEXT)])

        cols = ("file", "zero", "label", "color")
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings",
                                 selectmode="extended")
        for c, t, w, a in (("file", "文件", 236, "w"),
                           ("zero", "上样位置 (mL)", 104, "center"),
                           ("label", "图例名称", 156, "w"),
                           ("color", "图例颜色", 76, "center")):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a,
                             stretch=(c in ("file", "label")))
        self.tree.pack(fill="both", expand=True, padx=1, pady=1)
        self.tree.tag_configure("warn", foreground=C_ERR)
        self.tree.tag_configure("ok", foreground=C_TEXT)
        self.tree.bind("<Double-1>", self._edit_cell)
        self.tree.bind("<Button-3>", self._ctx_menu)

        tk.Label(p, text="双击可改「上样位置」「图例名称」「图例颜色」 · "
                         "上样位置留空 = 自动判断（数据已从进样归零时适用）",
                 bg=C_BG, fg=C_FAINT, font=F_S).pack(anchor="w", pady=(3, 0))

        # ===== 选项
        opt = tk.Frame(p, bg=C_BG)
        opt.pack(fill="x", pady=(12, 0))
        tk.Label(opt, text="柱子", bg=C_BG, fg=C_MUTED, font=F_N).pack(side="left")
        self.col_var = tk.StringVar(value="S75 10/300 GL")
        cb = ttk.Combobox(opt, textvariable=self.col_var, width=16,
                          values=["S75 10/300 GL", "S200 10/300 GL"],
                          state="readonly", font=F_N)
        cb.pack(side="left", padx=(6, 16))
        self.merge_var = tk.BooleanVar(value=True)
        tk.Checkbutton(opt, text="多文件合并对比", variable=self.merge_var,
                       bg=C_BG, fg=C_TEXT, activebackground=C_BG,
                       font=F_N, bd=0, highlightthickness=0,
                       cursor="hand2").pack(side="left")
        self.auto_var = tk.BooleanVar(value=True)
        tk.Checkbutton(opt, text="拖入即出图", variable=self.auto_var,
                       bg=C_BG, fg=C_TEXT, activebackground=C_BG,
                       font=F_N, bd=0, highlightthickness=0,
                       cursor="hand2").pack(side="left", padx=(16, 0))

        opt2 = tk.Frame(p, bg=C_BG)
        opt2.pack(fill="x", pady=(8, 0))
        tk.Label(opt2, text="输出到", bg=C_BG, fg=C_MUTED,
                 font=F_N).pack(side="left")
        self.out_var = tk.StringVar(value=os.path.join(APP_DIR, "输出"))
        tk.Entry(opt2, textvariable=self.out_var, font=F_MONO, relief="solid",
                 bd=1, width=52).pack(side="left", padx=6)
        tk.Button(opt2, text="浏览…", command=self.pick_out, relief="flat",
                  bd=0, bg=C_BG, fg=C_TEXT, activebackground=C_BG,
                  font=F_S, cursor="hand2").pack(side="left")

    # ---------------------------------------------------------- 右栏
    def _build_right(self, p):
        pc = _card(p)
        pc.pack(fill="both", expand=True)

        hd = tk.Frame(pc, bg=C_CARD)
        hd.pack(fill="x", padx=10, pady=(8, 4))
        tk.Label(hd, text="预览", bg=C_CARD, fg=C_TEXT,
                 font=F_H).pack(side="left")
        self.prev_name = tk.Label(hd, text="（出图后自动显示）", bg=C_CARD,
                                  fg=C_FAINT, font=F_S)
        self.prev_name.pack(side="left", padx=8)

        self.prev_area = tk.Label(pc, bg="#fbfaf9", fg=C_FAINT,
                                  text="\n\n还没有图\n\n出图后这里会显示结果",
                                  font=F_N, justify="center")
        self.prev_area.pack(fill="both", expand=True, padx=10, pady=(0, 8))
        self.prev_area.bind("<Configure>", self._on_prev_resize)

        # 结果文件列表（带滚动条 —— 一次出 7 个文件，5 行装不下）
        rf = tk.Frame(p, bg=C_BG)
        rf.pack(fill="x", pady=(10, 0))
        tk.Label(rf, text="生成的文件", bg=C_BG, fg=C_TEXT,
                 font=F_H).pack(anchor="w")

        box = tk.Frame(rf, bg=C_CARD, highlightthickness=1,
                       highlightbackground=C_LINE)
        box.pack(fill="x", pady=(3, 0))
        self.res_list = tk.Listbox(box, height=5, font=F_MONO, relief="flat",
                                   bd=0, bg=C_CARD, fg=C_TEXT,
                                   highlightthickness=0,
                                   selectbackground=C_SEL,
                                   selectforeground=C_TEXT,
                                   activestyle="none")
        # 滚动条与左下日志区保持同一套外观（tk.Scrollbar，扁平窄条）
        rsb = tk.Scrollbar(box, command=self.res_list.yview,
                           relief="flat", bd=0, width=11)
        self.res_list.configure(yscrollcommand=rsb.set)
        rsb.pack(side="right", fill="y")
        self.res_list.pack(side="left", fill="both", expand=True,
                           padx=(2, 0), pady=2)
        self.res_list.bind("<<ListboxSelect>>", self._on_res_select)
        self.res_list.bind("<Double-1>", lambda e: self.open_sel())

        # 署名
        sign = tk.Frame(p, bg=C_BG)
        sign.pack(fill="x", pady=(8, 2))
        tk.Label(sign, text=f"Made by {AUTHOR}", bg=C_BG, fg=C_FAINT,
                 font=("Microsoft YaHei UI", 8)).pack(side="right")
        tk.Button(sign, text="关于", relief="flat", bd=0, bg=C_BG, fg=C_FAINT,
                  activebackground=C_BG, activeforeground=C_ACCENT,
                  font=("Microsoft YaHei UI", 8), cursor="hand2",
                  command=self.show_about).pack(side="right", padx=(0, 10))
        tk.Label(sign, text=f"{APP_NAME}  v{APP_VER}", bg=C_BG, fg=C_FAINT,
                 font=("Microsoft YaHei UI", 8)).pack(side="left")

    def _hover(self, on):
        c = C_TINT if on else C_CARD
        for w in (self.drop, self.drop_icon, self.drop_txt, self.drop_sub):
            w.configure(bg=c)
        self.drop.configure(highlightbackground=C_ACCENT if on else C_LINE)

    # ------------------------------------------------------------ 关于
    def show_about(self):
        """关于对话框：版本、作者、联系方式、免责声明、一键复制诊断信息。"""
        win = tk.Toplevel(self.root)
        win.title(f"关于 {APP_NAME}")
        win.configure(bg=C_BG)
        win.resizable(False, False)
        win.transient(self.root)
        try:
            win.grab_set()
        except Exception:
            pass

        pad = tk.Frame(win, bg=C_BG)
        pad.pack(padx=22, pady=(18, 14))

        tk.Label(pad, text=APP_NAME, bg=C_BG, fg=C_TEXT,
                 font=("Microsoft YaHei UI", 14, "bold")).pack(anchor="w")
        tk.Label(pad, text=f"版本 {APP_VER}   ·   构建于 {BUILD_DATE}",
                 bg=C_BG, fg=C_MUTED, font=F_S).pack(anchor="w", pady=(2, 10))

        tk.Label(pad, text="ÄKTA / UNICORN 分子筛（SEC）曲线出图与定量",
                 bg=C_BG, fg=C_TEXT, font=F_N).pack(anchor="w")
        tk.Label(pad, text=f"作者　{AUTHOR}", bg=C_BG, fg=C_TEXT,
                 font=F_N).pack(anchor="w", pady=(8, 0))

        # 联系方式：点一下就能直接写邮件 / 开浏览器
        # 留空的项直接不显示，避免把「请填写」这类占位文字发给别人
        contact = tk.Frame(pad, bg=C_BG)
        contact.pack(anchor="w", pady=(6, 0))
        shown = 0
        for label, val, url in (
                ("邮箱", CONTACT_MAIL, f"mailto:{CONTACT_MAIL}"),
                ("主页", CONTACT_GITHUB, CONTACT_GITHUB)):
            if not val:
                continue
            shown += 1
            row = tk.Frame(contact, bg=C_BG)
            row.pack(anchor="w", pady=1)
            tk.Label(row, text=f"{label}", bg=C_BG, fg=C_MUTED, font=F_S,
                     width=4, anchor="w").pack(side="left")
            lb = tk.Label(row, text=val, bg=C_BG, fg=C_LINK, font=F_MONO,
                          cursor="hand2")
            lb.pack(side="left")
            lb.bind("<Button-1>", lambda e, u=url: _open_url(u))
            lb.bind("<Enter>", lambda e, w=lb: w.config(fg=C_ACCENT))
            lb.bind("<Leave>", lambda e, w=lb: w.config(fg=C_LINK))
        if not shown:
            contact.pack_forget()

        # 分隔线
        tk.Frame(pad, bg=C_LINE, height=1).pack(fill="x", pady=(12, 10))

        tk.Label(pad, bg=C_BG, fg=C_MUTED, font=F_S, justify="left",
                 text=("输出结果仅供参考，发表或存档前请自行核对\n"
                       "原始数据与峰位判定。\n"
                       "程序完全离线运行，不联网、不上传任何数据。")
                 ).pack(anchor="w")

        # 按钮
        btns = tk.Frame(pad, bg=C_BG)
        btns.pack(fill="x", pady=(14, 0))

        def copy_diag():
            txt = self._diag_text()
            self.root.clipboard_clear()
            self.root.clipboard_append(txt)
            copy_btn.config(text="已复制 ✓")
            win.after(1500, lambda: copy_btn.config(text="复制诊断信息"))

        copy_btn = tk.Button(btns, text="复制诊断信息", command=copy_diag,
                             relief="flat", bd=0, bg="#efece8", fg=C_TEXT,
                             activebackground=C_SEL, font=F_S, cursor="hand2",
                             padx=10, pady=4)
        copy_btn.pack(side="left")
        tk.Label(btns, text="遇到问题请把它发给我", bg=C_BG, fg=C_FAINT,
                 font=F_S).pack(side="left", padx=8)
        tk.Button(btns, text="关闭", command=win.destroy, relief="flat", bd=0,
                  bg=C_BG, fg=C_MUTED, activebackground=C_BG, font=F_S,
                  cursor="hand2", padx=10).pack(side="right")

    def _diag_text(self):
        """把排障需要的信息拼成一段可直接粘贴的文本。"""
        import platform
        lines = [
            f"{APP_NAME} v{APP_VER} (build {BUILD_DATE})",
            f"作者 {AUTHOR}",
            "",
            f"系统      {platform.system()} {platform.release()} "
            f"{platform.version()}",
            f"架构      {platform.machine()}",
            f"Python    {sys.version.split()[0]}",
            f"打包       {'是' if getattr(sys, 'frozen', False) else '否（源码运行）'}",
            f"程序目录  {APP_DIR}",
        ]
        try:
            import numpy
            lines.append(f"numpy     {numpy.__version__}")
        except Exception:
            lines.append("numpy     未加载")
        try:
            import matplotlib
            lines.append(f"matplotlib {matplotlib.__version__}")
        except Exception:
            lines.append("matplotlib 未加载")
        try:
            from tkinterdnd2 import DND_FILES  # noqa: F401
            lines.append("拖拽组件  ok")
        except Exception:
            lines.append("拖拽组件  不可用")

        lines.append(f"\n已加载文件  {len(self.files)} 个")
        for f in self.files:
            lines.append(f"  {os.path.basename(f['path'])}  "
                         f"上样位置={f['zero'] or '自动'}  "
                         f"颜色={f.get('color') or '-'}")
        lines.append(f"输出目录  {self.out_var.get()}")
        if self.results:
            lines.append(f"最近输出  {len(self.results)} 个文件")
        tail = self.log.get("1.0", "end").strip().splitlines()[-12:]
        if tail:
            lines.append("\n最近日志：")
            lines.extend("  " + x for x in tail)
        return "\n".join(lines)

    # ------------------------------------------------------------ 拖拽
    def _enable_dnd(self):
        try:
            from tkinterdnd2 import DND_FILES
        except ImportError:
            self.say("提示：未安装 tkinterdnd2，拖拽不可用，点框选文件即可。", "dim")
            return
        # 整个窗口都能接住拖入的文件，不只那个小框
        targets = [self.root, self.drop, self.drop_icon, self.drop_txt,
                   self.drop_sub,
                   getattr(self, "tree", None),
                   getattr(self, "prev_area", None)]
        for w in targets:
            if w is None:
                continue
            try:
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self._on_drop)
                w.dnd_bind("<<DropEnter>>", lambda e: self._hover(True))
                w.dnd_bind("<<DropLeave>>", lambda e: self._hover(False))
            except Exception:
                pass

    def _on_drop(self, event):
        self._hover(False)
        self._add(list(self.root.tk.splitlist(event.data)))

    # ------------------------------------------------------------ 文件
    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="选择 UNICORN 导出文件",
            filetypes=[("UNICORN 数据", "*.csv *.asc *.xlsx *.xlsm"),
                       ("所有文件", "*.*")])
        if paths:
            self._add(list(paths))

    def _add(self, paths):
        added = 0
        for p in paths:
            p = p.strip().strip("{}").strip('"')
            if not os.path.isfile(p):
                continue
            if os.path.splitext(p)[1].lower() not in SUPPORTED:
                self.say(f"跳过（格式不支持）: {os.path.basename(p)}", "dim")
                continue
            if any(f["path"] == p for f in self.files):
                continue
            self.files.append(dict(path=p, zero="", label="", color="",
                                   _manual_color=False, _state="", _note=""))
            added += 1
        if not added:
            return
        self._assign_colors()
        self._auto_labels(only_empty=True)
        self.refresh()
        self.say(f"+ {added} 个文件", "ok")
        self._autofill_zero()
        self._auto_run()

    def _assign_colors(self, reset_auto=True):
        """分配颜色。

        - 用户手动选过的（_manual_color）一律不动
        - 其余按当前文件数重排：1 个文件用橙色（单图就该是橙的），
          多个按绿 / 橙 / 蓝… 的对比色板——这样从 1 个加到 2 个时，
          第一个文件的颜色不会跟着变（First 绿、Second 橙）
        """
        for f in self.files:
            if not f.get("_manual_color"):
                f["color"] = ""
        used = {f["color"] for f in self.files if f["color"]}
        single = len(self.files) == 1
        for i, f in enumerate(self.files):
            if f["color"]:
                continue
            if single:
                f["color"] = C_ACCENT          # #E8704D，与 C_ORANGE 同值
                continue
            for c in PALETTE:
                if c not in used:
                    f["color"] = c
                    used.add(c)
                    break
            else:
                f["color"] = PALETTE[i % len(PALETTE)]

    def _auto_run(self):
        """拖入即出图：零点都能自动判、且没在忙，就直接跑。"""
        if not self.auto_var.get() or self.busy:
            return
        if any(f["zero"] == "?" for f in self.files):
            return                      # 有要手填的，等用户
        self.root.after(180, self.run)

    def _autofill_zero(self):
        """预判零点：能自动判的留空（表示 auto），判不了的标 '?'。"""
        try:
            import sec_plot as S
        except Exception as e:
            self.say(f"载入 sec_plot 失败: {e}", "err")
            return
        for f in self.files:
            if f["zero"] not in ("", "?"):
                continue                     # 用户手填过，不动
            try:
                raw = S.load(f["path"])
                z, note, conf, usable = S.detect_zero(raw)
                f["zero"] = "" if usable else "?"
                f["_state"] = "自动" if usable else "待填"
                f["_note"] = note
                if not usable:
                    self.say(f"  {os.path.basename(f['path'])}: 无法自动判定上样点，"
                             f"请双击填写 mL", "dim")
            except Exception as e:
                f["zero"], f["_state"] = "?", "待填"
                f["_note"] = str(e)
                self.say(f"  {os.path.basename(f['path'])}: 读取失败 {e}", "err")
        self.refresh()

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for i, f in enumerate(self.files):
            z = f["zero"]
            if z == "?":
                shown, tag = "待填写", "warn"
            elif z == "":
                shown, tag = "自动", "ok"
            else:
                shown, tag = z, "ok"
            col = f.get("color") or C_TEXT
            tname = f"c{i}"
            self.tree.tag_configure(
                tname, foreground=col,
                background=("#fdeceb" if tag == "warn" else C_CARD))
            self.tree.insert("", "end", iid=str(i), tags=(tname,),
                             values=(os.path.basename(f["path"]), shown,
                                     f["label"], "●"))
        n = len(self.files)
        self.count_lbl.config(text=f"{n} 个")
        if n == 0:
            self.drop_txt.config(text="把数据文件拖到这里     或     点击选择")
        else:
            self.drop_txt.config(text=f"继续添加？当前已有 {n} 个文件")
        bad = sum(1 for f in self.files if f["zero"] == "?")
        self.hint.config(text=(f"{bad} 个文件待填上样位置" if bad else ""))

    def remove_sel(self):
        for i in sorted((int(x) for x in self.tree.selection()), reverse=True):
            del self.files[i]
        self.refresh()

    def clear_all(self):
        self.files.clear()
        self.results.clear()
        self.res_list.delete(0, "end")
        self.prev_area.config(image="", text="\n\n还没有图\n\n出图后这里会显示结果")
        self.prev_name.config(text="（出图后自动显示）")
        self._preview_src = None
        self.refresh()
        self.say("已清空", "dim")

    def _edit_cell(self, event):
        col = self.tree.identify_column(event.x)
        row = self.tree.identify_row(event.y)
        if not row:
            return
        idx = int(row)

        # 颜色列：不弹输入框，直接弹调色板
        if col == "#4":
            self._pick_color(idx)
            return

        which = {"#2": "zero", "#3": "label"}.get(col)
        if which is None:
            return
        x, y, w, h = self.tree.bbox(row, col)
        ent = tk.Entry(self.tree, font=F_N, relief="solid", bd=1,
                       justify="center" if which == "zero" else "left")
        ent.insert(0, self.files[idx][which])
        ent.select_range(0, "end")
        ent.place(x=x, y=y, width=w, height=h)
        ent.focus_set()

        def commit(_=None):
            v = ent.get().strip()
            self.files[idx][which] = v
            if which == "zero":
                self.files[idx]["_state"] = "手填" if v else "自动"
            ent.destroy()
            self.refresh()
            if which == "zero":
                self._auto_run()

        ent.bind("<Return>", commit)
        ent.bind("<FocusOut>", commit)
        ent.bind("<Escape>", lambda e: ent.destroy())

    def _pick_color(self, idx):
        """弹一个色板小窗，点一下换色。"""
        from tkinter import colorchooser
        cur = self.files[idx].get("color") or PALETTE[0]
        win = tk.Toplevel(self.root)
        win.title("图例颜色")
        win.configure(bg=C_BG)
        win.resizable(False, False)
        win.transient(self.root)
        try:
            win.grab_set()
        except Exception:
            pass

        tk.Label(win, text="选一个颜色（点方块即生效）", bg=C_BG, fg=C_TEXT,
                 font=F_N).pack(padx=14, pady=(12, 8))

        grid = tk.Frame(win, bg=C_BG)
        grid.pack(padx=14)

        def apply(c):
            self._set_color(idx, c)
            win.destroy()
            self._rerun_if_have_results()

        palette = ["#559033", "#E8704D", "#2E6FB7", "#8B5CF6", "#B45309",
                   "#1F7A72", "#9B2C2C", "#4B5563", "#C026D3", "#0E7490",
                   "#A16207", "#111827"]
        for i, c in enumerate(palette):
            b = tk.Frame(grid, bg=c, width=34, height=26, cursor="hand2",
                         highlightthickness=(2 if c.lower() == cur.lower() else 1),
                         highlightbackground=(C_TEXT if c.lower() == cur.lower()
                                             else C_LINE))
            b.grid(row=i // 6, column=i % 6, padx=3, pady=3)
            b.bind("<Button-1>", lambda e, cc=c: apply(cc))

        tk.Button(win, text="更多颜色…", relief="flat", bd=0, bg=C_BG,
                  fg=C_TEXT, font=F_S, cursor="hand2",
                  command=lambda: self._color_dialog(idx, cur, win)).pack(pady=(8, 4))
        tk.Button(win, text="取消", relief="flat", bd=0, bg=C_BG, fg=C_MUTED,
                  font=F_S, cursor="hand2", command=win.destroy).pack(pady=(0, 10))

    def _set_color(self, idx, c):
        """记住颜色并立刻在表格里体现。手动选过的加标记，之后不再自动改。"""
        self.files[idx]["color"] = c
        self.files[idx]["_manual_color"] = True
        self.refresh()

    def _rerun_if_have_results(self):
        """改完颜色/名字后，如果已经出过图，就自动重绘一次，让改动看得见。"""
        if self.results and not self.busy:
            self.root.after(120, self.run)

    def _color_dialog(self, idx, cur, win):
        from tkinter import colorchooser
        c = colorchooser.askcolor(color=cur, parent=win, title="选择颜色")
        if c and c[1]:
            self._set_color(idx, c[1])
            win.destroy()
            self._rerun_if_have_results()
            win.destroy()

    def _ctx_menu(self, event):
        row = self.tree.identify_row(event.y)
        if row:
            self.tree.selection_set(row)
        m = tk.Menu(self.root, tearoff=0, font=F_N)
        m.add_command(label="移除", command=self.remove_sel)
        m.add_separator()
        m.add_command(label="上样位置留空（自动判断）",
                      command=lambda: self._bulk("zero", ""))
        m.add_command(label="上样位置用上次的值",
                      command=lambda: self._bulk("zero", self._last_zero()))
        m.add_separator()
        m.add_command(label="改图例颜色…",
                      command=lambda: self._pick_color(
                          int(self.tree.selection()[0]))
                      if self.tree.selection() else None)
        m.add_command(label="图例按序号重命名", command=self._auto_labels)
        m.add_command(label="图例用文件名", command=self._labels_from_file)
        m.add_separator()
        m.add_command(label="恢复默认配色", command=self._reset_colors)
        m.tk_popup(event.x_root, event.y_root)

    def _reset_colors(self):
        for f in self.files:
            f["color"] = ""
            f["_manual_color"] = False
        self._assign_colors()
        self.refresh()
        self._rerun_if_have_results()

    def _last_zero(self):
        for f in self.files:
            z = f["zero"]
            if z not in ("", "?"):
                return z
        return ""

    def _bulk(self, key, val):
        for i in self.tree.selection():
            self.files[int(i)][key] = val
        self.refresh()

    def _auto_labels(self, only_empty=False):
        names = ["First purification", "Second purification",
                 "Third purification", "Fourth purification",
                 "Fifth purification", "Sixth purification"]
        for i, f in enumerate(self.files):
            if only_empty and f["label"]:
                continue
            f["label"] = names[i] if i < len(names) else f"Run {i + 1}"
        self.refresh()

    def _labels_from_file(self):
        for f in self.files:
            f["label"] = os.path.splitext(os.path.basename(f["path"]))[0]
        self.refresh()

    # ------------------------------------------------------------ 输出
    def pick_out(self):
        d = filedialog.askdirectory(title="选择输出目录")
        if d:
            self.out_var.set(d)

    def open_out(self):
        d = self.out_var.get()
        if not os.path.isdir(d):
            messagebox.showinfo("提示", "输出目录还不存在，先出一次图。")
            return
        try:
            os.startfile(d)          # noqa: S606
        except AttributeError:
            import subprocess
            subprocess.Popen(["xdg-open", d])

    def open_sel(self):
        sel = self.res_list.curselection()
        if not sel:
            return
        path = self.results[sel[0]]
        try:
            os.startfile(path)       # noqa: S606
        except AttributeError:
            import subprocess
            subprocess.Popen(["xdg-open", path])

    # ------------------------------------------------------------ 运行
    def run(self):
        if self.busy:
            return
        if not self.files:
            messagebox.showwarning("还没有文件", "先把数据文件拖进来。")
            return
        bad = [f for f in self.files if f["zero"].strip() == "?"]
        if bad:
            names = "\n".join("  · " + os.path.basename(f["path"]) for f in bad)
            messagebox.showerror(
                "需要指定上样位置",
                "以下文件无法自动判断上样位置，双击「上样位置」列填写 (mL)：\n\n"
                + names +
                "\n\n注意：上样位置不是 UV 曲线归零的那个跳变——那只是检测器调零。")
            return

        self.busy = True
        self.go.config(state="disabled", text="处理中…", bg="#c9a99e")
        self.status.config(text="处理中…", fg=C_ACCENT)
        for f in self.files:
            if not f["label"].strip():
                f["label"] = os.path.splitext(os.path.basename(f["path"]))[0]
        self.say("", None)

        args = dict(
            files=[f["path"] for f in self.files],
            zeros=[f["zero"].strip() for f in self.files],
            labels=[f["label"].strip() for f in self.files],
            colors=[f.get("color") or PALETTE[i % len(PALETTE)]
                    for i, f in enumerate(self.files)],
            out=self.out_var.get(),
            col="s75" if self.col_var.get().startswith("S75") else "s200",
            merge=self.merge_var.get())
        threading.Thread(target=self._worker, args=(args,), daemon=True).start()

    def _worker(self, a):
        try:
            import sec_plot as S
        except Exception as e:                # noqa: BLE001
            self.post(f"载入 sec_plot 失败：{e}", "err")
            self.post("请确认依赖已安装：python -m pip install -r requirements.txt",
                      "dim")
            self.post(("__DONE__",), None)
            return
        try:
            os.makedirs(a["out"], exist_ok=True)
            self.post(f"输出目录  {a['out']}", "dim")
            # 让 sec_plot 把每张图的缩略 PNG 存到独立的 _preview/，
            # 用户目录里只留交付用的 PDF / xlsx
            S.PREVIEW_DIR = self._preview_dir

            runs = []
            for i, path in enumerate(a["files"]):
                z = a["zeros"][i]
                self.post(f"读取  {os.path.basename(path)}" +
                          ("" if z == "" else f"   zero={z} mL"), "head")
                r = S.build_run(path, "auto" if z == "" else z,
                                _NS(col=a["col"]), a["labels"][i], None)
                runs.append(r)
                st = r["stats"]
                self.post(f"      主峰 {st['apex_t']:.2f} mL    "
                          f"{st['apex_y']:.1f} mAU    "
                          f"FWHM {st['fwhm']:.2f} mL", "dim")

            import matplotlib
            matplotlib.use("Agg")
            import matplotlib.pyplot as plt

            made = []
            for k, r in enumerate(runs):
                stem = os.path.splitext(os.path.basename(r["meta"]["path"]))[0]
                base = os.path.join(a["out"], f"SEC_{stem}")
                # 单文件也用自己的颜色（默认仍是橙色，但用户改了就照改的来）
                color = a["colors"][k]
                lab = r["label"] if len(runs) > 1 else None
                made.append(S.plot_single(plt, r["data"], r["stats"],
                                          f"{base}_A280.pdf", color=color,
                                          note=False, label=lab))
                made.append(S.plot_single(plt, r["data"], r["stats"],
                                          f"{base}_A280_peak.pdf", color=color,
                                          note=True, label=lab))
                self.post(f"      -> SEC_{stem}_A280.pdf / _peak.pdf", "dim")

            overlay = None
            if len(runs) >= 2 and a["merge"]:
                tag = "_vs_".join(
                    os.path.splitext(os.path.basename(p))[0][:12]
                    for p in a["files"])
                base = os.path.join(a["out"], f"SEC_overlay_{tag}")
                overlay = S.plot_overlay(plt, runs, f"{base}.pdf", align=False,
                                         colors=a["colors"])
                made.append(overlay)
                made.append(S.plot_overlay(plt, runs, f"{base}_aligned.pdf",
                                           align=True, colors=a["colors"]))
                self.post(f"      -> SEC_overlay_{tag}.pdf / _aligned.pdf", "dim")
                d = runs[0]["stats"]["apex_t"] - runs[-1]["stats"]["apex_t"]
                self.post(f"      峰位差 {d:+.2f} mL", "dim")

            xlsx = os.path.join(a["out"], "SEC_data.xlsx")
            S.write_xlsx(runs, xlsx, _NS(col=a["col"]))
            made.append(xlsx)
            self.post(f"      -> SEC_data.xlsx", "dim")

            self.post(("__FILES__", made, overlay or made[0]), None)
            self.post(f"完成，共 {len(made)} 个文件。", "ok")
        except S.ZeroUnresolved as e:                  # noqa: F821
            self.post("[无法判定上样位置] " + e.fname, "err")
            self.post("  " + e.note, "dim")
            self.post("  请在「上样位置」列双击填写真实进样坐标后重试。", "dim")
        except Exception as e:
            self.post("出错: " + str(e), "err")
            self.post(traceback.format_exc(), "err")
        finally:
            self.post(("__DONE__",), None)

    def post(self, msg, tag):
        self.q.put((msg, tag))

    def _drain(self):
        try:
            while True:
                msg, tag = self.q.get_nowait()
                if isinstance(msg, tuple):
                    if msg[0] == "__DONE__":
                        self.busy = False
                        self.go.config(state="normal", text="出   图",
                                       bg=C_ACCENT)
                        self.status.config(text="就绪", fg=C_FAINT)
                    elif msg[0] == "__FILES__":
                        self._set_results(msg[1], msg[2])
                    continue
                self.say(msg, tag)
        except queue.Empty:
            pass
        self.root.after(80, self._drain)

    # ------------------------------------------------------------ 预览
    def _set_results(self, paths, to_preview):
        self.results = list(paths)
        self.res_list.delete(0, "end")
        for p in paths:
            self.res_list.insert("end", "  " + os.path.basename(p))
        if to_preview:
            self.show_preview(to_preview)

    def _on_res_select(self, _=None):
        sel = self.res_list.curselection()
        if sel:
            self.show_preview(self.results[sel[0]])

    def show_preview(self, path):
        self.prev_name.config(text=os.path.basename(path))
        # 出图时已顺手在同目录 _preview/ 存了 PNG，直接读它，
        # 不需要 PyMuPDF——打包体积能少 30 MB，也少一层依赖。
        png = self._preview_png(path)
        if not png:
            self.prev_area.config(image="", text="\n\n该文件不支持预览\n\n" +
                                                os.path.basename(path))
            self._preview_src = None
            return
        try:
            from PIL import Image
            img = Image.open(png).convert("RGB")
        except Exception as e:
            self.prev_area.config(image="", text=f"\n\n预览失败\n{e}")
            return
        self._preview_src = img
        self._fit_preview()

    def _preview_png(self, path):
        """PDF 对应的预览 PNG 路径；找不到返回 None。"""
        if path.lower().endswith(".png"):
            return path if os.path.exists(path) else None
        if not path.lower().endswith(".pdf"):
            return None
        stem = os.path.splitext(os.path.basename(path))[0]
        cand = os.path.join(self._preview_dir, stem + ".png")
        return cand if os.path.exists(cand) else None

    def _on_prev_resize(self, _=None):
        if self._preview_src is not None:
            self._fit_preview()

    def _fit_preview(self):
        from PIL import Image, ImageTk
        w = max(self.prev_area.winfo_width() - 8, 120)
        h = max(self.prev_area.winfo_height() - 8, 120)
        img = self._preview_src.copy()
        img.thumbnail((w, h), Image.LANCZOS)
        self._photo = ImageTk.PhotoImage(img)
        self.prev_area.config(image=self._photo, text="")

    def say(self, msg, tag=None):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n", tag or ())
        self.log.see("end")
        self.log.configure(state="disabled")


class _NS:
    """极简命名空间，给 build_run / write_xlsx 当 args 用。"""

    def __init__(self, **kw):
        self.vt = None
        self.v0 = None
        self.__dict__.update(kw)


def _selftest(argv):
    """无界面自检：跑一遍完整的读数据 → 出 PDF → 写 xlsx 流程。

        SEC_Plotting_Tool.exe --selftest <数据文件> [输出目录]

    用来验证打包后的 exe 在别人机器上是否真的能用（字体、后端、依赖）。
    检查通过打印 OK 并返回 0，否则非零。
    """
    import sec_plot as S
    args = [a for a in argv if not a.startswith("--")]
    if not args:
        print("用法：--selftest <数据文件> [输出目录]")
        return 2
    files = [a for a in args if os.path.isfile(a)]
    outs = [a for a in args if not os.path.isfile(a)]
    if not files:
        print("没找到数据文件")
        return 2
    out = outs[0] if outs else os.path.join(APP_DIR, "_selftest")
    os.makedirs(out, exist_ok=True)

    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    ok = True
    runs = []
    for p in files:
        try:
            z, note, conf, usable = S.detect_zero(S.load(p))
            if not usable:
                # 设计上就不猜零点，这类文件跳过而不算失败
                print(f"  读入 {os.path.basename(p):28s} 需手填上样位置，跳过")
                continue
            r = S.build_run(p, "auto", _NS(col="s75"),
                            os.path.basename(p), None)
            runs.append(r)
            print(f"  读入 {os.path.basename(p):28s} 主峰 "
                  f"{r['stats']['apex_t']:.2f} mL  {r['stats']['apex_y']:.1f} mAU")
        except Exception as e:                       # noqa: BLE001
            print(f"  读入 {os.path.basename(p)} 失败: {e}")
            ok = False
    if not runs:
        print("\n没有可自动处理的数据（全部需要手填上样位置）")
        return 1 if not ok else 0

    try:
        pdf = S.plot_single(plt, runs[0]["data"], runs[0]["stats"],
                            os.path.join(out, "selftest.pdf"),
                            note=True, label="selftest")
        print(f"  出图 {os.path.basename(pdf)}  "
              f"{os.path.getsize(pdf)} bytes")
        S.write_xlsx(runs, os.path.join(out, "selftest.xlsx"), _NS(col="s75"))
        print("  写 xlsx ok")
    except Exception as e:                           # noqa: BLE001
        print(f"  出图/写表失败: {e}")
        ok = False

    print("\nOK" if ok else "\nFAILED")
    return 0 if ok else 1


def _uicheck():
    """无交互界面自检：建窗口 → 报告各组件状态 → 秒关。

    主要确认打包后 tkinterdnd2 的 tkdnd 有没有跟着进包（拖拽依赖它），
    以及中文字体是否可用。返回 0 表示一切正常。
    """
    print(f"{APP_NAME} v{APP_VER}   by {AUTHOR}")
    print(f"输出目录根：{APP_DIR}")
    ok = True

    try:
        from tkinterdnd2 import TkinterDnD, DND_FILES     # noqa: F401
        root = TkinterDnD.Tk()
        print("拖拽组件 tkinterdnd2：OK")
    except Exception as e:                               # noqa: BLE001
        print(f"拖拽组件 tkinterdnd2：失败 —— {e}")
        print("  （不影响出图，但拖入文件会不可用，只能点选）")
        ok = False
        root = tk.Tk()

    app = App(root)
    root.update()

    try:
        n_col = len(app.tree["columns"])
        heads = [app.tree.heading(c)["text"] for c in app.tree["columns"]]
        print(f"文件表格：{n_col} 列 —— {' / '.join(heads)}")
        if n_col != 4:
            ok = False
    except Exception as e:                               # noqa: BLE001
        print(f"文件表格：异常 {e}")
        ok = False

    print(f"结果列表滚动条：{'OK' if app.res_list.cget('yscrollcommand') else '缺失'}")

    # 中文字体：量一下渲染宽度，字体缺失会退化成默认字体但不会崩
    try:
        from tkinter import font as tkfont
        f = tkfont.Font(family="Microsoft YaHei UI", size=10)
        print(f"中文字体 微软雅黑：{'OK' if f.actual('family') else '回退'}"
              f"（实际用 {f.actual('family')}）")
    except Exception as e:                               # noqa: BLE001
        print(f"中文字体检查跳过：{e}")

    # 「关于」窗口能不能正常建出来（含联系方式行的显隐逻辑）
    try:
        app.show_about()
        root.update()
        tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
        print(f"关于窗口：{'OK' if tops else '没建出来'}"
              f"（联系方式 {'已填' if (CONTACT_MAIL or CONTACT_GITHUB) else '未填，该行已隐藏'}）")
        for w in tops:
            w.destroy()
        if not tops:
            ok = False
    except Exception as e:                               # noqa: BLE001
        print(f"关于窗口：异常 {e}")
        ok = False

    root.destroy()
    print("\nOK" if ok else "\n有项目未通过，见上")
    return 0 if ok else 1


def main():
    if "--selftest" in sys.argv:
        sys.exit(_selftest(sys.argv[1:]))
    if "--uicheck" in sys.argv:
        sys.exit(_uicheck())
    try:
        from tkinterdnd2 import TkinterDnD
        root = TkinterDnD.Tk()
    except Exception:
        root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
