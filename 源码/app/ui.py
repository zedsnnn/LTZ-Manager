# -*- coding: utf-8 -*-
"""主界面构建与交互（筛选、搜索、封面墙/列表、右侧详情、封面、更新检查、更新日志）"""
import json
import os
import sys
import shutil
import re
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, simpledialog

import openpyxl
from html import unescape as html_unescape

from .config import *

THEMES = {
    "dark": dict(bg="#0e1116", side="#12161d", card="#181d26", card2="#1f2530", border="#262d3a",
                 text="#e9edf4", sub="#aab3c2", muted="#6f7a8d", accent="#4f8cff", accent_hover="#1f5ad0",
                 nav_on="#1e2a44", green="#2BA471", pink="#E35D6A", red="#D54941", gold="#E6A23C",
                 goldbg="#3a2f14", inputbg="#1f2530", sel="#1e2a44", tree_head="#151a22"),
    "light": dict(bg="#f3f5f9", side="#ffffff", card="#ffffff", card2="#f5f7fb", border="#e6e9f0",
                  text="#1f2329", sub="#4e5563", muted="#97a0ae", accent="#2E6BE6", accent_hover="#1F5AD0",
                  nav_on="#eaf1ff", green="#2BA471", pink="#E35D6A", red="#D54941", gold="#E6A23C",
                  goldbg="#FFF3D6", inputbg="#FFFFFF", sel="#E7F0FE", tree_head="#FAFBFC"),
}


class UiMainMixin:
    # ---------------- 配置 / 主题 ----------------
    def _load_ui_cfg(self):
        cfg = {}
        try:
            cfg = load_app_cfg()
        except Exception:
            cfg = {}
        self.theme = cfg.get("theme") if cfg.get("theme") in ("dark", "light") else "dark"
        self.view_mode = cfg.get("view_mode") if cfg.get("view_mode") in ("poster", "list") else "poster"
        self.sort_mode = cfg.get("sort_mode") if cfg.get("sort_mode") in ("默认", "日期↓", "评分↓", "番号↑") else "默认"
        self.page = int(cfg.get("page") or 1) if str(cfg.get("page") or "").isdigit() else 1
        self.page_size = 60
        self.privacy = bool(cfg.get("privacy"))

    def _save_ui_cfg(self, **kw):
        try:
            save_app_cfg(kw)
        except Exception:
            pass

    def _pal(self):
        return THEMES.get(getattr(self, "theme", "dark"), THEMES["dark"])

    def _select_row(self, r):
        try:
            iid = str(r)
            if self.tree.exists(iid):
                self.tree.selection_set(iid)
                self.tree.see(iid)
        except Exception:
            pass

    # ---------------- 界面构建 ----------------
    def _build_ui(self):
        P = self._pal()
        BG, SIDE, CARD, CARD2, BORDER = P["bg"], P["side"], P["card"], P["card2"], P["border"]
        TEXT, SUB, MUTED, BLUE = P["text"], P["sub"], P["muted"], P["accent"]
        self.root.configure(bg=BG)
        self.nav_btns = {}
        self.view_btns = {}
        self._poster_cards = []
        self._slot_filter = None
        self._slot_exclude_dl = False
        if not hasattr(self, "_cover_photo"):
            self._cover_photo = {}
        self._last_poster_key = None

        def mkbtn(parent, text, cmd, kind="soft", width=None, small=False):
            fonts = ("Microsoft YaHei UI", 9) if not small else ("Microsoft YaHei UI", 8)
            kw = dict(text=text, command=cmd, relief="flat", bd=0, cursor="hand2",
                      font=fonts, padx=(10 if not small else 7), pady=(5 if not small else 2))
            if width:
                kw["width"] = width
            b = tk.Button(parent, **kw)
            if kind == "primary":
                b.configure(bg=BLUE, fg="#FFFFFF", activebackground=P["accent_hover"], activeforeground="#FFFFFF")
            elif kind == "gold":
                b.configure(bg=P["goldbg"], fg="#E6A23C" if self.theme == "dark" else "#8A5A00",
                            activebackground=P["goldbg"], activeforeground="#E6A23C")
            elif kind == "danger":
                b.configure(bg="#3a2224" if self.theme == "dark" else "#FDECEC",
                            fg=P["red"], activebackground=CARD2, activeforeground=P["red"])
            else:
                b.configure(bg=CARD2, fg=SUB, activebackground=BORDER, activeforeground=TEXT)
            return b

        # ============ 顶部栏 ============
        top = tk.Frame(self.root, bg=BG)
        top.pack(fill="x", padx=14, pady=(8, 5))

        self.h_title = tk.Label(top, text="全部作品", bg=BG, fg=TEXT,
                                font=("Microsoft YaHei UI", 13, "bold"))
        self.h_title.pack(side="left")
        self.h_count = tk.Label(top, text="", bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 8))
        self.h_count.pack(side="left", padx=(6, 8))

        search_wrap = tk.Frame(top, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        search_wrap.pack(side="left", fill="x", expand=True, ipady=1)
        tk.Label(search_wrap, text="🔍", bg=CARD, fg=SUB).pack(side="left", padx=(10, 4))
        self.q = tk.Entry(search_wrap, bg=CARD, fg=TEXT, insertbackground=TEXT,
                          relief="flat", font=("Microsoft YaHei UI", 10))
        self.q.pack(side="left", fill="x", expand=True, ipady=5, padx=(0, 4))
        tk.Button(search_wrap, text="✕", command=self.clear_search, bg=CARD, fg=SUB,
                  relief="flat", bd=0, cursor="hand2", font=("Microsoft YaHei UI", 9),
                  activebackground=CARD).pack(side="right", padx=(0, 8))
        self.q.bind("<KeyRelease>", self._on_q_change)
        self.q.bind("<Return>", self._on_q_change)
        self.q.bind("<Escape>", lambda e: self.clear_search())
        self.q.bind("<Control-f>", lambda e: (self.q.focus_set(), self.q.select_range(0, "end")))
        self.q.bind("<Control-l>", lambda e: (self.q.focus_set(), self.q.select_range(0, "end")))
        self.root.bind("<Control-k>", self._focus_search_key)
        self.root.bind("<KeyPress-slash>", self._focus_search_key)

        # 视图切换
        seg = tk.Frame(top, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        seg.pack(side="left", padx=(8, 0))
        for _txt, _val in (("▦ 封面墙", "poster"), ("☰ 列表", "list")):
            b = tk.Button(seg, text=_txt, command=lambda v=_val: self._set_view(v),
                          relief="flat", bd=0, cursor="hand2", font=("Microsoft YaHei UI", 9),
                          padx=6, pady=4, bg=CARD, fg=SUB)
            b.pack(side="left")
            self.view_btns[_val] = b

        mkbtn(top, "🎲 随机抽签", self.draw, kind="primary").pack(side="left", padx=(6, 2))
        mkbtn(top, "🎰 条件抽签", self.slot_machine, kind="gold").pack(side="left", padx=2)
        mkbtn(top, "🔄", self.reload, small=True).pack(side="left", padx=2)
        mkbtn(top, "🆙", self.check_update, small=True).pack(side="left", padx=2)
        self.theme_btn = mkbtn(top, "☀" if self.theme == "dark" else "🌙", self._toggle_theme, small=True)
        self.theme_btn.pack(side="left", padx=2)

        # 条件抽签筛选条（默认隐藏）
        self.slot_bar = tk.Frame(self.root, bg=P["goldbg"])
        self.slot_label = tk.Label(self.slot_bar, text="", bg=P["goldbg"],
                                   fg="#E6A23C" if self.theme == "dark" else "#7A3E00",
                                   font=("Microsoft YaHei UI", 9), anchor="w")
        self.slot_label.pack(side="left", fill="x", expand=True, padx=8, pady=4)
        tk.Button(self.slot_bar, text="清除条件", command=self.clear_slot_filter, bg=P["goldbg"],
                  fg="#E6A23C" if self.theme == "dark" else "#7A3E00", relief="flat",
                  font=("Microsoft YaHei UI", 9)).pack(side="right", padx=6, pady=2)

        # ============ 主体 ============
        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True, padx=14, pady=(0, 4))
        self.body = body

        # ---------- 左侧导航 ----------
        side = tk.Frame(body, bg=SIDE, width=206)
        side.pack(side="left", fill="y", padx=(0, 10))
        side.pack_propagate(False)

        brand = tk.Frame(side, bg=SIDE)
        brand.pack(fill="x", padx=10, pady=(6, 1))
        tk.Label(brand, text="LTZ", bg=BLUE, fg="#FFFFFF", font=("Microsoft YaHei UI", 9, "bold"),
                 width=3, pady=3).pack(side="left")
        bwrap = tk.Frame(brand, bg=SIDE)
        bwrap.pack(side="left", padx=(8, 0))
        tk.Label(bwrap, text="片库管理", bg=SIDE, fg=TEXT, font=("Microsoft YaHei UI", 10, "bold"),
                 anchor="w").pack(fill="x")
        tk.Label(bwrap, text=f"LTX LIBRARY · v{APP_VERSION}", bg=SIDE, fg=MUTED,
                 font=("Microsoft YaHei UI", 7), anchor="w").pack(fill="x")

        tk.Label(side, text="筛选", bg=SIDE, fg=MUTED, font=("Microsoft YaHei UI", 8),
                 anchor="w").pack(fill="x", padx=12, pady=(5, 1))
        for name, val in (("全部", "all"), ("未下载", "no"), ("已下载", "yes"),
                          ("喜欢", "like"), ("失效", "dead")):
            b = tk.Button(side, text=name, command=lambda v=val: self.set_filter(v),
                          bg=SIDE, fg=SUB, relief="flat", bd=0, anchor="w",
                          activebackground=SIDE, activeforeground=TEXT,
                          cursor="hand2", font=("Microsoft YaHei UI", 9), padx=12, pady=2)
            b.pack(fill="x", padx=4, pady=1)
            self.nav_btns[val] = b
        tk.Frame(side, bg=BORDER, height=1).pack(fill="x", padx=8, pady=(5, 3))

        tk.Label(side, text="时间段（发行日期）", bg=SIDE, fg=MUTED, font=("Microsoft YaHei UI", 8),
                 anchor="w").pack(fill="x", padx=12, pady=(0, 2))
        row = tk.Frame(side, bg=SIDE)
        row.pack(fill="x", padx=8)
        tk.Label(row, text="起", bg=SIDE, fg=SUB, font=("Microsoft YaHei UI", 8)).pack(side="left")
        self.d_from = tk.Entry(row, bg=P["inputbg"], fg=TEXT, insertbackground=TEXT, relief="flat",
                               font=("Microsoft YaHei UI", 8), highlightthickness=1,
                               highlightbackground=BORDER, highlightcolor=BLUE)
        self.d_from.pack(side="left", fill="x", expand=True, ipady=2, padx=(3, 0))
        row2 = tk.Frame(side, bg=SIDE)
        row2.pack(fill="x", padx=8, pady=(2, 0))
        tk.Label(row2, text="止", bg=SIDE, fg=SUB, font=("Microsoft YaHei UI", 8)).pack(side="left")
        self.d_to = tk.Entry(row2, bg=P["inputbg"], fg=TEXT, insertbackground=TEXT, relief="flat",
                             font=("Microsoft YaHei UI", 8), highlightthickness=1,
                             highlightbackground=BORDER, highlightcolor=BLUE)
        self.d_to.pack(side="left", fill="x", expand=True, ipady=2, padx=(3, 0))
        row3 = tk.Frame(side, bg=SIDE)
        row3.pack(fill="x", padx=5, pady=(2, 0))
        for _t, _a, _b in (("≤2020", "", "2020"), ("21-24", "2021", "2024"), ("25+", "2025", "")):
            tk.Button(row3, text=_t, command=lambda a=_a, b=_b: self.set_era(a, b),
                      bg=CARD2, fg=SUB, relief="flat", bd=0, cursor="hand2",
                      activebackground=BORDER, font=("Microsoft YaHei UI", 7),
                      padx=1, pady=1).pack(side="left", padx=1)
        tk.Button(row3, text="应用", command=self.apply_date_filter, bg=P["nav_on"], fg=BLUE,
                  relief="flat", bd=0, cursor="hand2", font=("Microsoft YaHei UI", 7), padx=1, pady=1
                  ).pack(side="left", padx=1)
        tk.Button(row3, text="清除", command=self.clear_date_filter, bg=CARD2, fg=SUB,
                  relief="flat", bd=0, cursor="hand2", font=("Microsoft YaHei UI", 7), padx=1, pady=1
                  ).pack(side="left", padx=1)
        self.d_from.bind("<Return>", lambda e: self.apply_date_filter())
        self.d_to.bind("<Return>", lambda e: self.apply_date_filter())
        tk.Label(side, text="搜索：空格=同时满足；可写\n女优:三上 片商:MOODYZ 年:2024",
                 bg=SIDE, fg=MUTED, font=("Microsoft YaHei UI", 7), justify="left",
                 anchor="w", wraplength=186).pack(fill="x", padx=10, pady=(2, 0))

        tk.Frame(side, bg=BORDER, height=1).pack(fill="x", padx=8, pady=(4, 3))
        tk.Label(side, text="快捷筛选", bg=SIDE, fg=MUTED, font=("Microsoft YaHei UI", 8),
                 anchor="w").pack(fill="x", padx=12, pady=(0, 2))
        qrow = tk.Frame(side, bg=SIDE)
        qrow.pack(fill="x", padx=5, pady=1)
        for _t, _k in (("女优", "女优"), ("片商", "片商"), ("分类", "分类")):
            tk.Button(qrow, text=_t, command=lambda k=_k: self._open_picker(k),
                      bg=CARD2, fg=SUB, relief="flat", bd=0, cursor="hand2",
                      activebackground=BORDER, font=("Microsoft YaHei UI", 8),
                      padx=4, pady=1).pack(side="left", padx=1)
        qrow2 = tk.Frame(side, bg=SIDE)
        qrow2.pack(fill="x", padx=5, pady=(2, 0))
        tk.Button(qrow2, text="评分 ≥4.5", command=self._quick_rating, bg=CARD2, fg=SUB,
                  relief="flat", bd=0, cursor="hand2", activebackground=BORDER,
                  font=("Microsoft YaHei UI", 8), padx=5, pady=1).pack(side="left", padx=1)
        self.privacy_btn = tk.Button(qrow2, text=("🙈 隐私：开" if self.privacy else "🙈 隐私"),
                                     command=self._toggle_privacy,
                                     bg=(P["nav_on"] if self.privacy else CARD2),
                                     fg=(BLUE if self.privacy else SUB),
                                     relief="flat", bd=0, cursor="hand2", activebackground=BORDER,
                                     font=("Microsoft YaHei UI", 8), padx=5, pady=1)
        self.privacy_btn.pack(side="left", padx=1)

        tk.Frame(side, bg=BORDER, height=1).pack(fill="x", padx=8, pady=(5, 3))
        mkbtn(side, "↩ 撤销 (Ctrl+Z)", self.undo, kind="danger", small=True).pack(fill="x", padx=6, pady=1)
        mkbtn(side, "📂 选择 Excel", self.choose_file, kind="soft", small=True).pack(side="bottom", fill="x", padx=6, pady=6)

        # ---------- 右侧详情 ----------
        right = tk.Frame(body, bg=CARD, width=252, highlightbackground=BORDER, highlightthickness=1)
        right.pack(side="right", fill="y", padx=(10, 0))
        right.pack_propagate(False)
        tk.Label(right, text="作品详情", bg=CARD, fg=MUTED, font=("Microsoft YaHei UI", 8),
                 anchor="w").pack(fill="x", padx=14, pady=(8, 0))
        cover_wrap = tk.Frame(right, bg=CARD2, width=220, height=128)
        cover_wrap.pack(padx=14, pady=(6, 8))
        cover_wrap.pack_propagate(False)
        self.cover = tk.Label(cover_wrap, bg=CARD2, text="无封面（点击可放大）", fg=MUTED,
                              cursor="hand2", font=("Microsoft YaHei UI", 9))
        self.cover.pack(fill="both", expand=True)
        self.cover.bind("<Button-1>", lambda e: self.zoom_cover())
        self.info = tk.Label(right, bg=CARD, fg=TEXT, justify="left", wraplength=224,
                             font=("Microsoft YaHei UI", 8), anchor="nw")
        self.info.pack(fill="x", padx=14)

        tk.Frame(right, bg=BORDER, height=1).pack(fill="x", padx=14, pady=7)

        btns = tk.Frame(right, bg=CARD)
        btns.pack(fill="x", padx=14)
        btns.columnconfigure(0, weight=1)
        btns.columnconfigure(1, weight=1)
        self.b_down = mkbtn(btns, "标记已下载", lambda: self.toggle("down"), kind="primary", small=True)
        self.b_down.grid(row=0, column=0, sticky="ew", padx=(0, 3))
        self.b_like = mkbtn(btns, "♡ 喜欢", lambda: self.toggle("like"), kind="soft", small=True)
        self.b_like.grid(row=0, column=1, sticky="ew", padx=(3, 0))

        btns2 = tk.Frame(right, bg=CARD)
        btns2.pack(fill="x", padx=14, pady=(6, 0))
        self.rate_lab = tk.Label(btns2, text="大众评分 —", bg=CARD, fg=P["gold"],
                                 font=("Microsoft YaHei UI", 8))
        self.rate_lab.pack(side="left")
        mkbtn(btns2, "✓ 正常", self.mark_ok, kind="soft", small=True).pack(side="right")
        mkbtn(btns2, "✗ 失效", self.mark_dead, kind="danger", small=True).pack(side="right", padx=(0, 3))

        lnk = tk.Frame(right, bg=CARD)
        lnk.pack(fill="x", padx=14, pady=(9, 0))
        tk.Label(lnk, text="链接选项", bg=CARD, fg=MUTED, font=("Microsoft YaHei UI", 8),
                 anchor="w").pack(fill="x")
        st = ttk.Style()
        try:
            st.theme_use("clam")
        except Exception:
            pass
        try:
            st.configure("TCombobox", fieldbackground=P["inputbg"], background=CARD, foreground=TEXT,
                         arrowcolor=SUB, bordercolor=BORDER, lightcolor=P["inputbg"], darkcolor=P["inputbg"])
            st.map("TCombobox", fieldbackground=[("readonly", P["inputbg"])],
                   foreground=[("readonly", TEXT)], background=[("readonly", CARD)])
        except Exception:
            pass
        self.lab = ttk.Combobox(lnk, state="readonly", width=24, font=("Microsoft YaHei UI", 8))
        self.lab.pack(fill="x", pady=(3, 5))
        lnk2 = tk.Frame(right, bg=CARD)
        lnk2.pack(fill="x", padx=14)
        for i in range(3):
            lnk2.columnconfigure(i, weight=1)
        mkbtn(lnk2, "复制番号", self.copy_code, kind="soft", small=True).grid(row=0, column=0, sticky="ew", padx=(0, 2))
        self.b_copy = mkbtn(lnk2, "复制链接", self.copy_link, kind="soft", small=True)
        self.b_copy.grid(row=0, column=1, sticky="ew", padx=2)
        mkbtn(lnk2, "更新链接", self.update_link, kind="soft", small=True).grid(row=0, column=2, sticky="ew", padx=(2, 0))

        # ---------- 中间：结果区 ----------
        mid = tk.Frame(body, bg=BG)
        mid.pack(side="left", fill="both", expand=True)
        self.mid = mid

        bar = tk.Frame(mid, bg=BG)
        bar.pack(fill="x", pady=(2, 5))
        self.filter_lab = tk.Label(bar, text="当前：全部", bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 8),
                                   anchor="w")
        self.filter_lab.pack(side="left", fill="x", expand=True)
        self.sort_btn = mkbtn(bar, f"排序：{self.sort_mode} ▾", self._cycle_sort, kind="soft", small=True)
        self.sort_btn.pack(side="right")

        results = tk.Frame(mid, bg=BG)
        results.pack(fill="both", expand=True)
        self.results_wrap = results

        # 封面墙
        self.poster_wrap = tk.Frame(results, bg=BG)
        self.poster_canvas = tk.Canvas(self.poster_wrap, bg=BG, highlightthickness=0, bd=0)
        self.poster_vsb = tk.Scrollbar(self.poster_wrap, command=self.poster_canvas.yview, relief="flat", bd=0)
        self.poster_canvas.configure(yscrollcommand=self.poster_vsb.set)
        self.poster_vsb.pack(side="right", fill="y")
        self.poster_canvas.pack(side="left", fill="both", expand=True)
        self.poster_inner = tk.Frame(self.poster_canvas, bg=BG)
        self.poster_win = self.poster_canvas.create_window((0, 0), window=self.poster_inner, anchor="nw")
        self.poster_inner.bind("<Configure>", lambda e: self.poster_canvas.configure(scrollregion=self.poster_canvas.bbox("all")))
        self.poster_canvas.bind("<Configure>", lambda e: self.poster_canvas.itemconfigure(self.poster_win, width=e.width))

        # 列表视图
        self.list_wrap = tk.Frame(results, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Treeview", background=CARD, fieldbackground=CARD,
                        foreground=TEXT, rowheight=30, borderwidth=0,
                        font=("Microsoft YaHei UI", 9))
        style.map("Treeview", background=[("selected", P["sel"])], foreground=[("selected", TEXT)])
        style.configure("Treeview.Heading", background=P["tree_head"], foreground=MUTED,
                        relief="flat", font=("Microsoft YaHei UI", 8), borderwidth=0)
        style.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        cols = ("code", "title", "actress", "down", "like", "rate", "status")
        self.tree = ttk.Treeview(self.list_wrap, columns=cols, show="headings", selectmode="browse")
        heads = {"code": ("番号", 92), "title": ("标题", 300), "actress": ("女优", 120),
                 "down": ("已下载", 62), "like": ("喜欢", 52), "rate": ("星级", 80),
                 "status": ("状态", 54)}
        for c in cols:
            self.tree.heading(c, text=heads[c][0])
            self.tree.column(c, width=heads[c][1], anchor="w",
                             stretch=(c == "title"), minwidth=60)
        self.tree.heading("code", text="番号 ⇅", command=lambda: self._sort_by("番号↑"))
        self.tree.heading("rate", text="星级 ⇅", command=lambda: self._sort_by("评分↓"))
        vs = tk.Scrollbar(self.list_wrap, command=self.tree.yview, relief="flat", bd=0)
        vs.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=vs.set)
        self.tree.pack(fill="both", expand=True, side="left", padx=(4, 0), pady=4)

        def _fit_cols(_e=None):
            total = self.tree.winfo_width()
            fixed = 92 + 120 + 62 + 52 + 80 + 54
            tw = max(150, total - fixed - 8)
            self.tree.column("title", width=tw)
        self.tree.bind("<Configure>", _fit_cols)
        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        self.tree.bind("<Control-z>", lambda e: self.undo())
        self.tree.bind("<space>", lambda e: self.toggle("down"))
        self.tree.bind("<l>", lambda e: self.toggle("like"))
        self.tree.bind("<Button-3>", self._tree_context)
        self.tree.bind("<Double-Button-1>", self._tree_zoom)

        # 分页
        self.pager = tk.Frame(mid, bg=BG)
        self.pager.pack(fill="x", pady=(4, 0))
        self.pager_lab = tk.Label(self.pager, text="", bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 8))
        self.pager_lab.pack(side="left")
        self.pager_btns = tk.Frame(self.pager, bg=BG)
        self.pager_btns.pack(side="right")

        self.status = tk.Label(self.root, text="", bg=BG, fg=MUTED, anchor="w",
                               font=("Microsoft YaHei UI", 8))
        self.status.pack(fill="x", padx=16, pady=(2, 6))

        try:
            self.root.unbind_all("<MouseWheel>")
        except Exception:
            pass
        self.root.bind_all("<MouseWheel>", self._on_mousewheel)
        self._apply_view()
        self._paint_nav()

    # ---------------- 视图切换 / 主题 ----------------
    def _on_mousewheel(self, e):
        if getattr(self, "view_mode", "poster") != "poster":
            return
        try:
            self.poster_canvas.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units")
        except Exception:
            pass

    def _apply_view(self):
        P = self._pal()
        if getattr(self, "view_mode", "poster") == "poster":
            try:
                self.list_wrap.pack_forget()
                self.poster_wrap.pack(fill="both", expand=True)
            except Exception:
                pass
        else:
            try:
                self.poster_wrap.pack_forget()
                self.list_wrap.pack(fill="both", expand=True)
            except Exception:
                pass
        for val, b in getattr(self, "view_btns", {}).items():
            on = (val == getattr(self, "view_mode", "poster"))
            try:
                b.configure(bg=P["nav_on"] if on else P["card"],
                            fg=P["accent"] if on else P["sub"],
                            font=("Microsoft YaHei UI", 9, "bold" if on else "normal"))
            except Exception:
                pass

    def _set_view(self, v):
        if v == getattr(self, "view_mode", None):
            return
        self.view_mode = v
        self._save_ui_cfg(view_mode=v)
        self._apply_view()
        self._last_poster_key = None
        self.reload_rows()

    def _toggle_theme(self):
        self.theme = "light" if self.theme == "dark" else "dark"
        self._save_ui_cfg(theme=self.theme)
        self._rebuild_ui()

    def _focus_search_key(self, e=None):
        try:
            w = self.root.focus_get()
            if isinstance(w, (tk.Entry, ttk.Entry)):
                return
        except Exception:
            pass
        try:
            self.q.focus_set()
            self.q.select_range(0, "end")
        except Exception:
            pass

    def _sort_by(self, mode):
        self.sort_mode = mode
        self._save_ui_cfg(sort_mode=mode)
        self.page = 1
        self._last_poster_key = None
        self.reload_rows()

    def _toggle_privacy(self):
        self.privacy = not bool(getattr(self, "privacy", False))
        self._save_ui_cfg(privacy=bool(self.privacy))
        try:
            self._cover_photo.clear()
        except Exception:
            pass
        P = self._pal()
        try:
            self.privacy_btn.configure(bg=(P["nav_on"] if self.privacy else P["card2"]),
                                       fg=(P["accent"] if self.privacy else P["sub"]),
                                       text=("🙈 隐私：开" if self.privacy else "🙈 隐私"))
        except Exception:
            pass
        self._last_poster_key = None
        self.reload_rows()
        if getattr(self, "cur", None):
            self.on_select(it=self.cur)

    def _tree_zoom(self, e=None):
        try:
            sel = self.tree.selection()
            if sel:
                r = int(sel[0])
                it = next((x for x in self.rows if x["r"] == r), None)
                if it:
                    self.zoom_by_code(it["code"])
        except Exception:
            pass

    def _tree_context(self, e):
        try:
            row = self.tree.identify_row(e.y)
            if not row:
                return
            it = next((x for x in self.rows if x["r"] == int(row)), None)
            if it:
                self._popup_menu(e, it)
        except Exception:
            pass

    def _popup_menu(self, e, it):
        P = self._pal()
        try:
            self.cur = it
            self._select_row(it["r"])
            self.on_select(it=it)
        except Exception:
            pass
        try:
            m = tk.Menu(self.root, tearoff=0, bg=P["card"], fg=P["text"],
                        activebackground=P["nav_on"], activeforeground=P["accent"],
                        bd=0, font=("Microsoft YaHei UI", 9))
            m.add_command(label="🔍 看大图", command=lambda: self.zoom_by_code(it["code"]))
            m.add_command(label="📋 复制番号", command=lambda: self.copy_code())
            m.add_command(label="🔗 复制链接", command=lambda: self.copy_link())
            m.add_separator()
            m.add_command(label="✓ 标记已下载 / 取消", command=lambda: self.toggle("down"))
            m.add_command(label="♥ 喜欢 / 取消", command=lambda: self.toggle("like"))
            m.add_command(label="✗ 标记失效", command=lambda: self.mark_dead())
            m.add_command(label="↩ 恢复正常", command=lambda: self.mark_ok())
            m.tk_popup(e.x_root, e.y_root)
            try:
                m.grab_release()
            except Exception:
                pass
        except Exception:
            pass

    def _rebuild_ui(self):
        st = {
            "q": self.q.get() if hasattr(self, "q") else "",
            "df": self.d_from.get() if hasattr(self, "d_from") else "",
            "dt": self.d_to.get() if hasattr(self, "d_to") else "",
            "filter": getattr(self, "filter", "all"),
            "page": getattr(self, "page", 1),
            "cur": getattr(self, "cur", None),
        }
        for w in self.root.winfo_children():
            try:
                w.destroy()
            except Exception:
                pass
        self.nav_btns = {}
        self.view_btns = {}
        self._poster_cards = []
        self._last_poster_key = None
        self._slot_filter = None
        self._build_ui()
        self.filter = st["filter"]
        self.page = st["page"]
        self.q.delete(0, "end")
        if st["q"]:
            self.q.insert(0, st["q"])
        self.d_from.delete(0, "end")
        self.d_to.delete(0, "end")
        if st["df"]:
            self.d_from.insert(0, st["df"])
        if st["dt"]:
            self.d_to.insert(0, st["dt"])
        self._paint_nav()
        self.reload_rows()
        cur = st["cur"]
        if cur:
            it = next((x for x in self.rows if x["r"] == cur["r"]), None)
            if it:
                self.cur = it
                self._select_row(it["r"])
                self.on_select(it=it)

    # ---------------- 导航 / 筛选 ----------------
    def _paint_nav(self):
        P = self._pal()
        for val, btn in getattr(self, "nav_btns", {}).items():
            if val == getattr(self, "filter", "all"):
                btn.configure(bg=P["nav_on"], fg=P["accent"], font=("Microsoft YaHei UI", 9, "bold"))
            else:
                btn.configure(bg=P["side"], fg=P["sub"], font=("Microsoft YaHei UI", 9))

    def _on_q_change(self, _=None):
        self.page = 1
        self._last_poster_key = None
        self.reload_rows()

    def clear_search(self):
        self.q.delete(0, "end")
        self.page = 1
        self._last_poster_key = None
        self.reload_rows()
        self.q.focus_set()

    def set_filter(self, f):
        if getattr(self, "_slot_filter", None):
            self._slot_filter = None
            self._slot_exclude_dl = False
            try:
                self.slot_bar.pack_forget()
            except Exception:
                pass
        self.filter = f
        self.page = 1
        self._last_poster_key = None
        self._paint_nav()
        self.reload_rows()

    def apply_date_filter(self, _=None):
        self.page = 1
        self._last_poster_key = None
        self.reload_rows()

    def clear_date_filter(self):
        for w in (getattr(self, "d_from", None), getattr(self, "d_to", None)):
            try:
                w.delete(0, "end")
            except Exception:
                pass
        self.page = 1
        self._last_poster_key = None
        self.reload_rows()

    def set_era(self, a, b):
        for w, v in ((getattr(self, "d_from", None), a), (getattr(self, "d_to", None), b)):
            try:
                w.delete(0, "end")
                if v:
                    w.insert(0, v)
            except Exception:
                pass
        self.page = 1
        self._last_poster_key = None
        self.reload_rows()

    def _cycle_sort(self):
        order = ["默认", "日期↓", "评分↓", "番号↑"]
        try:
            i = order.index(self.sort_mode)
        except ValueError:
            i = 0
        self.sort_mode = order[(i + 1) % len(order)]
        self._save_ui_cfg(sort_mode=self.sort_mode)
        self.page = 1
        self._last_poster_key = None
        self.reload_rows()

    def _quick_rating(self):
        cur = self.q.get().strip()
        self.q.delete(0, "end")
        if cur != "评分:>=4.5":
            self.q.insert(0, "评分:>=4.5")
        self._on_q_change()

    def _open_picker(self, kind):
        P = self._pal()
        prefix = {"女优": "女优", "片商": "片商", "分类": "分类"}.get(kind, kind)
        counts = {}
        for it in self.rows:
            raw = str(it.get({"女优": "actress", "片商": "maker", "分类": "genre"}.get(kind, kind)) or "")
            parts = [p.strip() for p in re.split(r"[/／]", raw) if p.strip()] if kind in ("女优", "分类") else ([raw.strip()] if raw.strip() else [])
            for p in parts:
                counts[p] = counts.get(p, 0) + 1
        items = sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))
        win = tk.Toplevel(self.root)
        win.title(f"选择{kind}")
        win.geometry("400x560")
        win.configure(bg=P["side"])
        tk.Label(win, text=f"选择{kind}（双击选择）", bg=P["side"], fg=P["text"],
                 font=("Microsoft YaHei UI", 10, "bold"), anchor="w").pack(fill="x", padx=10, pady=(8, 4))
        ent = tk.Entry(win, bg=P["inputbg"], fg=P["text"], insertbackground=P["text"], relief="flat",
                       font=("Microsoft YaHei UI", 10), highlightthickness=1, highlightbackground=P["border"])
        ent.pack(fill="x", padx=10, ipady=4)
        lb = tk.Listbox(win, bg=P["card"], fg=P["text"], selectbackground=P["accent"], selectforeground="#fff",
                        relief="flat", bd=0, font=("Microsoft YaHei UI", 10), activestyle="none")
        lb.pack(fill="both", expand=True, padx=10, pady=(6, 8))

        def refresh(_e=None):
            key = self._norm(ent.get())
            lb.delete(0, "end")
            for name, n in items:
                if not key or key in self._norm(name):
                    lb.insert("end", f"{name}    ({n})")
            lb._names = [name for name, n in items if not key or key in self._norm(name)]

        def choose(_e=None):
            sel = lb.curselection()
            if not sel:
                return
            names = getattr(lb, "_names", [])
            if sel[0] < len(names):
                name = names[sel[0]]
                self.q.delete(0, "end")
                self.q.insert(0, f"{prefix}:{name}")
                win.destroy()
                self._on_q_change()

        ent.bind("<KeyRelease>", refresh)
        lb.bind("<Double-Button-1>", choose)
        lb.bind("<Return>", choose)
        ent.bind("<Return>", choose)
        refresh()
        ent.focus_set()

    # ---------------- 结果渲染 ----------------
    def _after_reload(self, vis):
        try:
            self._update_counts(vis)
        except Exception:
            pass
        try:
            self._update_filterbar()
        except Exception:
            pass
        try:
            if getattr(self, "view_mode", "poster") == "poster":
                self._render_poster(vis)
            self._render_pager(len(vis))
        except Exception:
            pass

    def _update_counts(self, vis):
        P = self._pal()
        rows = self.rows
        total = len(rows)
        n_no = sum(1 for it in rows if it.get("down") != "是")
        n_yes = sum(1 for it in rows if it.get("down") == "是")
        n_like = sum(1 for it in rows if it.get("like") == "是")
        n_dead = sum(1 for it in rows if it.get("status") == "失效")
        names = {"all": "全部", "no": "未下载", "yes": "已下载", "like": "喜欢", "dead": "失效"}
        counts = {"all": total, "no": n_no, "yes": n_yes, "like": n_like, "dead": n_dead}
        for val, b in getattr(self, "nav_btns", {}).items():
            try:
                b.configure(text=f"{names[val]}    {counts[val]}")
            except Exception:
                pass
        try:
            self.h_title.config(text=names.get(getattr(self, "filter", "all"), "全部"))
            self.h_count.config(text=f"{len(vis)} 部 / 共 {total} 部")
        except Exception:
            pass

    def _update_filterbar(self):
        parts = []
        names = {"all": "全部", "no": "未下载", "yes": "已下载", "like": "喜欢", "dead": "失效"}
        if getattr(self, "filter", "all") != "all":
            parts.append(names.get(self.filter, self.filter))
        try:
            toks = self._search_tokens()
        except Exception:
            toks = []
        if toks:
            parts.append("搜索：" + " ".join(toks))
        try:
            lo, hi = self._date_range()
        except Exception:
            lo, hi = "", ""
        if lo or hi:
            parts.append(f"时间段：{lo or '…'} ~ {hi or '…'}")
        sf = getattr(self, "_slot_filter", None)
        if sf:
            parts.append("条件：" + " ｜ ".join(f"{c}={v}" for c, v in sf))
        txt = "当前：" + (" ｜ ".join(parts) if parts else "全部")
        try:
            self.filter_lab.config(text=txt)
        except Exception:
            pass
        try:
            self.sort_btn.config(text=f"排序：{self.sort_mode} ▾")
        except Exception:
            pass

    def _poster_photo(self, code):
        cache = getattr(self, "_cover_photo", None)
        if cache is None:
            cache = {}
            self._cover_photo = cache
        priv = bool(getattr(self, "privacy", False))
        key = code + ("!#" if priv else "")
        if key in cache:
            return cache[key]
        p = os.path.join(COVER_DIR, code + ".jpg")
        if not os.path.exists(p):
            cache[key] = None
            return None
        try:
            from PIL import Image, ImageTk
            im = Image.open(p).convert("RGB")
            im.thumbnail((126, 78))
            if priv:
                from PIL import ImageFilter
                im = im.filter(ImageFilter.GaussianBlur(5))
            ph = ImageTk.PhotoImage(im)
            if len(cache) > 500:
                cache.clear()
            cache[key] = ph
            return ph
        except Exception:
            cache[key] = None
            return None

    def _make_card(self, parent, it):
        P = self._pal()
        code = it["code"].upper()
        cur = getattr(self, "cur", None)
        sel = bool(cur and cur.get("r") == it["r"])
        card = tk.Frame(parent, bg=P["card"], highlightbackground=(P["accent"] if sel else P["border"]),
                        highlightthickness=(2 if sel else 1), cursor="hand2")
        cov = tk.Frame(card, bg=P["card2"], width=126, height=78)
        cov.pack_propagate(False)
        cov.pack(fill="x", padx=3, pady=(3, 0))
        ph = self._poster_photo(code)
        if ph:
            lab = tk.Label(cov, image=ph, bg=P["card2"], cursor="hand2")
            lab.image = ph
            lab.pack(expand=True)
        else:
            tk.Label(cov, text="无封面", bg=P["card2"], fg=P["muted"],
                     font=("Microsoft YaHei UI", 8), cursor="hand2").pack(expand=True)
        meta = tk.Frame(card, bg=P["card"])
        meta.pack(fill="x", padx=5, pady=(2, 3))
        row = tk.Frame(meta, bg=P["card"])
        row.pack(fill="x")
        tk.Label(row, text=code, bg=P["card"], fg=P["text"], font=("Microsoft YaHei UI", 8, "bold"),
                 anchor="w", cursor="hand2").pack(side="left")
        rv = it.get("rating")
        if rv not in (None, ""):
            try:
                tk.Label(row, text=f"★ {float(rv):.2f}", bg=P["card"], fg=P["gold"],
                         font=("Microsoft YaHei UI", 6), cursor="hand2").pack(side="right")
            except Exception:
                pass
        title = str(it.get("title") or "").strip()
        tk.Label(meta, text=(title[:11] + "…" if len(title) > 11 else title) or "（无标题）",
                 bg=P["card"], fg=P["sub"], font=("Microsoft YaHei UI", 7), anchor="w",
                 cursor="hand2").pack(fill="x", pady=(1, 0))
        d = ""
        try:
            d = self._date_of(it)
        except Exception:
            d = ""
        act = " / ".join([a.strip() for a in str(it.get("actress") or "").split("/")[:2] if a.strip()])
        sub = (act + (" · " if act and d else "") + d) if (act or d) else "—"
        tk.Label(meta, text=sub[:13], bg=P["card"], fg=P["muted"], font=("Microsoft YaHei UI", 6),
                 anchor="w", cursor="hand2").pack(fill="x", pady=(1, 0))
        badges = []
        if it.get("down") == "是":
            badges.append(("✓ 已下载", P["green"]))
        if it.get("like") == "是":
            badges.append(("♥", P["pink"]))
        if it.get("status") == "失效":
            badges.append(("失效", P["muted"]))
        if badges:
            br = tk.Frame(meta, bg=P["card"])
            br.pack(fill="x", pady=(4, 0))
            for txt, col in badges:
                tk.Label(br, text=txt, bg=col, fg="#FFFFFF", font=("Microsoft YaHei UI", 6, "bold"),
                         padx=3, cursor="hand2").pack(side="left", padx=(0, 2))

        def walk(w):
            yield w
            for ch in w.winfo_children():
                yield from walk(ch)
        for w in walk(card):
            w.bind("<Button-1>", lambda e, t=it: self._poster_click(t))
            w.bind("<Double-Button-1>", lambda e, t=it: self.zoom_by_code(t["code"]))
            w.bind("<Button-3>", lambda e, t=it: self._popup_menu(e, t))
        return card

    def _poster_click(self, it):
        self.cur = it
        self._select_row(it["r"])
        self.on_select(it=it)
        self._paint_cards()

    def _paint_cards(self):
        P = self._pal()
        cur = getattr(self, "cur", None)
        cur_r = cur.get("r") if cur else None
        for card, it in getattr(self, "_poster_cards", []):
            try:
                sel = (it["r"] == cur_r)
                card.configure(highlightbackground=(P["accent"] if sel else P["border"]),
                               highlightthickness=(2 if sel else 1))
            except Exception:
                pass

    def _render_poster(self, vis):
        cv = getattr(self, "poster_canvas", None)
        if cv is None:
            return
        inner = self.poster_inner
        for w in inner.winfo_children():
            w.destroy()
        self._poster_cards = []
        total = len(vis)
        pages = max(1, (total + self.page_size - 1) // self.page_size)
        if self.page > pages:
            self.page = pages
        if self.page < 1:
            self.page = 1
        start = (self.page - 1) * self.page_size
        page_items = vis[start:start + self.page_size]
        W = cv.winfo_width()
        if W < 50:
            W = 740
        cols = max(2, min(8, int((W - 8) // 150) or 4))
        for c in range(cols):
            inner.columnconfigure(c, weight=1, uniform="poster")
        for i, it in enumerate(page_items):
            card = self._make_card(inner, it)
            card.grid(row=i // cols, column=i % cols, padx=3, pady=2, sticky="n")
            self._poster_cards.append((card, it))
        keep = 0.0
        try:
            if getattr(self, "_last_poster_key", None) == (self.page, total, cols):
                keep = cv.yview()[0]
        except Exception:
            keep = 0.0
        self._last_poster_key = (self.page, total, cols)
        try:
            inner.update_idletasks()
            cv.configure(scrollregion=cv.bbox("all"))
            cv.yview_moveto(keep)
        except Exception:
            pass

    def _render_pager(self, total):
        P = self._pal()
        if getattr(self, "view_mode", "poster") != "poster":
            try:
                self.pager_lab.config(text=f"共 {total} 部（列表视图显示全部）")
                for w in self.pager_btns.winfo_children():
                    w.destroy()
            except Exception:
                pass
            return
        pages = max(1, (total + self.page_size - 1) // self.page_size)
        if self.page > pages:
            self.page = pages
        a = (self.page - 1) * self.page_size + 1 if total else 0
        b = min(total, self.page * self.page_size)
        try:
            self.pager_lab.config(text=f"显示 {a}–{b} / 共 {total} 部")
            for w in self.pager_btns.winfo_children():
                w.destroy()

            def mk(txt, page, on=False, disabled=False):
                btn = tk.Button(self.pager_btns, text=txt, relief="flat", bd=0, cursor="hand2",
                                font=("Microsoft YaHei UI", 8), padx=7, pady=2,
                                bg=(P["accent"] if on else P["card"]),
                                fg=("#FFFFFF" if on else P["sub"]),
                                activebackground=P["accent_hover"] if on else P["border"])
                if disabled:
                    btn.configure(state="disabled", disabledforeground=P["muted"])
                else:
                    btn.configure(command=lambda p=page: self._goto_page(p))
                btn.pack(side="left", padx=2)

            mk("‹", self.page - 1, disabled=(self.page <= 1))
            if pages <= 7:
                nums = list(range(1, pages + 1))
            else:
                nums = [1]
                if self.page > 3:
                    nums.append("…")
                nums += [n for n in range(max(2, self.page - 1), min(pages - 1, self.page + 1) + 1)]
                if self.page < pages - 2:
                    nums.append("…")
                nums.append(pages)
            for n in nums:
                if n == "…":
                    tk.Label(self.pager_btns, text="…", bg=P["bg"], fg=P["muted"],
                             font=("Microsoft YaHei UI", 8)).pack(side="left", padx=2)
                else:
                    mk(str(n), n, on=(n == self.page))
            mk("›", self.page + 1, disabled=(self.page >= pages))
        except Exception:
            pass

    def _goto_page(self, p):
        pages = max(1, (len(getattr(self, "visible_rows", [])) + self.page_size - 1) // self.page_size)
        p = max(1, min(pages, int(p)))
        if p == self.page:
            return
        self.page = p
        self._last_poster_key = None
        vis = getattr(self, "visible_rows", [])
        self._render_poster(vis)
        self._render_pager(len(vis))
        try:
            self.poster_canvas.yview_moveto(0)
        except Exception:
            pass

    # ---------------- 选中 / 详情 ----------------
    def on_select(self, _=None, it=None):
        if it is None:
            try:
                sel = self.tree.selection()
            except Exception:
                sel = ()
            if not sel:
                self._paint_cards()
                return
            r = int(sel[0])
            it = next((x for x in self.rows if x["r"] == r), None)
            if not it:
                return
        P = self._pal()
        self.cur = it
        self.info.config(text=self._info_text(it))
        self.fetch_date(it)
        self.b_down.config(text="✓ 已下载" if it["down"] == "是" else "标记已下载",
                           bg=P["green"] if it["down"] == "是" else P["card2"],
                           fg="#FFFFFF" if it["down"] == "是" else P["sub"])
        self.b_like.config(text="♥ 喜欢" if it["like"] == "是" else "♡ 喜欢",
                           bg=P["pink"] if it["like"] == "是" else P["card2"],
                           fg="#FFFFFF" if it["like"] == "是" else P["sub"])
        rv = it["rating"]
        st = (it.get("stars") or "").strip()
        if not st and rv not in (None, ""):
            st = self._stars(rv)
        if st:
            num = f"  {float(rv):.2f} 分" if rv not in (None, "") else ""
            self.rate_lab.config(text=st + num)
        else:
            self.rate_lab.config(text="大众评分 —")
        labels = []
        for o in self.opt.get(it["code"].upper(), []):
            mark = ("✓" if o["down"] == "是" else "") + ("♥" if o["like"] == "是" else "")
            labels.append(o["label"] + ("  " + mark if mark else ""))
        self.lab["values"] = labels
        if labels:
            self.lab.set(labels[0])
        else:
            self.lab.set("")
        self.load_cover(it)
        self._paint_cards()

    def load_cover(self, it):
        code = it["code"].upper()
        local = os.path.join(COVER_DIR, code + ".jpg")
        if os.path.exists(local):
            self._show_local_cover(local)
            return
        m = re.search(r"/v/([A-Za-z0-9]+)", it["jdb"] or "")
        if not m:
            self.cover.config(text="无封面", image="")
            return
        vid = m.group(1)
        url = f"https://c0.jdbstatic.com/covers/{vid[:2].lower()}/{vid}.jpg"
        threading.Thread(target=self._fetch_cover, args=(url, code), daemon=True).start()

    def zoom_by_code(self, code):
        pth = os.path.join(COVER_DIR, code.upper() + ".jpg")
        if not os.path.exists(pth):
            self.status.config(text=f"{code} 封面还没抓下来")
            return
        return self._show_cover_viewer(pth, code + " 封面")

    def zoom_cover(self):
        if self.cur:
            self.zoom_by_code(self.cur["code"])

    def _show_cover_viewer(self, pth, title="封面"):
        """封面大图查看器：窗口可自由缩放 / 最大化，图片自动按窗口比例缩放（点一下或 Esc 关闭）。"""
        try:
            from PIL import Image, ImageTk
            im = Image.open(pth).convert("RGB")
        except Exception:
            return None
        win = tk.Toplevel(self.root)
        win.title(title)
        win.configure(bg="#111111")
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        maxw, maxh = int(sw * 0.92), int(sh * 0.88)
        iw, ih = im.size
        # 初始：原图大小；小图至少放大到 720 宽（不超屏幕）；大图按屏幕缩放
        tw = min(maxw, max(iw, 720))
        if tw * ih / iw > maxh:
            tw = int(maxh * iw / ih)
        tw = max(240, tw)
        th = max(180, int(tw * ih / iw))
        x = max(0, (sw - tw) // 2)
        y = max(0, (sh - th) // 2 - 20)
        win.geometry(f"{tw}x{th}+{x}+{y}")
        try:
            win.minsize(320, 220)
        except Exception:
            pass
        lab = tk.Label(win, bg="#111111", cursor="hand2")
        lab.pack(fill="both", expand=True)
        st = {"photo": None, "job": None}

        def render():
            try:
                if not lab.winfo_exists():
                    return
                W, H = lab.winfo_width(), lab.winfo_height()
                if W < 8 or H < 8:
                    W, H = tw, th
                im2 = im.copy()
                rr = min(W / im2.width, H / im2.height)
                nw, nh = max(1, int(im2.width * rr)), max(1, int(im2.height * rr))
                if (nw, nh) != im2.size:
                    im2 = im2.resize((nw, nh), Image.LANCZOS)
                ph = ImageTk.PhotoImage(im2)
                lab.configure(image=ph, text="")
                lab.image = ph
                st["photo"] = ph
            except Exception:
                pass

        def on_cfg(e=None):
            try:
                if st["job"]:
                    win.after_cancel(st["job"])
            except Exception:
                pass
            try:
                st["job"] = win.after(60, render)
            except Exception:
                pass

        lab.bind("<Configure>", on_cfg)
        win.bind("<Escape>", lambda e: win.destroy())
        lab.bind("<Button-1>", lambda e: win.destroy())
        win.after(40, render)
        return win

    def _show_local_cover(self, path):
        try:
            from PIL import Image, ImageTk
            im = Image.open(path).convert("RGB")
            im.thumbnail((220, 126))
            if getattr(self, "privacy", False):
                from PIL import ImageFilter
                im = im.filter(ImageFilter.GaussianBlur(6))
            img = ImageTk.PhotoImage(im)
            self.cover.configure(image=img, text="")
            self.cover.image = img
        except Exception:
            pass

    def _fetch_cover(self, url, code=""):
        try:
            import io
            import urllib.request
            req = urllib.request.Request(url, headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36"})
            proxy = ""
            try:
                proxy = self._proxy() or ""
            except Exception:
                proxy = ""
            data = None
            for p in ([proxy] if proxy else []) + [""]:
                try:
                    if p:
                        opener = urllib.request.build_opener(
                            urllib.request.ProxyHandler({"http": p, "https": p}))
                    else:
                        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
                    data = opener.open(req, timeout=15).read()
                    if data:
                        break
                except Exception:
                    continue
            if not data:
                return
            if code and len(data) > 5000:
                try:
                    getattr(self, "_cover_photo", {}).pop(str(code).upper(), None)
                except Exception:
                    pass
                try:
                    pth = os.path.join(COVER_DIR, str(code).upper() + ".jpg")
                    if os.path.exists(pth) and os.path.getsize(pth) > 5000:
                        pass
                    else:
                        os.makedirs(COVER_DIR, exist_ok=True)
                        open(pth, "wb").write(data)
                except Exception:
                    pass
            try:
                self.root.after(0, lambda d=data: self._apply_cover_bytes(d))
            except Exception:
                pass
        except Exception:
            pass

    def _apply_cover_bytes(self, data):
        try:
            import io
            from PIL import Image, ImageTk
            im = Image.open(io.BytesIO(data)).convert("RGB")
            im.thumbnail((220, 126))
            if getattr(self, "privacy", False):
                from PIL import ImageFilter
                im = im.filter(ImageFilter.GaussianBlur(6))
            img = ImageTk.PhotoImage(im)
            self.cover.configure(image=img, text="")
            self.cover.image = img
        except Exception:
            pass

    def show_changelog(self):
        """显示同目录 更新日志.md / CHANGELOG.md。"""
        cands = []
        for base in (os.path.dirname(sys.executable), os.path.dirname(os.path.abspath(__file__))):
            for name in ("更新日志.md", "CHANGELOG.md", "更新日志.txt"):
                cands.append(os.path.join(base, name))
        path = next((c for c in cands if os.path.exists(c)), None)
        win = tk.Toplevel(self.root)
        win.title(f"更新日志 v{APP_VERSION}")
        win.geometry("720x560")
        win.configure(bg="#F2F3F5")
        txt = tk.Text(win, bg="#F2F3F5", fg="#1F2329", font=("Microsoft YaHei", 10),
                      wrap="word", relief="flat", padx=14, pady=12)
        sb = tk.Scrollbar(win, command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        txt.pack(fill="both", expand=True)
        if path:
            try:
                txt.insert("1.0", open(path, encoding="utf-8").read())
            except Exception as e:
                txt.insert("1.0", f"读取失败：{e}")
        else:
            txt.insert("1.0", f"当前版本 v{APP_VERSION}\n\n（未找到同目录的 更新日志.md 文件）")
        txt.configure(state="disabled")

    def check_update(self):
        """检查更新：manifest 可以是本地路径或 HTTP URL（config.json 的 update_manifest）。"""
        import urllib.request
        cfg = {}
        try:
            _cfgp = conf_path()
            if os.path.exists(_cfgp):
                cfg = json.load(open(_cfgp, encoding="utf-8"))
        except Exception:
            pass
        manifest_src = str(cfg.get("update_manifest") or UPDATE_MANIFEST_DEFAULT).strip()
        if not manifest_src:
            messagebox.showinfo(
                "检查更新",
                "还没有配置更新源。\n\n"
                "把新的 exe 和 update.json 放到共享文件夹/网盘/GitHub release，\n"
                "然后在 config.json 里加：\n"
                '  "update_manifest": "D:\\共享\\update.json"  或  URL',
                parent=self.root)
            return
        try:
            if manifest_src.lower().startswith(("http://", "https://")):
                with urllib.request.urlopen(manifest_src, timeout=15) as r:
                    info = json.loads(r.read().decode("utf-8"))
            else:
                info = json.load(open(manifest_src, encoding="utf-8"))
        except Exception as e:
            messagebox.showerror("检查更新", f"读取更新清单失败：\n{e}", parent=self.root)
            return
        new_ver = str(info.get("version") or "")
        if self._ver_tuple(new_ver) <= self._ver_tuple(APP_VERSION):
            messagebox.showinfo("检查更新", f"已是最新版 v{APP_VERSION}", parent=self.root)
            return
        notes = str(info.get("notes") or "")
        if not messagebox.askyesno("发现新版本",
                                   f"当前 v{APP_VERSION} → 新版本 v{new_ver}\n\n{notes[:600]}\n\n现在更新？",
                                   parent=self.root):
            return
        exe_url = str(info.get("exe") or "")
        if not exe_url:
            messagebox.showerror("检查更新", "更新清单缺少 exe 地址", parent=self.root)
            return
        try:
            base = "" if manifest_src.lower().startswith(("http://", "https://")) else os.path.dirname(manifest_src)
            src = exe_url
            if not exe_url.lower().startswith(("http://", "https://")) and not os.path.isabs(exe_url):
                src = os.path.join(base, exe_url)
            if src.lower().startswith(("http://", "https://")):
                import urllib.request
                tmp_new = sys.executable + ".new"
                urllib.request.urlretrieve(src, tmp_new)
            else:
                tmp_new = sys.executable + ".new"
                shutil.copyfile(src, tmp_new)
        except Exception as e:
            messagebox.showerror("更新失败", str(e), parent=self.root)
            return
        bat = os.path.join(os.environ.get("TEMP", "."), "ltz_update.bat")
        with open(bat, "w", encoding="gbk") as f:
            f.write("@echo off\r\n")
            f.write("timeout /t 2 /nobreak >nul\r\n")
            f.write(f'move /y "{tmp_new}" "{sys.executable}" >nul\r\n')
            f.write(f'start "" "{sys.executable}"\r\n')
            f.write("del %~f0\r\n")
        os.startfile(bat)
        self.root.destroy()

    def _ver_tuple(self, v):
        try:
            return tuple(int(x) for x in str(v).strip().split("."))
        except Exception:
            return (0,)
