# -*- coding: utf-8 -*-
"""随机抽签窗口（每行独立操作、链接版本按钮、发行日期显示）"""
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

class DrawMixin:
    def draw(self, n=5):
        import random
        pool = []
        for it in self.rows:
            if it["down"] == "是":
                continue
            if it["status"] == "失效":
                continue
            if self.filter == "no" and it["down"] == "是":
                continue
            if self.filter == "yes" and it["down"] != "是":
                continue
            if self.filter == "like" and it["like"] != "是":
                continue
            if self.filter == "dead" and it["status"] != "失效":
                continue
            if not self._pass_query(it):
                continue
            if not self._pass_date(it):
                continue
            pool.append(it)
        if not pool:
            self.status.config(text="没有可抽的作品")
            return

        win = tk.Toplevel(self.root)
        win.title("随机抽签")
        try:
            geo = json.load(open(CONF, encoding="utf-8")).get("draw_geo") or "1080x780"
        except Exception:
            geo = "1080x780"
        win.geometry(geo)
        win.minsize(820, 560)
        def _save_geo():
            try:
                cfg = {}
                if os.path.exists(CONF):
                    cfg = json.load(open(CONF, encoding="utf-8"))
                cfg["draw_geo"] = win.geometry()
                json.dump(cfg, open(CONF, "w", encoding="utf-8"), ensure_ascii=False)
            except Exception:
                pass
            win.destroy()
        win.protocol("WM_DELETE_WINDOW", _save_geo)
        self.dlg_parent = win

        def _on_destroy(_e=None):
            try:
                if getattr(self, "dlg_parent", None) is win:
                    self.dlg_parent = None
            except Exception:
                pass
        win.bind("<Destroy>", _on_destroy)
        win.attributes("-topmost", True)
        win.after(800, lambda: win.attributes("-topmost", False))
        win.configure(bg="#F2F3F5")

        top = tk.Frame(win, bg="#F2F3F5")
        top.pack(fill="x", padx=12, pady=8)
        tk.Label(top, text="抽几部：", bg="#F2F3F5", fg="#1F2329",
                 font=("Microsoft YaHei", 10)).pack(side="left")
        cnt = tk.Spinbox(top, from_=1, to=10, width=4, font=("Microsoft YaHei", 10))
        cnt.delete(0, "end")
        cnt.insert(0, str(min(n, len(pool))))
        cnt.pack(side="left", padx=4)
        tk.Label(top, text=f"（可抽范围 {len(pool)} 部）", bg="#F2F3F5", fg="#9AA0A6").pack(side="left")
        tk.Label(top, text="   顺序：时间 → 女优 → 番号", bg="#F2F3F5", fg="#8A6A3A",
                 font=("Microsoft YaHei", 9)).pack(side="left")

        body = tk.Frame(win, bg="#F2F3F5")
        body.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        def _era_of(it):
            return self._era_label(it["code"])

        def _actress_of(it):
            names = [x.strip() for x in str(it.get("actress") or "").split("/")
                     if x.strip() and x.strip() not in ("Censored", "Uncensored", "Western")]
            return names or ["未知女优"]

        def pick_hierarchical(n, src):
            """先抽时间（怀旧/经典/现代/未知），再抽女优，再抽番号。"""
            chosen = []
            rest = list(src)
            for _ in range(n):
                if not rest:
                    break
                eras = {}
                for it in rest:
                    eras.setdefault(_era_of(it), []).append(it)
                era_keys = list(eras.keys())
                era_works = random.choices([eras[k] for k in era_keys],
                                           weights=[len(eras[k]) for k in era_keys])[0]
                acts = {}
                for it in era_works:
                    for a in _actress_of(it):
                        acts.setdefault(a, []).append(it)
                ak_keys = list(acts.keys())
                it = random.choice(random.choices([acts[k] for k in ak_keys],
                                                  weights=[len(acts[k]) for k in ak_keys])[0])
                rest.remove(it)
                chosen.append(it)
            return chosen

        def redraw():
            try:
                k = max(1, min(10, int(cnt.get())))
            except Exception:
                k = 5
            for w in body.winfo_children():
                w.destroy()
            picks = pick_hierarchical(min(k, len(pool)), pool)
            self._draw_refresh = {}
            self._draw_date_labels = {}
            for it in picks:
                code = it["code"].upper()
                outer = tk.Frame(body, bg="#F7F8FA")
                outer.pack(fill="x", pady=3)
                box = tk.Frame(outer, bg="#F7F8FA")
                box.pack(fill="x")
                thumb = tk.Label(box, bg="#EAECEF", text="", width=8, height=5,
                                 cursor="hand2", fg="#9AA0A6")
                thumb.pack(side="left", padx=6, pady=4)
                pth = os.path.join(COVER_DIR, code + ".jpg")
                if os.path.exists(pth):
                    try:
                        from PIL import Image, ImageTk
                        im0 = Image.open(pth).convert("RGB")
                        im0.thumbnail((80, 100))
                        pimg = ImageTk.PhotoImage(im0)
                        thumb.configure(image=pimg)
                        thumb.image = pimg
                    except Exception:
                        thumb.configure(text="封面")
                else:
                    thumb.configure(text="加载中…")
                    threading.Thread(target=self._draw_fetch_cover, args=(code, it, thumb), daemon=True).start()
                thumb.bind("<Button-1>", lambda e, c=code: self.zoom_by_code(c))
                txt = tk.Label(box, text=self._draw_text(it),
                               bg="#F7F8FA", fg="#1F2329", justify="left", anchor="w",
                               font=("Microsoft YaHei", 9), wraplength=520)
                txt.pack(side="left", fill="x", expand=True, padx=8, pady=4)
                self._draw_date_labels[code] = txt
                self.fetch_date(it)
                stv = (it.get("stars") or "").strip() or ("" if it["rating"] in (None, "") else self._stars(it["rating"]))
                txt2 = ""
                if stv:
                    txt2 = stv + (f"\n{float(it['rating']):.2f}分" if it["rating"] not in (None, "") else "")
                tk.Label(box, text=txt2, bg="#F7F8FA", fg="#E6A23C", justify="center",
                         font=("Microsoft YaHei", 9), width=10).pack(side="left", padx=4)

                def _after(fn, t=it):
                    fn()
                    rf = self._draw_refresh.get(t["code"].upper())
                    if rf:
                        rf()
                    try:
                        self.root.update_idletasks()
                    except Exception:
                        pass

                b_down = tk.Button(box, relief="flat", width=10,
                                   command=lambda t=it: _after(lambda: self._set_field(t, "down", "否" if t["down"] == "是" else "是", quiet=True)))
                b_down.pack(side="left", padx=2, pady=4)
                b_like = tk.Button(box, relief="flat", width=3, fg="#fff",
                                   command=lambda t=it: _after(lambda: self._set_field(t, "like", "否" if t["like"] == "是" else "是", quiet=True)))
                b_like.pack(side="left", padx=2)
                tk.Button(box, text="复制番号", bg="#E7F0FE", fg="#2E6BE6", relief="flat", width=8,
                          command=lambda t=it: self._copy_code_for(t)).pack(side="left", padx=2)
                tk.Button(box, text="复制链接", bg="#F0F1F3", fg="#3A3F47", relief="flat",
                          command=lambda t=it: self._copy_for(t)).pack(side="left", padx=2)
                b_dead = tk.Button(box, relief="flat", width=11,
                                   command=lambda t=it: _after(lambda: self._set_field(t, "status", "正常" if t.get("status") == "失效" else "失效", quiet=True)))
                b_dead.pack(side="left", padx=2)

                link_widgets = []
                for o in self.opt.get(code, []):
                    vf = tk.Frame(outer, bg="#F7F8FA")
                    vf.pack(fill="x", padx=(112, 8), pady=1)
                    tk.Button(vf, text=o["label"], bg="#E7F0FE", fg="#2E6BE6", relief="flat",
                              font=("Microsoft YaHei", 9), width=18,
                              command=lambda t=it, oo=o: self._copy_variant(t, oo)
                              ).pack(side="left", padx=(0, 4))
                    bd = tk.Button(vf, relief="flat", font=("Microsoft YaHei", 9), width=9,
                                   command=lambda t=it, oo=o: _after(lambda: self._set_link(t, oo, "down", quiet=True)))
                    bd.pack(side="left", padx=2)
                    bl = tk.Button(vf, relief="flat", font=("Microsoft YaHei", 9), width=7, fg="#fff",
                                   command=lambda t=it, oo=o: _after(lambda: self._set_link(t, oo, "like", quiet=True)))
                    bl.pack(side="left", padx=2)
                    tk.Button(vf, text="更新链接", bg="#F0F1F3", fg="#3A3F47", relief="flat",
                              font=("Microsoft YaHei", 9), width=8,
                              command=lambda t=it, oo=o: (self._update_link_for(t, oo), _after(lambda: None))
                              ).pack(side="left", padx=2)
                    bs = tk.Button(vf, relief="flat", font=("Microsoft YaHei", 9), width=8,
                                   command=lambda t=it, oo=o: _after(lambda: self._set_link(t, oo, "status", quiet=True)))
                    bs.pack(side="left", padx=2)
                    link_widgets.append((o, bd, bl, bs))

                def refresh(t=it, bd_=b_down, bl_=b_like, bdead=b_dead, links=link_widgets):
                    down = t["down"] == "是"
                    bd_.config(text="✓ 已下载" if down else "标记已下载",
                               bg="#2BA471" if down else "#F0F1F3", fg="#1F2329")
                    like = t["like"] == "是"
                    bl_.config(text="♥" if like else "♡", bg="#E35D6A" if like else "#F0F1F3")
                    dead = (t.get("status") or "") == "失效"
                    bdead.config(text="✗ 已失效·点此恢复" if dead else "✗ 标记失效",
                                 bg="#FDECEC" if dead else "#F0F1F3",
                                 fg="#D54941" if dead else "#3A3F47",
                                 width=15 if dead else 11)
                    for o, bd2, bl2, bs2 in links:
                        d2 = o["down"] == "是"
                        bd2.config(text="✓ 已下载" if d2 else "标已下载",
                                   bg="#2BA471" if d2 else "#F0F1F3", fg="#1F2329")
                        l2 = o["like"] == "是"
                        bl2.config(text="♥ 喜欢" if l2 else "♡ 喜欢", bg="#E35D6A" if l2 else "#F0F1F3")
                        s2 = o.get("status") == "失效"
                        bs2.config(text="✗ 已失效" if s2 else "标失效",
                                   bg="#FDECEC" if s2 else "#F0F1F3",
                                   fg="#D54941" if s2 else "#8A9099")

                refresh()
                self._draw_refresh[code] = refresh
        btns = tk.Frame(win, bg="#F2F3F5")
        btns.pack(fill="x", padx=12, pady=(0, 10))
        tk.Button(btns, text="🎲 再抽一次", command=redraw, bg="#FFF4E5", fg="#B26A00",
                  relief="flat", font=("Microsoft YaHei", 10)).pack(side="left", padx=4)
        tk.Button(btns, text="🎰 条件抽签", command=self.slot_machine, bg="#FFE9B8", fg="#8A5A00",
                  relief="flat", font=("Microsoft YaHei", 10)).pack(side="left", padx=4)
        tk.Button(btns, text="关闭", command=win.destroy, bg="#F0F1F3", fg="#3A3F47",
                  relief="flat", font=("Microsoft YaHei", 10)).pack(side="left", padx=4)
        redraw()

    # ---------- 封面加载（本地缓存没有时联网抓，成功后写回缓存） ----------
    def _download_cover_bytes(self, url):
        import urllib.request
        req = urllib.request.Request(url, headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36"})
        proxy = ""
        try:
            proxy = self._proxy() or ""
        except Exception:
            proxy = ""
        tries = ([proxy] if proxy else []) + [""]   # 先代理，失败直连
        for p in tries:
            try:
                if p:
                    opener = urllib.request.build_opener(
                        urllib.request.ProxyHandler({"http": p, "https": p}))
                else:
                    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
                data = opener.open(req, timeout=12).read()
                if data:
                    return data
            except Exception:
                continue
        return None

    def _draw_set_thumb(self, thumb, pth):
        def apply():
            try:
                if not thumb.winfo_exists():
                    return
                if pth and os.path.exists(pth):
                    from PIL import Image, ImageTk
                    im0 = Image.open(pth).convert("RGB")
                    im0.thumbnail((80, 100))
                    pimg = ImageTk.PhotoImage(im0)
                    thumb.configure(image=pimg, text="")
                    thumb.image = pimg
                else:
                    thumb.configure(text="无封面", image="")
            except Exception:
                try:
                    thumb.configure(text="无封面")
                except Exception:
                    pass
        try:
            self.root.after(0, apply)
        except Exception:
            pass

    def _draw_fetch_cover(self, code, it, thumb):
        try:
            code = str(code).upper()
            pth = os.path.join(COVER_DIR, code + ".jpg")
            if os.path.exists(pth) and os.path.getsize(pth) > 5000:
                self._draw_set_thumb(thumb, pth)
                return
            m = re.search(r"/v/([A-Za-z0-9]+)", (it.get("jdb") or ""))
            if not m:
                self._draw_set_thumb(thumb, None)
                return
            vid = m.group(1)
            url = f"https://c0.jdbstatic.com/covers/{vid[:2].lower()}/{vid}.jpg"
            data = self._download_cover_bytes(url)
            if data and len(data) > 5000:
                try:
                    os.makedirs(COVER_DIR, exist_ok=True)
                    open(pth, "wb").write(data)
                except Exception:
                    pass
                self._draw_set_thumb(thumb, pth)
            else:
                self._draw_set_thumb(thumb, None)
        except Exception:
            self._draw_set_thumb(thumb, None)
