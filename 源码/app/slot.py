# -*- coding: utf-8 -*-
"""条件抽签（老虎机）：三格条件 + 可拉动的手杆，随机滚动后得出一个番号与封面。
原有「随机抽签」不受影响，本窗口独立。"""
import math
import os
import random
import re
import threading
import time as _time

import tkinter as tk
from tkinter import messagebox

from .config import *
from .sound import SlotSound

SLOT_CATS = ["时间", "片商", "番号"]
CAT_COLORS = ["#FFF3D6", "#E6F4EA", "#E8F0FE"]


class SlotMixin:
    # ---------- 条件取值 ----------
    def _slot_series(self, it):
        code = str(it.get("code") or "")
        m = re.match(r"([A-Za-z0-9]+)-", code)
        return m.group(1).upper() if m else code.upper()

    def _slot_era(self, it):
        d = self.dates.get(str(it.get("code") or "").upper()) or ""
        if len(d) < 4:
            return ""
        try:
            y = int(d[:4])
        except Exception:
            return ""
        if y <= 2020:
            return "怀旧"
        if y <= 2024:
            return "经典"
        return "现代"  # 2025-2026 及以后

    def _slot_rating_band(self, it):
        try:
            r = float(it.get("rating"))
        except Exception:
            return ""
        if r >= 4.5:
            return "4.5+"
        if r >= 4.0:
            return "4.0~4.5"
        if r >= 3.5:
            return "3.5~4.0"
        return "3.5以下"

    def _slot_vals(self, it, cat):
        if cat == "女优":
            return [x.strip() for x in str(it.get("actress") or "").split("/")
                    if x.strip() and x.strip() not in ("Censored", "Uncensored", "Western")]
        if cat == "分类":
            return [x.strip() for x in str(it.get("genre") or "").split("/") if x.strip()]
        if cat == "系列":
            s = self._slot_series(it)
            return [s] if s else []
        if cat == "时间":
            e = self._slot_era(it) or "未知时间"
            return [e]
        if cat == "评分":
            b = self._slot_rating_band(it)
            return [b] if b else []
        if cat == "片商":
            m = str(it.get("maker") or "").strip()
            return [m or "未知片商"]
        if cat == "番号":
            c = str(it.get("code") or "").strip().upper()
            return [c] if c else []
        return []

    def _slot_match(self, it, sel):
        for cat, val in sel:
            if val not in self._slot_vals(it, cat):
                return False
        return True

    def _slot_plan(self, cats, pool, fixed=None):
        """条件抽签：先抽时间 → 再抽厂牌 → 再抽番号（每层按作品数加权，保证每部作品等概率）。
        支持手动固定任意格。返回 (三格值列表[(类别,值)], 该时间+厂牌下命中的作品列表)。"""
        fixed = list(fixed or [None] * len(cats))

        def era_of(it):
            return self._slot_era(it) or "未知时间"

        def maker_of(it):
            return (it.get("maker") or "").strip() or "未知片商"

        cand = list(pool)
        if fixed[0] is not None:
            cand = [it for it in cand if era_of(it) == fixed[0]]
        if len(fixed) > 1 and fixed[1] is not None:
            cand = [it for it in cand if maker_of(it) == fixed[1]]
        if len(fixed) > 2 and fixed[2] is not None:
            cand = [it for it in cand if str(it["code"]).upper() == str(fixed[2]).upper()]
        if not cand:
            return None
        if len(fixed) > 2 and fixed[2] is not None:
            w = cand[0]
        else:
            groups = {}
            for it in cand:
                groups.setdefault(era_of(it), []).append(it)
            ek = list(groups.keys())
            era_works = random.choices([groups[k] for k in ek], weights=[len(groups[k]) for k in ek])[0]
            mg = {}
            for it in era_works:
                mg.setdefault(maker_of(it), []).append(it)
            mk = list(mg.keys())
            w = random.choice(random.choices([mg[k] for k in mk], weights=[len(mg[k]) for k in mk])[0])
        values = [era_of(w), maker_of(w), str(w["code"]).upper()]
        sel = [(cats[i], values[i]) for i in range(len(cats))]
        filt = [("时间", values[0]), ("片商", values[1])]
        matches = [it for it in pool if self._slot_match(it, filt)]
        return sel, matches

    # ---------- 窗口 ----------
    def slot_machine(self):
        # 跟随主界面搜索框（只抽当前搜索出来的作品）；不含失效
        pool_all = []
        for it in self.rows:
            if it.get("status") == "失效":
                continue
            if not self._pass_query(it):
                continue
            if not self._pass_date(it):
                continue
            pool_all.append(it)
        if not pool_all:
            messagebox.showinfo("条件抽签", "片库里没有可抽的作品")
            return

        win = tk.Toplevel(self.root)
        win.title("条件抽签 · 老虎机")
        win.geometry("1080x720")
        win.minsize(1040, 700)
        win.configure(bg="#FFF7E8")
        try:
            win.attributes("-topmost", True)
            win.after(700, lambda: win.attributes("-topmost", False))
        except Exception:
            pass

        # 暂时固定三格：时间 / 女优 / 评分（改这里即可调整）
        cats = ["时间", "片商", "番号"]
        state = {"busy": False, "angle": 0.0, "dragging": False, "drag_off": 0.0, "last": None,
                 "fixed": [None, None, None]}

        MACHINE = "#5A1B1B"
        GOLD = "#F2C14E"
        REEL_BG = "#FFFDF5"
        TEXT = "#2B2320"

        tk.Label(win, text="🎰 条件抽签 · 老虎机", bg="#FFF7E8", fg="#7A3E00",
                 font=("Microsoft YaHei", 16, "bold")).pack(pady=(12, 2))
        _search_txt = f" ｜ 当前搜索：{self.q.get().strip()}" if (hasattr(self, "q") and self.q.get().strip()) else ""
        tk.Label(win, text="点格子可手动选条件（不选=随机）；把右侧红球往下（朝自己）拉到底松手 → 时间 → 厂牌 → 番号 → 跳回主界面" + _search_txt,
                 bg="#FFF7E8", fg="#8A6A3A", font=("Microsoft YaHei", 9)).pack(pady=(0, 6))

        # ---------- 音效开关（记忆在 slot_sound.json） ----------
        snd = SlotSound()
        btn_snd = tk.Button(win, text="🔊 音效" if snd.enabled else "🔇 静音",
                            bg="#FFF7E8", fg="#8A6A3A", relief="flat", cursor="hand2",
                            font=("Microsoft YaHei", 9), bd=0, activebackground="#FFF7E8")
        btn_snd.place(relx=1.0, x=-14, y=10, anchor="ne")

        def toggle_snd():
            on = snd.toggle()
            btn_snd.config(text="🔊 音效" if on else "🔇 静音")

        btn_snd.config(command=toggle_snd)

        # ---------- 机器主体 ----------
        machine = tk.Frame(win, bg=MACHINE, highlightbackground=GOLD, highlightthickness=4)
        machine.pack(fill="x", padx=18, pady=6)
        machine.pack_propagate(False)
        machine.configure(height=330)

        reels_wrap = tk.Frame(machine, bg=MACHINE)
        reels_wrap.pack(side="left", padx=(18, 8), pady=14)

        cat_btns = []
        reel_labels = []
        for i in range(3):
            col = tk.Frame(reels_wrap, bg=MACHINE)
            col.pack(side="left", padx=8)
            b = tk.Label(col, text=cats[i], bg=CAT_COLORS[i], fg=TEXT,
                         font=("Microsoft YaHei", 11, "bold"), width=12)
            b.pack(pady=(0, 8))
            cat_btns.append(b)
            rf = tk.Frame(col, bg=GOLD)
            rf.pack()
            lab = tk.Label(rf, text="?", bg=REEL_BG, fg="#8A8A8A", width=14, height=4,
                           font=("Microsoft YaHei", 15, "bold"), wraplength=220,
                           justify="center", cursor="hand2")
            lab.pack(padx=6, pady=6)
            lab.bind("<Button-1>", lambda e, i=i: choose_value(i))
            reel_labels.append(lab)

        # ---------- 手杆（Canvas；拟真：把手朝自己/往下拉，带透视放大） ----------
        lever = tk.Canvas(machine, width=120, height=300, bg=MACHINE, highlightthickness=0)
        lever.pack(side="right", padx=(4, 18), pady=8)
        PIVOT = (60, 244)          # 转轴（靠下）
        REST_Y = 86                # 松手时红球中心 y
        FULL_Y = 262               # 拉到底时红球中心 y（朝自己/向下）

        def handle_pos(angle=0.0):
            p = max(0.0, min(1.0, angle / 90.0))
            hx = PIVOT[0]
            hy = REST_Y + (FULL_Y - REST_Y) * p
            sc = 1.0 + 0.36 * p
            return hx, hy, sc

        def draw_lever(angle=0.0):
            lever.delete("all")
            px, py = PIVOT
            p = max(0.0, min(1.0, angle / 90.0))
            hx, hy, sc = handle_pos(angle)
            # 面板滑轨 + 刻度
            lever.create_line(px, 34, px, 286, width=10, fill="#3B0F0F")
            lever.create_line(px, 34, px, 286, width=4, fill="#7A2626")
            for yy in range(46, 280, 26):
                lever.create_line(px - 7, yy, px + 7, yy, width=2, fill="#8C3A3A")
            lever.create_text(px, 18, text="↓ 朝自己拉", fill="#E9C46A",
                              font=("Microsoft YaHei", 8))
            # 球的投影（拉得越低越靠前，影子越大）
            sh_r = 16 * sc
            lever.create_oval(hx - sh_r, hy + 20 * sc, hx + sh_r, hy + 34 * sc,
                              fill="#2A0909", outline="")
            # 金属杆（透视上逐渐缩短）
            lever.create_line(px, py, hx, hy, width=12, fill="#3E4249", capstyle="round")
            lever.create_line(px, py, hx, hy, width=8, fill="#C5CCD5", capstyle="round")
            lever.create_line(px, py, hx, hy, width=3, fill="#F4F6F8", capstyle="round")
            # 根部弹簧（拟真细节）
            for k in range(5):
                y0 = py - 46 + k * 7
                lever.create_oval(px - 9, y0, px + 9, y0 + 7, outline="#8A929C", width=2)
            # 转轴底座（盖在杆根上）
            lever.create_oval(px - 23, py - 12, px + 23, py + 28, fill="#6E747C",
                              outline="#2F3338", width=2)
            lever.create_rectangle(px - 16, py - 3, px + 16, py + 24, fill="#9AA0A8",
                                   outline="#3E4249")
            lever.create_oval(px - 12, py + 4, px - 5, py + 11, fill="#5B6168", outline="")
            lever.create_oval(px + 5, py + 4, px + 12, py + 11, fill="#5B6168", outline="")
            # 红球把手（越拉越大 = 越拉越近）
            r = 21 * sc
            lever.create_oval(hx - r, hy - r, hx + r, hy + r, fill="#C9342C",
                              outline="#6E1712", width=3)
            lever.create_oval(hx - r * 0.72, hy - r * 0.80, hx + r * 0.34, hy + r * 0.28,
                              fill="#E2453C", outline="")
            lever.create_oval(hx - r * 0.52, hy - r * 0.60, hx - r * 0.02, hy - r * 0.12,
                              fill="#FFB3AE", outline="")
            lever.create_oval(hx - r * 0.40, hy - r * 0.50, hx - r * 0.18, hy - r * 0.28,
                              fill="#FFF1EF", outline="")
            if state["dragging"] and p > 0.03:
                lever.create_oval(hx - r - 4, hy - r - 4, hx + r + 4, hy + r + 4,
                                  outline="#FFD86B", width=2)

        def set_cat(i):
            if state["busy"]:
                return
            start = SLOT_CATS.index(cats[i]) + 1
            for k in range(len(SLOT_CATS)):
                cand = SLOT_CATS[(start + k) % len(SLOT_CATS)]
                if cand not in [cats[j] for j in range(3) if j != i]:
                    cats[i] = cand
                    break
            cat_btns[i].config(text=f"{cats[i]} ▾")
            state["fixed"][i] = None
            reel_labels[i].config(text="?", fg="#8A8A8A")
            for j in range(3):
                cat_btns[j].config(bg=CAT_COLORS[j])

        # ---------- 结果区 ----------
        result = tk.Frame(win, bg="#FFFFFF", highlightbackground="#EAD9B5", highlightthickness=1)
        result.pack(fill="both", expand=True, padx=18, pady=(4, 4))
        cover_lab = tk.Label(result, text="封面", bg="#F3F0E8", fg="#9A8F7A", width=17, height=11)
        cover_lab.pack(side="left", padx=12, pady=10)
        info = tk.Frame(result, bg="#FFFFFF")
        info.pack(side="left", fill="both", expand=True, padx=(4, 8), pady=10)
        lab_code = tk.Label(info, text="拉动手杆开始", bg="#FFFFFF", fg="#7A3E00",
                            font=("Microsoft YaHei", 14, "bold"), anchor="w", justify="left")
        lab_code.pack(fill="x")
        lab_title = tk.Label(info, text="", bg="#FFFFFF", fg=TEXT, font=("Microsoft YaHei", 10),
                             anchor="w", justify="left", wraplength=520)
        lab_title.pack(fill="x", pady=(4, 2))
        lab_meta = tk.Label(info, text="", bg="#FFFFFF", fg="#6B6257", font=("Microsoft YaHei", 9),
                            anchor="w", justify="left", wraplength=520)
        lab_meta.pack(fill="x")
        lab_link = tk.Label(info, text="", bg="#FFFFFF", fg="#2E6BE6", font=("Microsoft YaHei", 9),
                            anchor="w", justify="left", wraplength=520)
        lab_link.pack(fill="x", pady=(2, 6))
        btn_row = tk.Frame(info, bg="#FFFFFF")
        btn_row.pack(fill="x")
        b_copy_code = tk.Button(btn_row, text="复制番号", bg="#E7F0FE", fg="#2E6BE6", relief="flat",
                                font=("Microsoft YaHei", 9), state="disabled")
        b_copy_code.pack(side="left", padx=(0, 6))
        b_copy_link = tk.Button(btn_row, text="复制链接", bg="#F0F1F3", fg="#3A3F47", relief="flat",
                                font=("Microsoft YaHei", 9), state="disabled")
        b_copy_link.pack(side="left", padx=6)
        b_again = tk.Button(btn_row, text="🔁 换一个结果（同条件）", bg="#FFF4E5", fg="#B26A00",
                            relief="flat", font=("Microsoft YaHei", 9), state="disabled")
        b_again.pack(side="left", padx=6)

        # ---------- 底部 ----------
        bottom = tk.Frame(win, bg="#FFF7E8")
        bottom.pack(fill="x", padx=18, pady=(0, 10))
        exclude_var = tk.BooleanVar(value=True)
        tk.Checkbutton(bottom, text="排除已下载", variable=exclude_var, bg="#FFF7E8",
                       activebackground="#FFF7E8", font=("Microsoft YaHei", 9)).pack(side="left")
        status_lab = tk.Label(bottom, text="拉动手杆开始抽签", bg="#FFF7E8", fg="#8A6A3A",
                              font=("Microsoft YaHei", 9))
        status_lab.pack(side="left", padx=10, fill="x", expand=True, anchor="w")
        tk.Button(bottom, text="关闭", command=win.destroy, bg="#F0F1F3", fg="#3A3F47", relief="flat",
                  font=("Microsoft YaHei", 10)).pack(side="right", padx=4)

        def current_pool():
            return [it for it in pool_all if not (exclude_var.get() and it.get("down") == "是")]

        # ---------- 点击格子：手动选条件 ----------
        def choose_value(i):
            if state["busy"]:
                return
            pool = current_pool()
            cnt = {}
            for it in pool:
                for v in self._slot_vals(it, cats[i]):
                    cnt[v] = cnt.get(v, 0) + 1
            if not cnt:
                status_lab.config(text=f"「{cats[i]}」当前范围没有可选条件（换个类别或取消排除已下载）")
                return
            vals_sorted = sorted(cnt.items(), key=lambda kv: (-kv[1], kv[0]))
            pop = tk.Toplevel(win)
            pop.title(f"选择「{cats[i]}」条件")
            pop.geometry("330x470")
            pop.configure(bg="#FFF7E8")
            try:
                pop.transient(win)
                pop.grab_set()
            except Exception:
                pass
            tk.Label(pop, text=f"选一个「{cats[i]}」条件（也可搜索）", bg="#FFF7E8", fg="#7A3E00",
                     font=("Microsoft YaHei", 10, "bold")).pack(pady=(8, 2))
            ent = tk.Entry(pop, font=("Microsoft YaHei", 10))
            ent.pack(fill="x", padx=10, pady=(2, 6))
            lb = tk.Listbox(pop, font=("Microsoft YaHei", 10), activestyle="none",
                            selectbackground="#FFE9B8", selectforeground="#2B2320")
            lb.pack(fill="both", expand=True, padx=10, pady=(0, 6))
            shown_vals = ["__random__"]

            def fill(kw=""):
                nonlocal shown_vals
                kw = kw.strip().lower()
                lb.delete(0, "end")
                lb.insert("end", "🎲 随机（不固定）")
                shown_vals = ["__random__"]
                for v, c in vals_sorted:
                    if not kw or kw in str(v).lower():
                        lb.insert("end", f"{v}   ({c})")
                        shown_vals.append(v)
                if not kw:
                    fixed = state["fixed"][i]
                    if fixed in shown_vals:
                        idx = shown_vals.index(fixed)
                        lb.selection_set(idx)
                        lb.see(idx)

            def pick(_e=None):
                s = lb.curselection()
                if not s:
                    return
                val = shown_vals[s[0]]
                if val == "__random__":
                    state["fixed"][i] = None
                    reel_labels[i].config(text="?", fg="#8A8A8A")
                    status_lab.config(text=f"「{cats[i]}」= 随机")
                else:
                    state["fixed"][i] = val
                    reel_labels[i].config(text=str(val), fg="#B26A00")
                    status_lab.config(text=f"已固定「{cats[i]}」= {val}（再点格子可改回随机）")
                pop.destroy()

            btns = tk.Frame(pop, bg="#FFF7E8")
            btns.pack(fill="x", padx=10, pady=(0, 8))
            tk.Button(btns, text="确定", command=pick, bg="#FFE9B8", fg="#7A3E00", relief="flat",
                      font=("Microsoft YaHei", 10)).pack(side="left", padx=4)
            tk.Button(btns, text="随机", command=lambda: (lb.selection_clear(0, "end"), lb.selection_set(0), pick()),
                      bg="#F0F1F3", fg="#3A3F47", relief="flat",
                      font=("Microsoft YaHei", 10)).pack(side="left", padx=4)
            tk.Button(btns, text="取消", command=pop.destroy, bg="#F0F1F3", fg="#3A3F47", relief="flat",
                      font=("Microsoft YaHei", 10)).pack(side="right", padx=4)
            ent.bind("<KeyRelease>", lambda e: fill(ent.get()))
            lb.bind("<Double-Button-1>", pick)
            lb.bind("<Return>", pick)
            pop.bind("<Escape>", lambda e: pop.destroy())
            fill()
            ent.focus_set()

        # ---------- 封面 ----------
        def reload_cover(code):
            try:
                pth = os.path.join(COVER_DIR, str(code).upper() + ".jpg")
                if not os.path.exists(pth):
                    cover_lab.config(image="", text="无封面")
                    return
                from PIL import Image, ImageTk
                im = Image.open(pth).convert("RGB")
                im.thumbnail((150, 210))
                pimg = ImageTk.PhotoImage(im)
                cover_lab.config(image=pimg, text="")
                cover_lab.image = pimg
            except Exception:
                cover_lab.config(image="", text="无封面")

        def fetch_cover(it):
            try:
                code = str(it["code"]).upper()
                pth = os.path.join(COVER_DIR, code + ".jpg")
                if os.path.exists(pth):
                    win.after(0, lambda: reload_cover(code))
                    return
                m = re.search(r"/v/([A-Za-z0-9]+)", it.get("jdb") or "")
                if not m:
                    win.after(0, lambda: reload_cover(code))
                    return
                import urllib.request
                vid = m.group(1)
                url = f"https://c0.jdbstatic.com/covers/{vid[:2].lower()}/{vid}.jpg"
                proxy = self._proxy()
                req = urllib.request.Request(url, headers={
                    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36"})
                data = None
                for p in ([proxy] if proxy else []) + [""]:
                    try:
                        if p:
                            opener = urllib.request.build_opener(urllib.request.ProxyHandler({"http": p, "https": p}))
                        else:
                            opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
                        data = opener.open(req, timeout=15).read()
                        if data:
                            break
                    except Exception:
                        continue
                if not data:
                    win.after(0, lambda: reload_cover(code))
                    return
                if len(data) > 5000:
                    os.makedirs(COVER_DIR, exist_ok=True)
                    open(pth, "wb").write(data)
                win.after(0, lambda: reload_cover(code))
            except Exception:
                try:
                    win.after(0, lambda: reload_cover(str(it["code"]).upper()))
                except Exception:
                    pass

        def show_result(it):
            code = it["code"]
            lab_code.config(text=f"{code}   📅 {self.dates.get(code.upper()) or '—'}")
            lab_title.config(text=it.get("title") or "")
            meta = []
            if it.get("actress"):
                meta.append("女优：" + it["actress"][:40])
            if it.get("genre"):
                meta.append("分类：" + it["genre"][:60])
            r = it.get("rating")
            stars = it.get("stars") or (self._stars(r) if r not in (None, "") else "")
            meta.append("评分：" + (f"{stars} {float(r):.2f}分" if r not in (None, "") else "—"))
            lab_meta.config(text="\n".join(meta))
            lab_link.config(text="链接：" + str(it.get("link") or "—"))
            pth = os.path.join(COVER_DIR, str(code).upper() + ".jpg")
            if os.path.exists(pth):
                reload_cover(code)
            else:
                cover_lab.config(image="", text="封面加载中…")
                threading.Thread(target=fetch_cover, args=(it,), daemon=True).start()
            b_copy_code.config(state="normal")
            b_copy_link.config(state="normal")
            last = state["last"]
            b_again.config(state="normal" if last and len(last[1]) > 1 else "disabled")

        def _jump_to_main(sel, matches, pick):
            state["busy"] = False
            try:
                if not win.winfo_exists():
                    return
                win.destroy()
            except Exception:
                return
            self._slot_show_in_main(sel, matches, pick, exclude_var.get())

        def finish(sel, matches, pick, reveal=False):
            """reveal=True：先停 2.2 秒展示抽签结果（番号+条件），再跳回主界面。"""
            state["last"] = (sel, matches, pick)
            cond = " ｜ ".join(f"{c}={v}" for c, v in sel)
            if not reveal:
                state["busy"] = False
                status_lab.config(text="条件：" + cond + f"   命中 {len(matches)} 部")
                snd.play("win")
                _jump_to_main(sel, matches, pick)
                return
            state["busy"] = True   # 停留期间禁止再拉杆
            code = str(pick.get("code") or "").upper()
            status_lab.config(
                text=f"🎉 抽中 {code}   {cond}   命中 {len(matches)} 部   （2 秒后跳回主界面…）")
            snd.play("win")
            win.after(2200, lambda: _jump_to_main(sel, matches, pick))

        def do_spin():
            if state["busy"]:
                return
            pool = current_pool()
            if not pool:
                status_lab.config(text="没有可抽的作品（都被排除了）")
                return
            random_idx = [i for i in range(3) if state["fixed"][i] is None]
            vals = {}
            for i in random_idx:
                c = cats[i]
                seen = {}
                for it in pool:
                    for v in self._slot_vals(it, c):
                        seen[v] = seen.get(v, 0) + 1
                vals[i] = list(seen.keys())
                if not vals[i]:
                    status_lab.config(text=f"「{c}」在这个范围里没有可选条件，换一个类别")
                    return
            plan = self._slot_plan(cats, pool, state["fixed"])
            if not plan:
                messagebox.showinfo("条件抽签", "当前条件下没有匹配的作品（固定的条件太严了？换个条件或取消排除已下载再试）", parent=win)
                return
            sel, matches = plan
            # 第三个格子是番号 → 抽中的作品就是该番号对应的作品
            target_code = str(sel[2][1]).upper() if len(sel) > 2 else ""
            pick = next((it for it in matches if str(it["code"]).upper() == target_code), None)
            if pick is None:
                pick = random.choice(matches)
            state["busy"] = True
            b_copy_code.config(state="disabled")
            b_copy_link.config(state="disabled")
            b_again.config(state="disabled")
            status_lab.config(text="滚动中…")
            snd.play("spin")
            if not random_idx:
                win.after(250, lambda: finish(sel, matches, pick, reveal=True))
                return
            stop_times = [0.75, 1.20, 1.65]
            start = _time.time()
            done = [0]

            def reel_tick(i, stop_at, seq):
                if _time.time() - start >= stop_at:
                    reel_labels[i].config(text=str(sel[i][1]), fg="#B26A00")
                    snd.play("stop")
                    done[0] += 1
                    if done[0] == len(random_idx):
                        finish(sel, matches, pick, reveal=True)
                    return
                v = random.choice(seq)
                reel_labels[i].config(text=str(v), fg="#4A4A4A")
                win.after(55, lambda: reel_tick(i, stop_at, seq))

            for pos, i in enumerate(random_idx):
                seq = vals[i]
                reel_labels[i].config(text="?", fg="#8A8A8A")
                win.after(0, lambda i=i, sa=stop_times[pos], seq=seq: reel_tick(i, sa, seq))

        # ---------- 手杆交互 ----------
        def on_press(e):
            if state["busy"]:
                return
            hx, hy, sc = handle_pos(state["angle"])
            r = 21 * sc
            near_ball = (e.x - hx) ** 2 + (e.y - hy) ** 2 <= (r + 16) ** 2
            near_arm = abs(e.x - PIVOT[0]) < 30 and (REST_Y - 40) <= e.y <= (FULL_Y + 30)
            if near_ball or near_arm:
                state["dragging"] = True
                state["drag_off"] = e.y - hy   # 抓住哪里就从哪里开始，不跳变
                snd.play("grab")
                draw_lever(state["angle"])

        def on_drag(e):
            if not state["dragging"] or state["busy"]:
                return
            # 朝自己（屏幕下方）拉：按垂直距离映射 0→100%
            cur_y = e.y - state["drag_off"]
            pull = max(0.0, min(1.0, (cur_y - REST_Y) / (FULL_Y - REST_Y)))
            a = pull * 90.0
            state["angle"] = a
            draw_lever(a)

        def spring_back():
            a = state["angle"]
            if a <= 0.5:
                state["angle"] = 0.0
                draw_lever(0.0)
                return
            a = max(0.0, a - 18)
            state["angle"] = a
            draw_lever(a)
            win.after(16, spring_back)

        def on_release(_e):
            if not state["dragging"]:
                return
            state["dragging"] = False
            pulled = state["angle"]
            spring_back()
            if pulled >= 30:
                snd.play("lever")
                do_spin()
            else:
                status_lab.config(text="把红色把手往下（朝自己）拉到底再松手 😉")

        lever.bind("<Button-1>", on_press)
        lever.bind("<B1-Motion>", on_drag)
        lever.bind("<ButtonRelease-1>", on_release)

        def do_copy_code():
            if state["last"]:
                self._copy_code_for(state["last"][2])

        def do_copy_link():
            if state["last"]:
                self._copy_for(state["last"][2])

        def do_again():
            if state["busy"] or not state["last"]:
                return
            sel, matches, cur = state["last"]
            others = [x for x in matches if x["r"] != cur["r"]]
            if not others:
                return
            finish(sel, matches, random.choice(others))

        b_copy_code.config(command=do_copy_code)
        b_copy_link.config(command=do_copy_link)
        b_again.config(command=do_again)

        draw_lever(0.0)

    def _slot_show_in_main(self, sel, matches, pick, exclude_dl=True):
        """把老虎机条件应用到主界面筛选，并选中抽中的作品。"""
        filt = [(c, v) for c, v in sel if c != "番号"]
        self._slot_filter = filt
        self._slot_exclude_dl = bool(exclude_dl)
        self.filter = "all"
        try:
            self._paint_nav()
        except Exception:
            pass
        try:
            self.q.delete(0, "end")
        except Exception:
            pass
        for _w in (getattr(self, "d_from", None), getattr(self, "d_to", None)):
            try:
                _w.delete(0, "end")
            except Exception:
                pass
        try:
            self.page = 1
            self._last_poster_key = None
        except Exception:
            pass
        self.reload_rows()
        try:
            self.slot_label.config(
                text="🎰 条件：" + " ｜ ".join(f"{c}={v}" for c, v in filt) +
                     f"   命中 {len(matches)} 部" + ("（已排除已下载）" if exclude_dl else ""))
            self.slot_bar.pack(fill="x", padx=16, pady=(0, 4), before=self.body)
        except Exception:
            pass
        iid = str(pick["r"])
        try:
            self._select_row(pick["r"])
            self.tree.see(iid)
        except Exception:
            pass
        try:
            self.on_select()
        except Exception:
            pass
        try:
            self.root.deiconify()
            self.root.lift()
            self.root.focus_force()
        except Exception:
            pass

    def clear_slot_filter(self):
        self._slot_filter = None
        self._slot_exclude_dl = False
        try:
            self.slot_bar.pack_forget()
        except Exception:
            pass
        self.reload_rows()
