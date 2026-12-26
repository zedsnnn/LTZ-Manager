# -*- coding: utf-8 -*-
"""操作：确认框、标记已下载/喜欢/失效、评分、撤销、复制链接、更新链接"""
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

class ActionsMixin:
    def confirm(self, desc):
        parent = getattr(self, "dlg_parent", None)
        try:
            if parent is not None and not parent.winfo_exists():
                parent = None
        except Exception:
            parent = None
        return messagebox.askyesno("确认操作", desc + "？", parent=parent or self.root)

    def _set_field(self, it, field, value, quiet=False):
        if not self.confirm(f"{it['code']}  整部作品{'已下载' if field == 'down' else '喜欢'} → {value}"):
            return
        self.record(it["r"], COLS[field], it[field], value,
                    f"{it['code']} {'已下载' if field == 'down' else '喜欢'} → {value}")
        it[field] = value
        self.dirty.add((it["r"], COLS[field], value))
        if not quiet:
            self.reload_rows()
            if self.cur and self.cur["r"] == it["r"]:
                self.on_select()

    def toggle(self, field):
        if not self.cur:
            return
        it = self.cur
        old = it[field]
        new = "否" if it[field] == "是" else "是"
        if not self.confirm(f"{it['code']}  整部作品{'标记为已下载' if field == 'down' else '标记喜欢'}（{new}）"):
            return
        self.record(it["r"], COLS[field], old, new,
                    f"{it['code']} {'已下载' if field == 'down' else '喜欢'} → {new}")
        it[field] = new
        self.dirty.add((it["r"], COLS[field], new))
        self.reload_rows()
        self._select_row(it["r"])
        self.on_select()

    def on_rate(self, _=None):
        if not self.cur:
            return
        v = self.rate.get()
        val = None if v == "" else int(v)
        self.cur["rating"] = val
        self.dirty.add((self.cur["r"], COLS["rating"], val))
        self.reload_rows()
        self._select_row(self.cur["r"])

    def mark_dead(self):
        if not self.cur:
            return
        if not self.confirm(f"{self.cur['code']}  标记为「链接失效」"):
            return
        self.record(self.cur["r"], COLS["status"], self.cur["status"], "失效",
                    f"{self.cur['code']} 标记失效")
        self.cur["status"] = "失效"
        self.dirty.add((self.cur["r"], COLS["status"], "失效"))
        self.reload_rows()
        self._select_row(self.cur["r"])
        self.on_select()

    def mark_ok(self):
        if not self.cur:
            return
        if not self.confirm(f"{self.cur['code']}  恢复正常"):
            return
        self.record(self.cur["r"], COLS["status"], self.cur["status"], "正常",
                    f"{self.cur['code']} 恢复正常")
        self.cur["status"] = "正常"
        self.dirty.add((self.cur["r"], COLS["status"], "正常"))
        self.reload_rows()
        self._select_row(self.cur["r"])
        self.on_select()

    def undo(self):
        while self.history:
            row, col, old, new, desc = self.history.pop()
            self.dirty.add((row, col, old))
            for it in self.rows:
                if it["r"] == row:
                    k = {11: "down", 12: "like", 13: "status"}.get(col)
                    if k:
                        it[k] = old or "否"
                    elif col == 16:
                        it["rating"] = old
                    break
            self.reload_rows()
            self.status.config(text=f"已撤销：{desc}")
            if self.cur:
                self._select_row(self.cur["r"])
                self.on_select()
            return
        self.status.config(text="没有可撤销的操作")

    def _copy_variant(self, it, o):
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(o["link"])
            self.root.update()
        except Exception:
            return
        self.status.config(text=f"{it['code']} 已复制：{o['label']}（可直接在迅雷粘贴）")

    def _set_link(self, it, o, field, quiet=False):
        if field == "status":
            val = "正常" if o.get("status") == "失效" else "失效"
            if not self.confirm(f"{it['code']}  链接【{o['label']}】标记为 {val}"):
                return
            o["status"] = val
            col = o["col"] + 4
            self.dirty.add(("optflag", o["row"], col, val))
            self.status.config(text=f"{it['code']} {o['label']} → {val}")
            return
        val = "否" if o[field] == "是" else "是"
        if not self.confirm(f"{it['code']}  链接【{o['label']}】{'已下载' if field == 'down' else '喜欢'} → {val}"):
            return
        o[field] = val
        col = o["col"] + (2 if field == "down" else 3)
        self.dirty.add(("optflag", o["row"], col, val))
        self.status.config(text=f"{it['code']} {o['label']} {'已下载' if field == 'down' else '喜欢'} → {val}")

    def _copy_for(self, it):
        code = it["code"].upper()
        items = self.opt.get(code, [])
        link = items[0]["link"] if items else ""
        if not link and str(it.get("link") or "").startswith(("ed2k://", "magnet:")):
            link = it["link"]
        if not link:
            self.status.config(text=f"{it['code']} 没有可用链接")
            return
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(link)
            self.root.update()
        except Exception:
            return
        self.status.config(text="已复制：" + link[:70])

    def _copy_code_for(self, it):
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(it["code"])
            self.root.update()
        except Exception:
            return
        self.status.config(text=f"已复制番号：{it['code']}")

    def _update_link_for(self, it, o):
        new = simpledialog.askstring("更新链接", f"{it['code']}  【{o['label']}】\n\n粘贴新的 ed2k / magnet 链接：",
                                     parent=getattr(self, "dlg_parent", None) or self.root)
        if not new:
            return
        new = new.strip()
        if not new.startswith(("ed2k://", "magnet:")):
            messagebox.showerror("错误", "链接必须以 ed2k:// 或 magnet: 开头", parent=self.root)
            return
        o["link"] = new
        self.dirty.add(("optflag", o["row"], o["col"] + 1, new))
        self.status.config(text=f"{it['code']} {o['label']} 链接已更新")

    def copy_code(self):
        if not self.cur:
            messagebox.showinfo("提示", "请先选中一部作品", parent=self.root)
            return
        code = self.cur["code"]
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(code)
            self.root.update()
        except Exception as e:
            self.status.config(text="复制失败：" + str(e)[:40])
            return
        self.status.config(text=f"已复制番号：{code}")

    def copy_link(self):
        if not self.cur:
            messagebox.showinfo("提示", "请先在左侧列表选中一部作品，再点复制链接")
            return
        link = self._current_link()
        if not link:
            self.status.config(text="此作品没有可用链接（F 列无链接数据）")
            return
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(link)
            self.root.update()
        except Exception as e:
            self.status.config(text="复制失败：" + str(e)[:40])
            return
        self.status.config(text="已复制：" + link[:70] + " …（可直接在迅雷粘贴）")
        try:
            self.b_copy.config(text="✓ 已复制", bg="#2BA471", fg="#fff")
            P = self._pal()
            self.root.after(1500, lambda: self.b_copy.config(text="复制链接", bg=P["card2"], fg=P["sub"]))
        except Exception:
            pass

    def update_link(self):
        if not self.cur:
            return
        win = tk.Toplevel(self.root)
        win.title("更新链接")
        win.geometry("620x220")
        tk.Label(win, text="粘贴新的 ed2k / magnet 链接：").pack(anchor="w", padx=10, pady=6)
        ent = tk.Text(win, height=5, width=80)
        ent.pack(padx=10, fill="both", expand=True)
        ent.insert("1.0", self._current_link())
        def save():
            new = ent.get("1.0", "end").strip()
            if not new:
                return
            code = self.cur["code"].upper()
            items = self.opt.setdefault(code, [(self.lab.get() or "原版", new)])
            lab = self.lab.get() or "原版"
            replaced = False
            for i, (l, u) in enumerate(items):
                if l == lab:
                    items[i] = (l, new)
                    replaced = True
            if not replaced:
                items.append((lab, new))
            self.dirty.add(("opt", code, lab, new))
            self.status.config(text="新链接已记录，稍后自动保存")
            win.destroy()
        tk.Button(win, text="保存", command=save, bg="#2E6BE6", fg="#fff").pack(pady=6)

    def _current_link(self):
        if not self.cur:
            return ""
        code = self.cur["code"].upper()
        items = self.opt.get(code, [])
        lab = (self.lab.get() or "").split("  ")[0]
        for o in items:
            if o["label"] == lab:
                return o["link"]
        if items:
            return items[0]["link"]
        v = str(self.cur.get("link") or "").strip()
        if v.startswith(("ed2k://", "magnet:")):
            return v
        return ""
