# -*- coding: utf-8 -*-
"""发行日期缓存与抓取（javdb_dates.json / 按需抓取 javdb 详情页）"""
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

class DatesMixin:
    def _dates_path(self):
        try:
            return os.path.join(os.path.dirname(self.xlsx), "javdb_dates.json")
        except Exception:
            return os.path.join(app_base(), "javdb_dates.json")

    def _load_dates(self):
        try:
            self.dates = json.load(open(self._dates_path(), encoding="utf-8"))
        except Exception:
            self.dates = {}

    def _save_dates(self):
        try:
            p = self._dates_path()
            tmp = p + ".tmp"
            json.dump(self.dates, open(tmp, "w", encoding="utf-8"), ensure_ascii=False)
            os.replace(tmp, p)
        except Exception:
            pass

    def _proxy(self):
        try:
            cfgp = os.path.join(app_base(), "config.json")
            if os.path.exists(cfgp):
                cfg = json.load(open(cfgp, encoding="utf-8"))
                if "proxy" in cfg:
                    return cfg.get("proxy") or ""
        except Exception:
            pass
        return "http://127.0.0.1:7897"

    def _info_text(self, it):
        d = self.dates.get(it["code"].upper()) or "—"
        lines = [f"{it['code']}   📅 {d}", it['title'][:120], it['actress']]
        if it.get("maker"):
            lines.append("片商：" + str(it["maker"]))
        lines.append(it['genre'][:80])
        return "\n".join(lines)

    def _era_label(self, code):
        """按发行年份给时间段：怀旧 ≤2020 / 经典 2021-2024 / 现代 2025+；无日期=未知时间。"""
        d = self.dates.get(str(code or "").upper()) or ""
        if len(d) < 4:
            return "未知时间"
        try:
            y = int(d[:4])
        except Exception:
            return "未知时间"
        if y <= 2020:
            return "怀旧"
        if y <= 2024:
            return "经典"
        return "现代"

    def _draw_text(self, it):
        """随机抽签行的显示文本：时间 + 女优 + 番号/标题。"""
        code = it["code"]
        d = self.dates.get(code.upper()) or "…"
        era = self._era_label(code)
        act = str(it.get("actress") or "").strip() or "未知女优"
        return (f"{code}  📅 {d}  {it['title'][:70]}\n"
                f"{era} ｜ {act[:40]}")

    def fetch_date(self, it):
        code = it["code"].upper()
        if self.dates.get(code):
            return
        jdb = (it.get("jdb") or "").strip()
        if not jdb.startswith("http"):
            return
        with self._date_lock:
            if code in self._date_pending:
                return
            self._date_pending.add(code)

        def work():
            date = ""
            try:
                import urllib.request
                proxy = self._proxy()
                attempts = [proxy, ""] if proxy else [""]
                for px in attempts:
                    try:
                        handlers = []
                        if px:
                            handlers.append(urllib.request.ProxyHandler({"http": px, "https": px}))
                        opener = urllib.request.build_opener(*handlers)
                        req = urllib.request.Request(jdb, headers={
                            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36"})
                        html = opener.open(req, timeout=15).read().decode("utf-8", "replace")
                    except Exception:
                        continue
                    m = re.search(r"<strong>[^<]*(?:Released Date|日期|發行日期)[^<]*</strong>\s*(?:&nbsp;)?\s*<span[^>]*>([^<]+)", html)
                    if not m:
                        m = re.search(r"(\d{4}-\d{2}-\d{2})", html)
                    if m:
                        date = html_unescape(m.group(1).strip())
                        break
            except Exception:
                pass
            with self._date_lock:
                self._date_pending.discard(code)
            if date:
                self.dates[code] = date
                self._save_dates()
                try:
                    self.root.after(0, lambda c=code: self._apply_date(c))
                except Exception:
                    pass

        threading.Thread(target=work, daemon=True).start()

    def _apply_date(self, code):
        codeU = code.upper()
        if self.cur and self.cur["code"].upper() == codeU:
            try:
                self.info.config(text=self._info_text(self.cur))
            except Exception:
                pass
        lab = self._draw_date_labels.get(codeU)
        if lab is not None:
            it = next((x for x in self.rows if x["code"].upper() == codeU), None)
            if it:
                try:
                    lab.config(text=self._draw_text(it))
                except Exception:
                    pass
