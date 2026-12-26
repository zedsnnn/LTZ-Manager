# -*- coding: utf-8 -*-
"""Excel 读写与自动保存（reload / reload_rows / saver / watcher / undo 记录）"""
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

class StoreMixin:
    def _file_mtime(self):
        try:
            return os.path.getmtime(self.xlsx)
        except Exception:
            return 0

    def _watch_excel(self):
        while True:
            time.sleep(4)
            if self.dirty:
                continue
            m = self._file_mtime()
            if m and m != self._mtime:
                self._mtime = m
                if m == self._last_save:
                    continue
                try:
                    self.root.after(0, self.reload)
                except Exception:
                    pass

    def _saver(self):
        while True:
            time.sleep(1.8)
            if not self.dirty:
                continue
            pending = list(self.dirty)
            self.dirty.clear()
            try:
                wb = openpyxl.load_workbook(self.xlsx)
                ws = wb["ltx-文库"]
                opt_changed = []
                opt_flag_changed = []
                for item in pending:
                    if item[0] == "opt":
                        opt_changed.append(item[1:])
                        continue
                    if item[0] == "optflag":
                        opt_flag_changed.append(item[1:])
                        continue
                    r, col, val = item
                    ws.cell(row=r, column=col, value=val)
                if opt_flag_changed and "链接选项" in wb.sheetnames:
                    ow = wb["链接选项"]
                    for orow, col, val in opt_flag_changed:
                        ow.cell(row=orow, column=col, value=val)
                if opt_changed and "链接选项" in wb.sheetnames:
                    ow = wb["链接选项"]
                    for code, lab, link in opt_changed:
                        orow = self.opt_row.get(code)
                        if not orow:
                            continue
                        for i in range(5):
                            if str(ow.cell(row=orow, column=2 + i * 2).value) == lab:
                                ow.cell(row=orow, column=3 + i * 2, value=link)
                                break
                tmp = self.xlsx + ".apptmp"
                wb.save(tmp)
                wb.close()
                os.replace(tmp, self.xlsx)
                try:
                    self._last_save = self._file_mtime()
                    self._mtime = self._last_save
                except Exception:
                    pass
                self.root.after(0, lambda: self.status.config(text="已保存到 Excel"))
            except Exception as e:
                self.status.config(text=f"保存失败：{str(e)[:60]}")

    def reload(self):
        try:
            wb = openpyxl.load_workbook(self.xlsx, data_only=True)
        except Exception as e:
            messagebox.showerror("打开失败", f"{e}\n\n请选择 Excel 文件")
            self.choose_file()
            return
        ws = wb["ltx-文库"]
        self.rows = []
        for r in range(2, ws.max_row + 1):
            if not ws.cell(row=r, column=1).value:
                continue
            self.rows.append({
                "r": r,
                "code": str(ws.cell(row=r, column=1).value).strip(),
                "title": str(ws.cell(row=r, column=2).value or ""),
                "actress": str(ws.cell(row=r, column=3).value or ""),
                "genre": str(ws.cell(row=r, column=4).value or ""),
                "down": str(ws.cell(row=r, column=11).value or ""),
                "like": str(ws.cell(row=r, column=12).value or ""),
                "status": str(ws.cell(row=r, column=13).value or ""),
                "rating": ws.cell(row=r, column=16).value,
                "stars": str(ws.cell(row=r, column=19).value or ""),
                "jdb": str(ws.cell(row=r, column=18).value or ""),
                "link": str(ws.cell(row=r, column=6).value or ""),
                "maker": str(ws.cell(row=r, column=20).value or ""),
                "remark": str(ws.cell(row=r, column=17).value or ""),
            })
        self.opt = {}
        self.opt_row = {}
        if "链接选项" in wb.sheetnames:
            ow = wb["链接选项"]
            for r in range(2, ow.max_row + 1):
                code = str(ow.cell(row=r, column=1).value or "").strip().upper()
                if not code:
                    continue
                items = []
                for i in range(5):
                    b = 2 + i * 5
                    lab = ow.cell(row=r, column=b).value
                    ln = ow.cell(row=r, column=b + 1).value
                    if lab and ln:
                        items.append({"label": str(lab), "link": str(ln),
                                      "down": str(ow.cell(row=r, column=b + 2).value or ""),
                                      "like": str(ow.cell(row=r, column=b + 3).value or ""),
                                      "status": str(ow.cell(row=r, column=b + 4).value or ""),
                                      "row": r, "col": b})
                if items:
                    self.opt[code] = items
                    self.opt_row[code] = r
        wb.close()
        # 用镜像抓取数据补显示空缺（不写回 Excel）
        try:
            mmeta = json.load(open(r"D:\AI\mirror_meta.json", encoding="utf-8"))
        except Exception:
            mmeta = {}
        for it in self.rows:
            md = mmeta.get(it["code"].upper()) or {}
            if not it["title"] and md.get("title"):
                it["title"] = md["title"]
            if not it["actress"] and md.get("actors"):
                it["actress"] = " / ".join(md["actors"])
            if not it["genre"] and md.get("genres"):
                it["genre"] = " / ".join(md["genres"])
        self._mtime = self._file_mtime()
        _cover = resolve_cover_dir(self.xlsx)
        globals()["COVER_DIR"] = _cover
        # 同步给其他模块（各自 from .config import * 拿到的是副本）
        for _mn in ("app.ui", "app.draw", "app.slot"):
            _m = sys.modules.get(_mn)
            if _m is not None:
                _m.COVER_DIR = _cover
        self.status.config(text=f"已载入 {len(self.rows)} 条 · 自动跟随 Excel 更新")
        self.reload_rows()

    def reload_rows(self):
        vis = []
        for it in self.rows:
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
            sf = getattr(self, "_slot_filter", None)
            if sf:
                if it.get("status") == "失效":
                    continue
                if getattr(self, "_slot_exclude_dl", False) and it["down"] == "是":
                    continue
                if not self._slot_match(it, sf):
                    continue
            vis.append(it)
        try:
            vis = self._sort_visible(vis)
        except Exception:
            pass
        self.visible_rows = vis
        try:
            self.tree.delete(*self.tree.get_children())
        except Exception:
            pass
        for it in vis:
            try:
                self.tree.insert("", "end", iid=str(it["r"]), values=(
                    it["code"], it["title"][:60], it["actress"][:26], it["down"], it["like"],
                    (it.get("stars") or ("" if it["rating"] in (None, "") else self._stars(it["rating"]))), it["status"]))
            except Exception:
                pass
        try:
            self._after_reload(vis)
        except Exception:
            pass

    def _sort_visible(self, vis):
        mode = getattr(self, "sort_mode", "默认")
        if mode == "日期↓":
            return sorted(vis, key=lambda it: (self._date_of(it) or ""), reverse=True)
        if mode == "评分↓":
            def key(it):
                try:
                    return float(it.get("rating"))
                except Exception:
                    return -1.0
            return sorted(vis, key=key, reverse=True)
        if mode == "番号↑":
            return sorted(vis, key=lambda it: str(it.get("code", "")).upper())
        return vis

    # ---------------- 搜索 / 时间段筛选 ----------------
    _FIELD_ALIASES = {
        "番号": "code", "code": "code", "标题": "title", "title": "title",
        "女优": "actress", "演员": "actress", "女優": "actress", "actress": "actress",
        "分类": "genre", "类别": "genre", "genre": "genre",
        "片商": "maker", "厂商": "maker", "厂牌": "maker", "maker": "maker",
        "日期": "date", "时间": "date", "date": "date", "年": "date", "年份": "date", "year": "date",
        "状态": "status", "status": "status", "评分": "rating", "rating": "rating",
        "备注": "remark", "note": "remark",
    }

    def _date_of(self, it):
        try:
            return str(self.dates.get(str(it.get("code", "")).upper()) or "")
        except Exception:
            return ""

    def _search_tokens(self):
        try:
            raw = str(self.q.get() or "")
        except Exception:
            raw = ""
        for a, b in (("：", ":"), ("　", " "), ("，", " "), (",", " ")):
            raw = raw.replace(a, b)
        return [t for t in raw.split() if t.strip()]

    def _match_token(self, it, tok):
        field, val = "", tok
        if ":" in tok:
            a, b = tok.split(":", 1)
            k = self._FIELD_ALIASES.get(a.strip().lower()) or self._FIELD_ALIASES.get(a.strip())
            if k:
                field, val = k, b.strip()
        if field == "rating":
            m = re.match(r"^(>=|<=|>|<|=)?\s*([0-9.]+)$", val.strip())
            if not m:
                return True
            try:
                rv = float(it.get("rating"))
            except Exception:
                return False
            x = float(m.group(2))
            op = m.group(1) or ">="
            return {">=": rv >= x, "<=": rv <= x, ">": rv > x, "<": rv < x,
                    "=": abs(rv - x) < 1e-6}[op]
        if field == "date":
            nd = re.sub(r"[^0-9]", "", val)
            return (not nd) or (nd in re.sub(r"[^0-9]", "", self._date_of(it)))
        if field:
            texts = {"code": it.get("code", ""), "title": it.get("title", ""),
                     "actress": it.get("actress", ""), "genre": it.get("genre", ""),
                     "maker": it.get("maker", ""), "status": it.get("status", ""),
                     "remark": it.get("remark", "")}
            return self._norm(val) in self._norm(texts.get(field, ""))
        nv = self._norm(val)
        if not nv:
            return True
        combined = " ".join([
            str(it.get("code", "")), str(it.get("title", "")), str(it.get("actress", "")),
            str(it.get("genre", "")), str(it.get("maker", "")), str(it.get("status", "")),
            self._date_of(it), str(it.get("rating") or ""), str(it.get("remark", "")),
        ])
        return nv in self._norm(combined)

    def _pass_query(self, it):
        for tok in self._search_tokens():
            if not self._match_token(it, tok):
                return False
        return True

    @staticmethod
    def _date_bound(s, upper=False):
        d = re.sub(r"[^0-9]", "", str(s or ""))
        if len(d) == 4:
            return f"{d}-12-31" if upper else f"{d}-01-01"
        if len(d) == 6:
            try:
                y, m = int(d[:4]), int(d[4:6])
                if not (1 <= m <= 12):
                    return ""
                if upper:
                    import calendar
                    return f"{y:04d}-{m:02d}-{calendar.monthrange(y, m)[1]:02d}"
                return f"{y:04d}-{m:02d}-01"
            except Exception:
                return ""
        if len(d) == 8:
            return f"{d[:4]}-{d[4:6]}-{d[6:]}"
        return ""

    def _date_range(self):
        lo = hi = ""
        try:
            lo = self._date_bound(self.d_from.get(), False)
        except Exception:
            pass
        try:
            hi = self._date_bound(self.d_to.get(), True)
        except Exception:
            pass
        return lo, hi

    def _pass_date(self, it):
        lo, hi = self._date_range()
        if not lo and not hi:
            return True
        d = self._date_of(it)
        if not d:
            return False
        if lo and d < lo:
            return False
        if hi and d > hi:
            return False
        return True

    def record(self, row, col, old, new, desc):
        self.history.append((row, col, old, new, desc))
        if len(self.history) > 200:
            self.history.pop(0)

    def choose_file(self):
        p = filedialog.askopenfilename(title="选择合并表", filetypes=[("Excel", "*.xlsx")])
        if p:
            self.xlsx = p
            # config.json 写到 exe/源码同目录（不是 _MEIPASS），并保留已有其它配置项
            cfgp = conf_path()
            cfg = {}
            try:
                if os.path.exists(cfgp):
                    cfg = json.load(open(cfgp, encoding="utf-8")) or {}
            except Exception:
                cfg = {}
            cfg["xlsx"] = p
            # cover_dir：优先选中的 Excel 同目录/封面缓存，其次 exe 同目录/封面缓存；都没有则删掉旧值让程序按顺序找
            cd = None
            for cand in (os.path.join(os.path.dirname(p), "封面缓存"),
                         os.path.join(app_base(), "封面缓存")):
                if os.path.isdir(cand):
                    cd = cand
                    break
            if cd:
                cfg["cover_dir"] = cd
            else:
                cfg.pop("cover_dir", None)
            try:
                json.dump(cfg, open(cfgp, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
            except Exception:
                pass
            self.reload()

    @staticmethod
    def _stars(r):
        try:
            v = float(r)
        except Exception:
            return "★" * 0
        full = max(0, min(5, int(round(v))))
        return "★" * full + "☆" * (5 - full)

    @staticmethod
    def _norm(t):
        import re as _re
        return _re.sub(r"[^0-9a-z\u3040-\u30ff\u4e00-\u9fff]", "", str(t).lower())
