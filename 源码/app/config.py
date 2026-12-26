"""LTZ 桌面管理小程序（Tkinter）：点选修改 Excel 的 已下载/喜欢/评分/失效，管理 ed2k 链接。"""

import json
import shutil
import zipfile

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

APP_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

CONF = os.path.join(APP_DIR, "config.json")

DEFAULT_XLSX = r"D:\XUNLEIXIAZAI\LAOWANG\LTZ\LTX3160+LTZ_合并.xlsx"

APP_VERSION = "1.6.0"

UPDATE_MANIFEST_DEFAULT = "https://cdn.jsdelivr.net/gh/zedsnnn/LTZ-Manager@main/update.json"

COVER_DIR = r"D:\XUNLEIXIAZAI\LAOWANG\LTZ\封面缓存"

def resolve_cover_dir(xlsx_path):
    try:
        _cfgp = conf_path()
        if os.path.exists(_cfgp):
            cd = json.load(open(_cfgp, encoding="utf-8")).get("cover_dir")
            if cd:
                return cd
    except Exception:
        pass
    try:
        base = os.path.dirname(xlsx_path)
        cand = os.path.join(base, "封面缓存")
        if os.path.isdir(cand):
            return cand
    except Exception:
        pass
    try:
        cand2 = os.path.join(app_base(), "封面缓存")
        if os.path.isdir(cand2):
            return cand2
    except Exception:
        pass
    # 文件夹没有：尝试从 exe 同目录 / Excel 同目录的 zip 里找「封面缓存/」并自动解压出来
    for _base in (os.path.dirname(os.path.abspath(xlsx_path)), app_base()):
        try:
            _zc = _extract_cover_zip(_base)
            if _zc:
                return _zc
        except Exception:
            pass
    return COVER_DIR


def _find_cover_zip(base):
    try:
        cands = []
        for fn in os.listdir(base):
            if not fn.lower().endswith(".zip"):
                continue
            zp = os.path.join(base, fn)
            try:
                with zipfile.ZipFile(zp) as z:
                    if any(n.startswith("封面缓存/") and n.lower().endswith(".jpg") for n in z.namelist()):
                        cands.append(zp)
            except Exception:
                pass
        if not cands:
            return ""
        cands.sort(key=lambda q: (0 if "封面" in os.path.basename(q) else 1, os.path.getsize(q)))
        return cands[0]
    except Exception:
        return ""


def _extract_cover_zip(base):
    zp = _find_cover_zip(base)
    if not zp:
        return ""
    dst = os.path.join(base, "封面缓存")
    try:
        os.makedirs(dst, exist_ok=True)
        n = 0
        with zipfile.ZipFile(zp) as z:
            for name in z.namelist():
                if not name.startswith("封面缓存/") or not name.lower().endswith(".jpg"):
                    continue
                fn = os.path.basename(name)
                if not fn:
                    continue
                out = os.path.join(dst, fn)
                if not os.path.exists(out):
                    with z.open(name) as src, open(out, "wb") as w:
                        shutil.copyfileobj(src, w)
                    n += 1
        if n or any(f.lower().endswith(".jpg") for f in os.listdir(dst)):
            return dst
    except Exception:
        pass
    return ""

COLS = {"code": 1, "title": 2, "actress": 3, "genre": 4, "down": 11, "like": 12,
        "status": 13, "rating": 16, "jdb": 18, "link": 6}

def app_base():
    import sys
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return APP_DIR

def conf_path():
    """config.json 固定放在 exe（或源码）同目录，不写进 _MEIPASS。"""
    return os.path.join(app_base(), "config.json")

def load_app_cfg():
    """读取 config.json（xlsx/cover_dir/proxy/update_manifest/theme/view_mode/sort_mode 等）。"""
    try:
        p = conf_path()
        if os.path.exists(p):
            return json.load(open(p, encoding="utf-8")) or {}
    except Exception:
        pass
    return {}

def save_app_cfg(upd):
    """合并写入 config.json（保留其它配置项）；写失败不抛异常。"""
    try:
        p = conf_path()
        cfg = load_app_cfg()
        cfg.update(upd or {})
        json.dump(cfg, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False

def load_conf():
    base = app_base()
    conf = conf_path()
    if os.path.exists(conf):
        try:
            p = json.load(open(conf, encoding="utf-8")).get("xlsx")
            if p and os.path.exists(p):
                return p
        except Exception:
            pass
    for local in (os.path.join(base, "数据", "LTX3160+LTZ_合并.xlsx"),
                  os.path.join(base, "LTX3160+LTZ_合并.xlsx")):
        if os.path.exists(local):
            return local
    return DEFAULT_XLSX
