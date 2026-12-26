# -*- coding: utf-8 -*-
"""老虎机音效：Windows MCI 多路播放 WAV（可叠加：滚轮声 + 停轮声 + 中奖音），
失败时退回 winsound 单路播放。音效文件在 sounds/（源码目录或 PyInstaller 解包目录）。"""
import ctypes
import json
import os
import sys
import threading

DUR = {"grab": 0.14, "lever": 0.62, "spin": 1.98, "stop": 0.46, "win": 2.20}
_mci = ctypes.windll.winmm.mciSendStringW


def _sound_dir():
    cands = []
    try:
        from .config import app_base
        cands.append(app_base())
    except Exception:
        pass
    meipass = getattr(sys, "_MEIPASS", "")
    if meipass:
        cands.append(meipass)
    cands.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    for base in cands:
        p = os.path.join(base, "sounds")
        if os.path.isdir(p):
            return p
    return ""


def _state_path():
    try:
        from .config import app_base
        return os.path.join(app_base(), "slot_sound.json")
    except Exception:
        return ""


class SlotSound:
    def __init__(self):
        self.dir = _sound_dir()
        self.seq = 0
        self.aliases = set()
        self.lock = threading.Lock()
        st = self._load_state()
        self.enabled = bool(st.get("enabled", True))

    # ---------- 开关（记忆到 slot_sound.json） ----------
    def _load_state(self):
        try:
            p = _state_path()
            if p and os.path.exists(p):
                d = json.load(open(p, encoding="utf-8"))
                if isinstance(d, dict):
                    return d
        except Exception:
            pass
        return {}

    def save(self):
        try:
            p = _state_path()
            if p:
                json.dump({"enabled": bool(self.enabled)}, open(p, "w", encoding="utf-8"))
        except Exception:
            pass

    def toggle(self):
        self.enabled = not self.enabled
        self.save()
        if not self.enabled:
            self.stop_all()
        return self.enabled

    # ---------- 播放 ----------
    def play(self, name):
        if not self.enabled or not self.dir:
            return
        path = os.path.join(self.dir, name + ".wav")
        if not os.path.exists(path):
            return
        dur = DUR.get(name, 1.0)
        with self.lock:
            self.seq += 1
            alias = "ltzsnd%d" % self.seq
            buf = ctypes.create_unicode_buffer(512)
            err = _mci('open "%s" type waveaudio alias %s' % (path, alias), buf, 511, 0)
            if err == 0:
                self.aliases.add(alias)
                _mci("play %s" % alias, None, 0, 0)
                t = threading.Timer(dur + 0.15, self._close, args=(alias,))
                t.daemon = True
                t.start()
                return
        # 回退 winsound（单路：会打断上一段）
        try:
            import winsound
            winsound.PlaySound(path, winsound.SND_FILENAME | winsound.SND_ASYNC)
        except Exception:
            pass

    def _close(self, alias):
        try:
            _mci("close %s" % alias, None, 0, 0)
        except Exception:
            pass
        with self.lock:
            self.aliases.discard(alias)

    def stop_all(self):
        with self.lock:
            aliases = list(self.aliases)
            self.aliases.clear()
        for a in aliases:
            try:
                _mci("stop %s" % a, None, 0, 0)
                _mci("close %s" % a, None, 0, 0)
            except Exception:
                pass
        try:
            import winsound
            winsound.PlaySound(None, 0)
        except Exception:
            pass
