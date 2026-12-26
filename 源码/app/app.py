# -*- coding: utf-8 -*-
"""App 组合各 Mixin：Store/Dates/Actions/UiMain/Draw。"""
from .config import *
from .store import StoreMixin
from .dates import DatesMixin
from .actions import ActionsMixin
from .ui import UiMainMixin
from .draw import DrawMixin
from .slot import SlotMixin


class App(StoreMixin, DatesMixin, ActionsMixin, UiMainMixin, DrawMixin, SlotMixin):
    def __init__(self, root):
        self.root = root
        root.title("LTZ 片库管理")
        root.geometry("1240x800")
        root.configure(bg="#F2F3F5")
        self.xlsx = load_conf()
        self.rows = []
        self.opt = {}          # code -> [(label, link), ...]
        self.opt_row = {}      # code -> sheet row
        self.dirty = set()
        self.history = []   # (row, col, old, new, desc)
        self.filter = "all"
        self.cur = None
        self.dates = {}
        self._date_pending = set()
        self._date_lock = threading.Lock()
        self._draw_refresh = {}
        self._draw_date_labels = {}
        self._last_save = 0
        self.page = 1
        self.page_size = 60
        self.theme = "dark"
        self.view_mode = "poster"
        self.sort_mode = "默认"
        self._poster_cards = []
        self._cover_photo = {}
        self._load_ui_cfg()
        self._build_ui()
        self.reload()
        self._load_dates()
        self._mtime = self._file_mtime()
        threading.Thread(target=self._saver, daemon=True).start()
        threading.Thread(target=self._watch_excel, daemon=True).start()
