# -*- coding: utf-8 -*-
"""LTZ 片库管理 —— 启动入口。"""
import tkinter as tk

from app.app import App


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
