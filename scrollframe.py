"""可滚动 Frame 辅助控件。

用法：
    outer, content = make_scrollable(parent)
    outer.pack(fill="both", expand=True)
    ttk.Button(content, ...).pack()      # 控件放进 content
    bind_wheel_to(outer)                 # 建完控件后调一次，启用滚轮
"""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk

# 这些控件有自己的滚轮行为（改数值/翻选项），不能抢它们的滚轮事件
WHEEL_SKIP = (ttk.Spinbox, ttk.Combobox, tk.Spinbox, tk.Listbox, tk.Text, tk.Canvas)


def make_scrollable(parent: tk.Misc, **kw) -> tuple[ttk.Frame, ttk.Frame]:
    """返回 (外层容器, 内容容器)。外层负责占位，控件全放进内容容器。"""
    outer = ttk.Frame(parent, **kw)
    canvas = tk.Canvas(outer, highlightthickness=0, borderwidth=0)
    scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
    content = ttk.Frame(canvas)
    win = canvas.create_window((0, 0), window=content, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)

    def sync_region(_e=None) -> None:
        canvas.configure(scrollregion=canvas.bbox("all"))

    def sync_width(e) -> None:
        canvas.itemconfig(win, width=e.width)

    content.bind("<Configure>", sync_region)
    canvas.bind("<Configure>", sync_width)
    canvas.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    outer._scroll_canvas = canvas  # type: ignore[attr-defined]
    return outer, content


def bind_wheel_to(outer: ttk.Frame) -> None:
    """给容器及其所有子控件绑定滚轮。建完控件后再调用。"""
    canvas = getattr(outer, "_scroll_canvas", None)
    if canvas is None:
        return
    content = canvas.winfo_children()
    if not content:
        return

    def on_wheel(event) -> None:
        canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def walk(w: tk.Misc) -> None:
        if not isinstance(w, WHEEL_SKIP):
            w.bind("<MouseWheel>", on_wheel)
        for child in w.winfo_children():
            walk(child)

    walk(content[0])


def fit_window(win: tk.Misc, min_w: int, max_w: int, min_h: int, max_h: int,
               margin_x: int = 60, margin_y: int = 90) -> None:
    """把窗口尺寸压进屏幕可用范围，避免超出任务栏导致底部被裁。"""
    win.update_idletasks()
    sw = win.winfo_screenwidth()
    sh = win.winfo_screenheight()
    w = max(min_w, min(max_w, sw - margin_x))
    h = max(min_h, min(max_h, sh - margin_y))
    win.geometry(f"{w}x{h}")
    win.minsize(min_w, min_h)
