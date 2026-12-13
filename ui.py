"""tkinter 中文界面。事件驱动，打印逻辑全在 printer_worker 里。"""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageTk

from copy import deepcopy
from collections import Counter
import json
import os
from tkinter import simpledialog
import re
import config
from excel_reader import ExcelReadError, read_issues, sheet_names
from label_render import render_label, render_test_page
from printer_worker import (
    CHOICE_ABORT, CHOICE_RETRY, CHOICE_SKIP, CHOICE_CONFIRMED, CHOICE_PENDING, PrintWorker,
)
from template import get_default_key, load_all
from template_editor import TemplateEditor

T_MANAGE_TPL = "管理模板"

WINDOW_TITLE = "CRA 监查问题打印工具   V2.0"
PREVIEW_W, PREVIEW_H = 470, 280   # 预览区像素（高度压到 280，减少整页总高）

# 中文按钮文案集中放一处，方便统一改
T_SELECT = "选择 Excel 文件"
T_RESCAN = "扫描 / 换机"
T_DISCONNECT = "断开"
T_TEST_PAGE = "打印测试页"
T_FEED = "走纸"
T_START = "开始打印"
T_CANCEL = "取消打印"
T_BROWSE = "选择…"
T_RETRY = "重试"
T_SKIP = "跳过"
T_ABORT = "中止"
T_OPEN = "打开"

STATUS_DISCONNECTED = "未连接"
STATUS_SCANNING = "扫描中…"
STATUS_RESOLVING = "正在连接…"
STATUS_CONNECTED = "已连接"
STATUS_PRINTING = "打印中…"
STATUS_DONE = "就绪"


class CRAApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(WINDOW_TITLE)
        # 真实尺寸在 _fit_to_screen() 里按屏幕高度算，这里先给个保守值
        self.geometry("640x700")

        self._issues: list = []
        self._busy = False
        self._last_rows = {}
        self._batch = []
        self._excel_path: str = ""
        self._templates: list = []
        self._preview_imgtk: ImageTk.PhotoImage | None = None
        # 参数初值直接用 config 默认值；点「开始打印」时由 _apply_settings 同步到 worker
        settings_dir = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "TD01-GCP"
        self._device_settings = settings_dir / "device.json"
        try:
            address = json.loads(self._device_settings.read_text(encoding="utf-8"))["address"]
        except (OSError, ValueError, KeyError, TypeError):
            address = ""
        self._worker = PrintWorker(mac=address if isinstance(address, str) else "")

        self._history = {}
        self._all_rows = []
        self._build_ui()
        self._reload_templates()
        self._fit_to_screen()
        self.after(120, self._poll_events)

    def _fit_to_screen(self) -> None:
        """窗口与预览区按屏幕可用高度自适应，尽量让整页不出现滚动条。"""
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w = min(sw - 40, max(1080, self._content.winfo_reqwidth() + 500))
        h = min(790, sh - 85)
        self.geometry(f"{w}x{h}")
        self.minsize(min(w, 920), min(h, 520))

    # ---------- 模板 ----------
    def _reload_templates(self) -> None:
        """重新读取磁盘上的模板列表，并把下拉框定位到当前默认模板。"""
        warnings = []
        self._templates = load_all(warnings)
        if warnings:
            self._var_log.set("\n".join(warnings))
        self._cmb_tpl["values"] = [t.name for t in self._templates]
        dk = get_default_key()
        idx = next((i for i, t in enumerate(self._templates) if t.key == dk), 0)
        self._cmb_tpl.current(idx)

    def _current_template(self):
        i = self._cmb_tpl.current()
        if 0 <= i < len(self._templates):
            return self._templates[i]
        return None

    def _on_template_change(self, _e=None) -> None:
        if self._issues:
            self._set_selection(self._issues)

    def _on_manage_templates(self) -> None:
        if self._busy:
            return
        sample = None
        dlg = TemplateEditor(self, sample_issue=sample,
                             on_changed=self._reload_templates)
        self.wait_window(dlg)
        self._reload_templates()
        self._on_template_change()

    # ---------- 界面 ----------
    def _build_ui(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass
        style.configure("Title.TLabel", font=("Microsoft YaHei", 14, "bold"))
        style.configure("TLabel", font=("Microsoft YaHei", 10))
        style.configure("TButton", font=("Microsoft YaHei", 10))

        # 整个界面放进可滚动容器：窗口再小也不会裁掉底部按钮
        footer = ttk.Frame(self, padding=(12, 6))
        footer.pack(side="bottom", fill="x")
        preview = ttk.Frame(self, padding=10)
        preview.pack(side="right", fill="y")
        outer = ttk.Frame(self)
        outer.pack(fill="both", expand=True)
        self._scroll_canvas = tk.Canvas(outer, highlightthickness=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical",
                                  command=self._scroll_canvas.yview)
        self._content = ttk.Frame(self._scroll_canvas)
        inner = self._scroll_canvas.create_window((0, 0), window=self._content,
                                                  anchor="nw")
        self._scroll_canvas.configure(yscrollcommand=scrollbar.set)

        def _sync_scrollregion(_e=None):
            self._scroll_canvas.configure(
                scrollregion=self._scroll_canvas.bbox("all"))

        def _sync_width(e):
            self._scroll_canvas.itemconfig(inner, width=max(e.width, self._content.winfo_reqwidth()))

        self._content.bind("<Configure>", _sync_scrollregion)
        self._scroll_canvas.bind("<Configure>", _sync_width)
        horizontal = ttk.Scrollbar(outer, orient="horizontal", command=self._scroll_canvas.xview)
        self._scroll_canvas.configure(xscrollcommand=horizontal.set)
        horizontal.pack(side="bottom", fill="x")
        self._scroll_canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        pad = {"padx": 8, "pady": 4}

        # 标题
        ttk.Label(self._content, text=WINDOW_TITLE, style="Title.TLabel").pack(
            anchor="w", **pad,
        )
        ttk.Separator(self._content, orient="horizontal").pack(fill="x", padx=8)

        # Excel 选择
        excel_frame = ttk.Frame(self._content)
        excel_frame.pack(fill="x", **pad)

        self._var_excel = tk.StringVar(value="（未选择）")
        ttk.Label(self._content, textvariable=self._var_excel, wraplength=420, foreground="#185FA5").pack(anchor="w", padx=12)
        ttk.Button(excel_frame, text=T_SELECT, command=self._on_select_excel).pack(side="right")
        ttk.Button(excel_frame, text="核对／选择／补打", command=self._select_rows).pack(side="right")
        ttk.Button(excel_frame, text="清空", command=self._clear_task).pack(side="left")

        self._var_count = tk.StringVar(value="已读取：0 条问题")
        ttk.Label(self._content, textvariable=self._var_count, foreground="#5F5E5A").pack(
            anchor="w", padx=12,
        )

        # 模板选择
        tpl_frame = ttk.Frame(self._content)
        tpl_frame.pack(fill="x", padx=12, pady=(6, 0))
        ttk.Label(tpl_frame, text="打印模板：").pack(side="left")
        self._var_tpl = tk.StringVar()
        self._cmb_tpl = ttk.Combobox(tpl_frame, state="readonly", width=28,
                                     textvariable=self._var_tpl)
        self._cmb_tpl.pack(side="left")
        self._cmb_tpl.bind("<<ComboboxSelected>>", self._on_template_change)
        ttk.Button(tpl_frame, text=T_MANAGE_TPL,
                   command=self._on_manage_templates).pack(side="right")

        # 预览
        preview_bar = ttk.Frame(preview)
        preview_bar.pack(fill="x", padx=12, pady=(8, 0))
        self._preview_position = tk.StringVar(value="无待打印标签")
        ttk.Label(preview_bar, textvariable=self._preview_position).pack(side="left")
        ttk.Button(preview_bar, text="上一张", command=lambda: self._step_preview(-1)).pack(side="right")
        ttk.Button(preview_bar, text="下一张", command=lambda: self._step_preview(1)).pack(side="right")
        self._canvas = tk.Canvas(
            preview, width=400, height=PREVIEW_H,
            background="white", highlightthickness=1, highlightbackground="#B4B2A9",
        )
        self._canvas.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(preview, command=self._canvas.yview)
        scroll.pack(side="right", fill="y")
        self._canvas.config(yscrollcommand=scroll.set, background="#e7edf3")
        self._canvas.bind("<MouseWheel>", lambda e: self._canvas.yview_scroll(-int(e.delta / 120), "units"))
        nav = ttk.Frame(preview)
        nav.pack(side="top", fill="x", before=self._canvas, pady=6)
        ttk.Button(nav, text="跳转", command=self._jump).pack(side="left")
        ttk.Button(nav, text="最长标签", command=self._longest).pack(side="left")

        # 打印机状态 + 控制
        printer_frame = ttk.Frame(self._content)
        printer_frame.pack(fill="x", padx=12, pady=6)
        ttk.Label(printer_frame, text="打印机：").pack(side="left")
        self._device_name = tk.StringVar(value="PD01 · " + (self._worker.mac[-5:] or "请选择"))
        ttk.Label(printer_frame, textvariable=self._device_name).pack(side="left")
        ttk.Label(printer_frame, text="　状态：").pack(side="left")
        self._var_status = tk.StringVar(value=STATUS_DISCONNECTED)
        self._lbl_status = ttk.Label(printer_frame, textvariable=self._var_status, foreground="#A32D2D")
        self._lbl_status.pack(side="left")
        self._btn_scan = ttk.Button(printer_frame, text=T_RESCAN, command=self._on_scan)
        self._btn_scan.pack(side="right")
        self._btn_disconnect = ttk.Button(printer_frame, text=T_DISCONNECT, command=self._on_disconnect, state="disabled")
        self._btn_disconnect.pack(side="right", padx=(0, 6))

        # 设置
        setting_frame = ttk.LabelFrame(self._content, text="打印设置")
        setting_frame.pack(fill="x", padx=12, pady=4)
        ttk.Label(setting_frame, text="浓度（1~5）：").grid(row=0, column=0, padx=4, pady=4, sticky="w")
        self._var_density = tk.IntVar(value=config.DENSITY)
        ttk.Spinbox(setting_frame, from_=1, to=5, width=4, textvariable=self._var_density,
                    command=self._apply_settings).grid(row=0, column=1, padx=4)
        ttk.Label(setting_frame, text="每张间隔（秒）：").grid(row=0, column=2, padx=4, sticky="w")
        self._var_gap = tk.DoubleVar(value=config.GAP_SEC)
        ttk.Spinbox(setting_frame, from_=0.0, to=10.0, increment=0.5, width=5,
                    textvariable=self._var_gap,
                    command=self._apply_settings).grid(row=0, column=3, padx=4)
        ttk.Label(setting_frame, text="撕纸间隔(mm)：").grid(row=0, column=4, padx=4, sticky="w")
        self._var_gap_mm = tk.DoubleVar(value=config.TEAR_GAP_MM)
        ttk.Spinbox(setting_frame, from_=0.0, to=20.0, increment=0.5, width=5,
                    textvariable=self._var_gap_mm,
                    command=self._apply_settings).grid(row=0, column=5, padx=4)

        self._var_gap_info = tk.StringVar(value="")
        ttk.Label(setting_frame, textvariable=self._var_gap_info,
                  foreground="#5F5E5A").grid(row=1, column=0, columnspan=6, sticky="w", padx=4)

        action_frame = ttk.Frame(setting_frame)
        action_frame.grid(row=2, column=0, columnspan=6, sticky="w", padx=4, pady=(2, 4))
        self._btn_test = ttk.Button(action_frame, text=T_TEST_PAGE, command=self._on_test_page)
        self._btn_test.pack(side="left", padx=(0, 6))
        ttk.Label(action_frame, text="走纸：").pack(side="left")
        self._var_manual_feed = tk.IntVar(value=1)
        ttk.Spinbox(action_frame, from_=1, to=20, width=4, textvariable=self._var_manual_feed).pack(side="left", padx=4)
        self._btn_feed = ttk.Button(action_frame, text=T_FEED, command=self._on_manual_feed)
        self._btn_feed.pack(side="left")

        # 进度
        ttk.Separator(self._content, orient="horizontal").pack(fill="x", padx=8, pady=(8, 0))
        progress_frame = ttk.Frame(footer)
        progress_frame.pack(fill="x", padx=12, pady=6)
        self._var_progress = tk.StringVar(value="打印进度：0 / 0")
        ttk.Label(progress_frame, textvariable=self._var_progress).pack(side="left")
        self._var_current = tk.StringVar(value="")
        ttk.Label(progress_frame, textvariable=self._var_current, foreground="#5F5E5A").pack(side="right")

        self._progress = ttk.Progressbar(footer, orient="horizontal", mode="determinate")
        self._progress.pack(fill="x", padx=12, pady=(0, 6))

        # 主按钮
        action_row = ttk.Frame(footer)
        action_row.pack(fill="x", padx=12, pady=8)
        self._btn_start = ttk.Button(action_row, text=T_START, command=self._on_start, state="disabled")
        self._btn_start.pack(side="left", padx=(0, 8))
        self._btn_cancel = ttk.Button(action_row, text=T_CANCEL, command=self._on_cancel, state="disabled")
        self._btn_cancel.pack(side="left")

        # 状态行（最底部）
        self._refresh_gap_info()
        self._var_log = tk.StringVar(value="提示：先点「扫描/连接」缓存打印机，再选 Excel 开始打印。")
        self._lbl_log = ttk.Label(self._content, textvariable=self._var_log,
                                  foreground="#5F5E5A", wraplength=620, justify="left")
        self._lbl_log.pack(anchor="w", padx=12, pady=(4, 12))
        # 窗口宽度变化时，状态提示的换行宽度跟着变，避免文字被截断
        self._content.bind("<Configure>", self._sync_wraplength, add="+")

        # 滚轮滚动整个界面（Spinbox/Combobox 有自己的滚轮行为，跳过避免冲突）
        self._bind_mousewheel(self._content)
        self._locked = []
        def collect(container):
            for child in container.winfo_children():
                if isinstance(child, (ttk.Spinbox, ttk.Combobox, ttk.Button)) and child not in (
                    self._btn_disconnect, self._btn_scan, self._btn_feed, self._btn_test):
                    self._locked.append(child)
                collect(child)
        collect(self._content)
        for variable in (self._var_gap, self._var_gap_mm):
            variable.trace_add("write", self._schedule_estimate)

    def _schedule_estimate(self, *_):
        if getattr(self, "_pending_estimate", None):
            self.after_cancel(self._pending_estimate)
        self._pending_estimate = self.after(250, self._refresh_estimate)

    def _refresh_estimate(self):
        self._pending_estimate = None
        if self._issues and not self._busy:
            self._estimate()

    def _jump(self):
        if self._issues:
            n = simpledialog.askinteger("标签预览", "输入待打印序号", minvalue=1, maxvalue=len(self._issues), parent=self)
            if n:
                self._step_preview(n - 1 - self._preview_offset)

    def _longest(self):
        if self._issues and self._heights:
            self._step_preview(self._heights.index(max(self._heights)) - self._preview_offset)


    def _sync_wraplength(self, _e=None) -> None:
        w = self._content.winfo_width()
        if w > 50:
            self._lbl_log.config(wraplength=max(300, w - 34))

    def _on_mousewheel(self, event) -> None:
        self._scroll_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _bind_mousewheel(self, widget: tk.Misc) -> None:
        skip = (ttk.Spinbox, ttk.Combobox, tk.Spinbox, tk.Listbox, tk.Text)
        if not isinstance(widget, skip):
            widget.bind("<MouseWheel>", self._on_mousewheel)
        for child in widget.winfo_children():
            self._bind_mousewheel(child)

    # ---------- 动作 ----------
    def _clear_task(self):
        if self._busy:
            return
        self._issues = []
        self._all_rows = []
        self._history.clear()
        self._worker._issues = []
        self._worker._exited = None
        self._batch_result = {}
        self._heights = []
        self._batch = []
        self._last_rows = {}
        self._excel_path = ""
        self._var_excel.set("")
        self._var_count.set("待打印 0 条")
        self._var_log.set("")
        self._btn_start.config(state="disabled")
        self._update_progress(0, 0, "")
        self._step_preview(0)

    def _on_select_excel(self):
        if self._busy:
            return
        path = filedialog.askopenfilename(filetypes=[("Excel 工作簿", "*.xlsx")])
        if not path:
            return
        if self._last_rows and not messagebox.askyesno("切换文件", "切换将清空本次打印结果，继续？"):
            return
        self._clear_task()
        try:
            sheets = sheet_names(path)
            if not sheets:
                raise ExcelReadError("没有可见工作表")
            sheet = sheets[0]
            if len(sheets) > 1:
                number = simpledialog.askinteger("选择工作表", "\n".join(
                    f"{i} {name}" for i, name in enumerate(sheets, 1)),
                    minvalue=1, maxvalue=len(sheets), parent=self)
                if not number:
                    return
                sheet = sheets[number - 1]
            try:
                rows, notes = read_issues(path, sheet, include_hidden=True)
            except ExcelReadError as exc:
                if "指定表头行" not in str(exc):
                    raise
                header = simpledialog.askinteger("指定表头", str(exc), minvalue=1, parent=self)
                if not header:
                    return
                rows, notes = read_issues(path, sheet, include_hidden=True, header_row=header)
        except ExcelReadError as exc:
            messagebox.showerror("Excel 读取失败", str(exc))
            return
        self._excel_path = path
        self._all_rows = rows
        self._var_excel.set(f"{Path(path).name} / {sheet}")
        self._var_log.set("\n".join(notes) + "\n请在 Excel 中保存筛选结果后重新导入。")
        self._set_selection([row for row in rows if not row.hidden])

    def _set_selection(self, rows):
        self._issues = rows
        self._var_count.set(f"待打印 {len(rows)} 条")
        self._btn_start.config(state="normal" if rows else "disabled")
        self._preview_offset = 0
        self._step_preview(0)
        self._heights = []
        if rows:
            self._estimate()

    def _estimate(self):
        rows = self._issues
        if rows:
            try:
                template = self._current_template()
                if not self._heights:
                    self._heights = [render_label(row, include_gap=False, tmpl=template)[0].height for row in rows]
                heights = sum(self._heights)
                gap = max(0, float(self._var_gap_mm.get()))
                paper = (heights * 25.4 / 200 + len(rows) * (6.1 + gap + 6.1 * config.TEAR_FEED_COUNT)) / 1000
                duration = len(rows) * (max(0, float(self._var_gap.get())) + 0.7)
                self._var_count.set(f"待打印 {len(rows)} 张 · 约 {paper:.2f} m · 约 {duration:.0f} 秒")
            except (ValueError, tk.TclError) as exc:
                self._var_count.set(f"请核对参数或模板：{exc}")

    def _step_preview(self, step):
        if not self._issues:
            self._preview_position.set("无待打印标签")
            self._render_preview(None)
            return
        i = min(len(self._issues) - 1, max(0, getattr(self, "_preview_offset", 0) + step))
        self._preview_offset = i
        self._preview_position.set(f"{i + 1}/{len(self._issues)} · Excel 第 {self._issues[i].source_row} 行")
        self._render_preview(self._issues[i])

    def _select_rows(self):
        rows = getattr(self, "_all_rows", [])
        if self._busy or not rows:
            return
        dialog = tk.Toplevel(self)
        dialog.title("选择待打印行")
        dialog.transient(self)
        dialog.grab_set()
        frame = ttk.Frame(dialog)
        frame.pack(fill="both", expand=True)
        bar = ttk.Scrollbar(frame)
        bar.pack(side="right", fill="y")
        listing = tk.Listbox(frame, width=72, height=16, selectmode="extended",
                             exportselection=False, yscrollcommand=bar.set)
        listing.pack(fill="both", expand=True)
        bar.configure(command=listing.yview)
        selected = {row.source_row for row in self._issues}
        for i, row in enumerate(rows):
            state = " → ".join(self._history.get(row.source_row, [])) or self._last_rows.get(row.source_row, "")
            listing.insert("end", f"Excel {row.source_row} 行  {row.seq}  "
                           f"{'隐藏  ' if row.hidden else ''}{state}  {row.desc[:35]}")
            if row.source_row in selected:
                listing.selection_set(i)
        if self._history:
            listing.selection_clear(0, "end")

        def select_visible():
            listing.selection_clear(0, "end")
            for i, row in enumerate(rows):
                if not row.hidden:
                    listing.selection_set(i)

        def apply():
            chosen = [rows[i] for i in listing.curselection()]
            hidden = sum(row.hidden for row in chosen)
            if hidden and not messagebox.askyesno("隐藏行", f"本次包含 {hidden} 条隐藏行，继续？", parent=dialog):
                return
            dialog.destroy()
            self._set_selection(chosen)

        buttons = ttk.Frame(dialog)
        buttons.pack(fill="x")
        for title, action in (
            ("选可见行", select_visible), ("选全部", lambda: listing.selection_set(0, "end")),
            ("清空选择", lambda: listing.selection_clear(0, "end")), ("应用", apply),
        ):
            ttk.Button(buttons, text=title, command=action).pack(side="left")
        listing.bind("<<ListboxSelect>>", lambda _e: self._render_preview(rows[listing.curselection()[-1]])
                     if listing.curselection() else None)
        dialog.protocol("WM_DELETE_WINDOW", lambda: (dialog.destroy(), self._set_selection(self._issues)))

    def _render_preview(self, issue) -> None:
        self._canvas.delete("all")
        self._preview_imgtk = None
        if issue is None:
            self._canvas.create_text(
                PREVIEW_W // 2, PREVIEW_H // 2, text="（无预览）",
                fill="#888780", font=("Microsoft YaHei", 11),
            )
            return
        try:
            img, _ = render_label(issue, include_gap=False, tmpl=self._current_template())
        except ValueError as exc:
            self._canvas.create_text(200, 60, text=str(exc), width=360)
            return
        self._preview_imgtk = ImageTk.PhotoImage(img)
        self._canvas.create_image(8, 16, anchor="nw", image=self._preview_imgtk)
        self._canvas.configure(scrollregion=(0, 0, 400, img.height + 32))
        self._canvas.yview_moveto(0)

    def _apply_settings(self) -> None:
        if not (0 <= self._var_gap.get() <= 10 and 0 <= self._var_gap_mm.get() <= 20
                and 1 <= self._var_density.get() <= 5):
            raise ValueError("请核对浓度 1–5、间隔 0–10 秒、留白 0–20 mm")
        self._worker.gap_sec = float(self._var_gap.get())
        self._worker.tear_feed_count = config.TEAR_FEED_COUNT
        self._worker.density = int(self._var_density.get())
        # 撕纸留白画进位图，改 config 即生效（render_label 直接读模块变量）
        config.TEAR_GAP_MM = max(0.0, float(self._var_gap_mm.get()))
        self._refresh_gap_info()

    def _refresh_gap_info(self) -> None:
        total = config.tear_gap_total_mm()
        self._var_gap_info.set(
            f"两张标签之间总空白约 {total:.1f}mm（其中 6.1mm 是打印机自带的，无法关闭）"
        )

    def _on_scan(self) -> None:
        self._set_status(STATUS_SCANNING)
        # 实测完整扫描约 19 秒（Classic + BLE 两段），必须提前告知，否则像卡死
        self._var_log.set("正在扫描蓝牙，约需 20 秒，请稍候…")
        self._set_busy(True)
        self._worker.scan_async()

    def _on_disconnect(self) -> None:
        self._worker.cancel()
        self._var_log.set("正在取消…")

    def _on_test_page(self) -> None:
        try:
            self._apply_settings()
        except (ValueError, tk.TclError) as exc:
            messagebox.showerror("打印设置", str(exc))
            return
        self._set_status(STATUS_PRINTING)
        self._var_log.set("正在打印测试页…")
        self._set_busy(True)
        self._worker.print_test_page_async()

    def _on_manual_feed(self) -> None:
        try:
            n = int(self._var_manual_feed.get())
            if not 1 <= n <= 20:
                raise ValueError("走纸次数应在 1–20 次之间")
            self._apply_settings()
        except (ValueError, tk.TclError) as exc:
            messagebox.showerror("打印设置", str(exc))
            return
        self._set_status(STATUS_PRINTING)
        self._var_log.set(f"正在走纸 {n} 次…")
        self._set_busy(True)
        self._worker.feed_only_async(n)

    def _on_start(self) -> None:
        if not self._issues:
            messagebox.showinfo("提示", "请先选择 Excel 文件")
            return
        if self._busy:
            return
        if not self._worker.mac:
            messagebox.showinfo("选择打印机", "请先扫描并选择目标 PD01")
            return
        if any(row.source_row in self._last_rows for row in self._issues):
            if not messagebox.askyesno("重复打印核对", "部分选中行已尝试打印。请核对纸张，仍要继续？"):
                return
        try:
            self._apply_settings()
            if self._worker.gap_sec < 0 or not 1 <= self._worker.density <= 5:
                raise ValueError("间隔须为非负，浓度范围为 1–5")
            self._worker.template = deepcopy(self._current_template())
            if not any("{desc}" in r.text for r in self._worker.template.rows):
                raise ValueError("当前模板缺少问题描述，请添加 {desc}")
            flagged = []
            for row in self._issues:
                render_label(row, tmpl=self._worker.template)
                if any(re.search(r"(?<![0-9])(?:1[3-9][0-9]{9}|[0-9]{17}[0-9Xx])(?![0-9])", str(value))
                       for value in vars(row).values()):
                    flagged.append(str(row.source_row))
            if flagged and not messagebox.askyesno("隐私核对", "以下 Excel 行疑似含手机号或身份证号，请核对："
                    + "、".join(flagged) + "\n确认继续打印？", default="no"):
                return
        except Exception as exc:
            messagebox.showerror("打印前检查失败", str(exc))
            return
        self._batch = list(self._issues)
        self._batch_result = dict.fromkeys((row.source_row for row in self._batch), "未执行")
        self._set_status(STATUS_RESOLVING)
        self._var_log.set("正在查找 PD01…")
        self._set_busy(True)
        self._btn_cancel.config(state="normal")
        self._update_progress(0, len(self._issues), "")
        self._worker.start(self._issues)

    def _on_cancel(self) -> None:
        if messagebox.askyesno("取消打印", "确定中止当前打印？已打印完成的会保留。"):
            self._var_log.set("正在中止…")
            self._worker.cancel()
            self._btn_cancel.config(state="disabled")

    # ---------- 状态机 ----------
    def _set_busy(self, busy: bool) -> None:
        """蓝牙操作期间锁住所有触发按钮，避免两个 asyncio loop 并发操作同一台打印机。"""
        self._busy = busy
        for control in self._locked:
            control.state(["disabled" if busy else "!disabled"])
        state = "disabled" if busy else "normal"
        self._btn_scan.config(state=state)
        self._btn_test.config(state=state)
        self._btn_feed.config(state=state)
        self._btn_start.config(
            state="disabled" if busy else ("normal" if self._issues else "disabled")
        )
        self._btn_disconnect.config(state="normal" if busy else "disabled")
        if not busy:
            self._btn_cancel.config(state="disabled")
    def _set_status(self, text: str) -> None:
        self._var_status.set(text)
        color = "#5F5E5A"
        if text in (STATUS_CONNECTED, STATUS_DONE):
            color = "#0F6E56"
        elif text == STATUS_PRINTING or text == STATUS_RESOLVING or text == STATUS_SCANNING:
            color = "#185FA5"
        elif text == STATUS_DISCONNECTED:
            color = "#A32D2D"
        self._lbl_status.config(foreground=color)

    def _update_progress(self, done: int, total: int, current: str) -> None:
        self._progress["maximum"] = max(1, total)
        self._progress["value"] = done
        self._var_progress.set(f"打印进度：{done} / {total}")
        self._var_current.set(f"当前：{current}" if current else "")

    def _poll_events(self) -> None:
        try:
            for ev in self._worker.drain_events():
                self._handle_event(ev)
        finally:
            self.after(120, self._poll_events)

    def _handle_event(self, ev: dict) -> None:
        kind = ev.get("kind")
        if kind == "started":
            self._set_status(STATUS_PRINTING)
            self._var_log.set(f"开始打印 {ev['total']} 条…")
        elif kind == "resolving_printer":
            self._set_status(STATUS_RESOLVING)
            # 首次解析要全量扫描约 15 秒，之后走缓存是秒开
            self._var_log.set(f"首次查找 {ev['mac']}，需扫描约 15 秒，请稍候…")
        elif kind == "printer_found":
            self._var_log.set(f"已发现：{ev['name']}")
        elif kind == "connecting":
            self._var_log.set("正在连接…")
        elif kind == "connected":
            self._set_status(STATUS_CONNECTED)
            self._var_log.set(f"已连接（{ev['elapsed']}s）")
        elif kind == "connect_failed":
            self._set_status(STATUS_DISCONNECTED)

            self._var_log.set(f"连接失败：{ev.get('err','')}")
        elif kind == "item_started":
            self._var_log.set(f"正在打印 {ev['sig']}（{ev['index']}/{ev['total']}）…")
        elif kind == "item_result":
            self._last_rows[ev["row"]] = ev["result"]
            self._batch_result[ev["row"]] = ev["result"]
        elif kind == "item_done":
            self._update_progress(ev['index'], ev['total'], ev['sig'])
        elif kind == "needs_decision":
            self._on_failure(ev['sig'], ev['err'])
        elif kind == "disconnected":
            self._set_status(STATUS_DISCONNECTED)
            self._btn_disconnect.config(state="disabled")
        elif kind == "disconnect_error":
            self._var_log.set(f"断开异常：{ev['err']}")
        elif kind == "done":
            self._on_done(ev)
        elif kind == "fatal":
            self._set_status(STATUS_DISCONNECTED)
            self._set_busy(False)
            messagebox.showerror("异常", ev.get("err", "未知错误"))
            self._var_log.set(f"异常：{ev.get('err','')}")
        elif kind == "test_page_done":
            self._set_busy(False)
            if ev.get("ok"):
                self._set_status(STATUS_DONE)
                hint = "（已用缓存，未重扫）" if ev.get("cached") else ""
                self._var_log.set(f"测试页已打印完成{hint}，请看打印机出纸")
            else:
                self._set_status(STATUS_DISCONNECTED)
                messagebox.showerror("测试页失败", ev.get("err", ""))
                self._var_log.set(f"测试页失败：{ev.get('err','')}")
        elif kind == "feed_done":
            self._set_busy(False)
            if ev.get("ok"):
                self._set_status(STATUS_DONE)
                self._var_log.set(f"已走纸 {ev.get('count', 0)} 次（每次约 6.1mm）")
            else:
                self._set_status(STATUS_DISCONNECTED)
                self._var_log.set(f"走纸失败：{ev.get('err','')}")
        elif kind == "scan_started":
            self._var_log.set("正在扫描蓝牙，约需 20 秒，请稍候…")
        elif kind == "scan_done":
            self._set_busy(False)
            if ev.get("ok"):
                devs = ev.get("devices", [])
                if not devs:
                    self._set_status(STATUS_DISCONNECTED)
                    # PD01 空闲几分钟会自动休眠，休眠后扫描/解析都找不到它
                    self._var_log.set(
                        "未发现 PD01。请依次检查：\n"
                        "  1) 按一下 PD01 电源键唤醒（它空闲几分钟会自动休眠）\n"
                        "  2) Windows 蓝牙是否开启\n"
                        "  3) PD01 是否已与本机完成配对\n"
                        "仍失败请重启 PD01 后重试。完整扫描本身就需约 20 秒，属正常。"
                    )
                else:
                    self._set_status("已发现")
                    devices = [(n, a) for n, a, profile in devs if a and profile == config.MODEL_KEY]
                    if not devices:
                        self._var_log.set("未发现支持的 PD01")
                        return
                    choice = simpledialog.askinteger("选择 PD01",
                        "\n".join(f"{i} {n} ···{a[-5:]}" for i, (n, a) in enumerate(devices, 1)),
                        minvalue=1, maxvalue=len(devices), parent=self)
                    if choice is None:
                        return
                    name, address = devices[choice - 1]
                    if self._worker.mac != address:
                        self._worker._forget_device()
                    self._worker.mac = address
                    self._device_name.set("PD01 · " + address[-5:])
                    self._set_status("已选定")
                    self._var_log.set(f"已选定 {name} ···{address[-5:]}，打印时连接")
                    try:
                        self._device_settings.parent.mkdir(parents=True, exist_ok=True)
                        self._device_settings.write_text(json.dumps({"address": address}), encoding="utf-8")
                    except OSError as exc:
                        self._var_log.set(f"设备已选定，无法保存设置：{exc}")
            else:
                self._set_status(STATUS_DISCONNECTED)
                self._var_log.set(f"扫描失败：{ev.get('err','')}")

    def _on_failure(self, sig: str, err: str) -> None:
        dlg = FailureDialog(self, sig=sig, err=err)
        self.wait_window(dlg)
        self._worker.decide_failure(dlg.choice)

    def _on_done(self, ev: dict) -> None:
        for source, result in self._batch_result.items():
            if result != "未执行":
                self._history.setdefault(source, []).append(result)
        counts = Counter(self._batch_result.values())
        for row, state in self._batch_result.items():
            if state != "未执行" or row not in self._last_rows:
                self._last_rows[row] = state
        summary = "，".join(f"{state} {counts[state]}" for state in (
            "已发送未核实", "已确认出纸", "待核对", "失败", "已跳过", "未执行"))
        self._set_status(STATUS_DONE)
        self._update_progress(len(self._batch) - counts["未执行"], len(self._batch), "")
        self._var_log.set(summary)
        messagebox.showinfo("本次打印结果", summary + "\n" + ev.get("reason", ""))
        self._set_busy(False)

    def _reset_buttons(self) -> None:
        """兼容旧调用，等价于解除忙碌状态。"""
        self._set_busy(False)


class FailureDialog(tk.Toplevel):
    def __init__(self, master: tk.Misc, sig: str, err: str) -> None:
        super().__init__(master)
        self.title("打印失败")
        self.resizable(False, False)
        self.choice = CHOICE_ABORT
        ttk.Label(self, text=f"{sig} 打印失败", font=("Microsoft YaHei", 12, "bold"),
                  foreground="#A32D2D").pack(anchor="w", padx=14, pady=(14, 4))
        ttk.Label(self, text=err, wraplength=420, justify="left",
                  foreground="#444441").pack(anchor="w", padx=14, pady=(0, 8))
        ttk.Label(self, text="选择处理方式：", foreground="#5F5E5A").pack(anchor="w", padx=14)
        row = ttk.Frame(self)
        row.pack(fill="x", padx=14, pady=10)
        ttk.Button(row, text=T_RETRY, command=self._retry).pack(side="left", padx=(0, 6))
        ttk.Button(row, text=T_SKIP, command=self._skip).pack(side="left", padx=(0, 6))
        ttk.Button(row, text=T_ABORT, command=self._abort).pack(side="left")
        if err.startswith("可能已出纸"):
            ttk.Button(row, text="已出纸，继续", command=self._confirm).pack(side="left", padx=6)
        self.grab_set()
        self.transient(master)
        self.protocol("WM_DELETE_WINDOW", self._abort)

    def _confirm(self):
        self.choice = CHOICE_CONFIRMED
        self.destroy()

    def _retry(self) -> None:
        self.choice = CHOICE_RETRY
        self.destroy()

    def _skip(self) -> None:
        self.choice = CHOICE_SKIP
        self.destroy()

    def _abort(self) -> None:
        self.choice = CHOICE_ABORT
        self.destroy()


def main() -> None:
    app = CRAApp()
    app.mainloop()


if __name__ == "__main__":
    main()

