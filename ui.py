"""tkinter 中文界面。事件驱动，打印逻辑全在 printer_worker 里。"""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageTk

import config
from excel_reader import ExcelReadError, read_issues
from label_render import render_label, render_test_page
from printer_worker import (
    CHOICE_ABORT, CHOICE_RETRY, CHOICE_SKIP, PrintWorker,
)
from template import get_default_key, load_all
from template_editor import TemplateEditor

T_MANAGE_TPL = "管理模板"

WINDOW_TITLE = "CRA 监查问题打印工具"
PREVIEW_W, PREVIEW_H = 470, 280   # 预览区像素（高度压到 280，减少整页总高）

# 中文按钮文案集中放一处，方便统一改
T_SELECT = "选择 Excel 文件"
T_RESCAN = "扫描/连接"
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
        self._excel_path: str = ""
        self._templates: list = []
        self._preview_imgtk: ImageTk.PhotoImage | None = None
        # 参数初值直接用 config 默认值；点「开始打印」时由 _apply_settings 同步到 worker
        self._worker = PrintWorker()

        self._build_ui()
        self._reload_templates()
        self._fit_to_screen()
        self.after(120, self._poll_events)

    def _fit_to_screen(self) -> None:
        """窗口与预览区按屏幕可用高度自适应，尽量让整页不出现滚动条。"""
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w = max(560, min(680, sw - 60))
        h = max(420, min(880, sh - 90))   # 留出任务栏
        self.geometry(f"{w}x{h}")
        self.minsize(520, 400)

        # 除预览区外的内容约占 495px，剩下的全给预览，屏幕越小预览越矮
        fixed_h = 495
        ph = max(170, min(300, h - fixed_h))
        self._canvas.config(height=ph)
        self.update_idletasks()

    # ---------- 模板 ----------
    def _reload_templates(self) -> None:
        """重新读取磁盘上的模板列表，并把下拉框定位到当前默认模板。"""
        self._templates = load_all()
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
            self._render_preview(self._issues[0])

    def _on_manage_templates(self) -> None:
        sample = self._issues[0] if self._issues else None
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
            self._scroll_canvas.itemconfig(inner, width=e.width)

        self._content.bind("<Configure>", _sync_scrollregion)
        self._scroll_canvas.bind("<Configure>", _sync_width)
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
        ttk.Label(excel_frame, text="Excel 文件：").pack(side="left")
        self._var_excel = tk.StringVar(value="（未选择）")
        ttk.Label(excel_frame, textvariable=self._var_excel, foreground="#185FA5").pack(
            side="left", fill="x", expand=True,
        )
        ttk.Button(excel_frame, text=T_SELECT, command=self._on_select_excel).pack(side="right")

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
        ttk.Label(self._content, text="标签预览（第一张）：").pack(anchor="w", padx=12, pady=(8, 0))
        self._canvas = tk.Canvas(
            self._content, width=PREVIEW_W, height=PREVIEW_H,
            background="white", highlightthickness=1, highlightbackground="#B4B2A9",
        )
        self._canvas.pack(padx=12, pady=4)

        # 打印机状态 + 控制
        printer_frame = ttk.Frame(self._content)
        printer_frame.pack(fill="x", padx=12, pady=6)
        ttk.Label(printer_frame, text="打印机：").pack(side="left")
        ttk.Label(printer_frame, text=config.PRINTER_NAME).pack(side="left")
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
        progress_frame = ttk.Frame(self._content)
        progress_frame.pack(fill="x", padx=12, pady=6)
        self._var_progress = tk.StringVar(value="打印进度：0 / 0")
        ttk.Label(progress_frame, textvariable=self._var_progress).pack(side="left")
        self._var_current = tk.StringVar(value="")
        ttk.Label(progress_frame, textvariable=self._var_current, foreground="#5F5E5A").pack(side="right")

        self._progress = ttk.Progressbar(self._content, orient="horizontal", mode="determinate")
        self._progress.pack(fill="x", padx=12, pady=(0, 6))

        # 主按钮
        action_row = ttk.Frame(self._content)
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
    def _on_select_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="选择监查问题 Excel",
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")],
        )
        if not path:
            return
        self._var_log.set(f"读取中：{Path(path).name}")
        self.update_idletasks()
        try:
            issues, notes = read_issues(path)
        except ExcelReadError as e:
            messagebox.showerror("Excel 读取失败", str(e))
            self._var_log.set(f"读取失败：{e}")
            return
        self._excel_path = path
        self._issues = issues
        self._var_excel.set(Path(path).name)
        self._var_count.set(f"已读取：{len(issues)} 条问题")
        msg = f"已读取 {len(issues)} 条问题"
        if notes:
            msg += "（" + "；".join(notes) + "）"
        self._var_log.set(msg)
        self._btn_start.config(state="normal")
        self._update_progress(0, len(issues), "")
        self._render_preview(issues[0] if issues else None)

    def _render_preview(self, issue) -> None:
        self._canvas.delete("all")
        if issue is None:
            self._canvas.create_text(
                PREVIEW_W // 2, PREVIEW_H // 2, text="（无预览）",
                fill="#888780", font=("Microsoft YaHei", 11),
            )
            return
        img, _ = render_label(issue, include_gap=False, tmpl=self._current_template())
        iw, ih = img.size
        scale = min(PREVIEW_W / iw, PREVIEW_H / ih)
        nw, nh = max(1, int(iw * scale)), max(1, int(ih * scale))
        scaled = img.resize((nw, nh), Image.LANCZOS)
        self._preview_imgtk = ImageTk.PhotoImage(scaled)
        x = (PREVIEW_W - nw) // 2
        y = (PREVIEW_H - nh) // 2
        self._canvas.create_image(x, y, anchor="nw", image=self._preview_imgtk)
        self._canvas.create_text(
            x + 4, y + 4, text=f"#{issue.seq}  {issue.subject}  {issue.found_date}",
            anchor="nw", fill="#5F5E5A", font=("Microsoft YaHei", 9),
        )

    def _apply_settings(self) -> None:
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
        self._apply_settings()
        self._set_status(STATUS_PRINTING)
        self._var_log.set("正在打印测试页…")
        self._set_busy(True)
        self._worker.print_test_page_async()

    def _on_manual_feed(self) -> None:
        n = int(self._var_manual_feed.get())
        self._apply_settings()
        self._set_status(STATUS_PRINTING)
        self._var_log.set(f"正在走纸 {n} 次…")
        self._set_busy(True)
        self._worker.feed_only_async(n)

    def _on_start(self) -> None:
        if not self._issues:
            messagebox.showinfo("提示", "请先选择 Excel 文件")
            return
        self._apply_settings()
        self._worker.template = self._current_template()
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
            self._set_busy(False)
            messagebox.showerror("连接失败", f"{ev.get('stage','')}\n{ev.get('err','')}")
            self._var_log.set(f"连接失败：{ev.get('err','')}")
        elif kind == "item_started":
            self._var_log.set(f"正在打印 {ev['sig']}（{ev['index']}/{ev['total']}）…")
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
                    self._set_status(STATUS_CONNECTED)
                    lines = ["发现的设备："] + [f"  {n}（{a}） profile={p}" for n, a, p in devs]
                    if ev.get("cached"):
                        lines.append("已缓存该设备，后续打印不再重扫")
                    self._var_log.set("\n".join(lines))
            else:
                self._set_status(STATUS_DISCONNECTED)
                self._var_log.set(f"扫描失败：{ev.get('err','')}")

    def _on_failure(self, sig: str, err: str) -> None:
        dlg = FailureDialog(self, sig=sig, err=err)
        self.wait_window(dlg)
        self._worker.decide_failure(dlg.choice)

    def _on_done(self, ev: dict) -> None:
        ok = ev.get("ok", False)
        s = ev.get("success", 0)
        f = ev.get("fail", 0)
        reason = ev.get("reason", "")
        # 批量打印结束必然断开，状态回到"就绪"而不是红色"未连接"
        self._set_status(STATUS_DONE)
        if ok:
            messagebox.showinfo("打印完成", f"共 {s} 条，全部成功")
        else:
            messagebox.showwarning(
                "打印结束",
                f"成功 {s} 条，失败 {f} 条\n{reason}",
            )
        self._update_progress(s + f, s + f, "")
        self._var_log.set(f"结束：成功 {s}，失败 {f}" + (f"（{reason}）" if reason else ""))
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
        ttk.Label(self._content, text=f"{sig} 打印失败", font=("Microsoft YaHei", 12, "bold"),
                  foreground="#A32D2D").pack(anchor="w", padx=14, pady=(14, 4))
        ttk.Label(self._content, text=err, wraplength=420, justify="left",
                  foreground="#444441").pack(anchor="w", padx=14, pady=(0, 8))
        ttk.Label(self._content, text="选择处理方式：", foreground="#5F5E5A").pack(anchor="w", padx=14)
        row = ttk.Frame(self)
        row.pack(fill="x", padx=14, pady=10)
        ttk.Button(row, text=T_RETRY, command=self._retry).pack(side="left", padx=(0, 6))
        ttk.Button(row, text=T_SKIP, command=self._skip).pack(side="left", padx=(0, 6))
        ttk.Button(row, text=T_ABORT, command=self._abort).pack(side="left")
        self.grab_set()
        self.transient(master)
        self.protocol("WM_DELETE_WINDOW", self._abort)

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
