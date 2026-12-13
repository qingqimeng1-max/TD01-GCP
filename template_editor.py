"""可视化模板管理窗口。

左侧选模板，右侧改内容和格式，下方实时预览。
内置模板只读 —— 只能「另存为」新模板后修改，改砸了随时切回内置。
"""

from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, simpledialog, ttk

from PIL import Image, ImageTk

import config
from excel_reader import Issue
from label_render import render_label
from scrollframe import bind_wheel_to, fit_window, make_scrollable
import template as tpl
from template import (
    BUILTIN_KEY, FIELDS, FONTS, ROW_CHECKBOX, ROW_KINDS, ROW_SEP,
    ROW_TEXT, ROW_TITLE, ROW_EMPHASIS, ROW_META, LabelTemplate, TemplateRow,
    delete, get_default_key, load_all, save, set_default,
)

PREVIEW_W, PREVIEW_H = 360, 400
SAMPLE = Issue(
    seq="1", subject="S08001", found_by="示例甲", found_date="2026-03-31",
    visit="C2D1", document="筛选期病历", action="请核对原始记录。",
    edc="否", desc="筛选期病历体格检查记录未见记录头颈部，只记录了其他及“等”体格检查，未明确描述",
    owner="示例乙", due="2026-04-15",
)


class TemplateEditor(tk.Toplevel):
    def __init__(self, master: tk.Misc, sample_issue: Issue | None = None,
                 on_changed=None) -> None:
        super().__init__(master)
        self.title("模板管理")
        # 真实尺寸在 _build() 结束后按屏幕可用高度算，这里先给保守值
        self.geometry("900x700")
        self.minsize(700, 460)
        self.transient(master)
        self.grab_set()

        self._sample = sample_issue or SAMPLE
        self._on_changed = on_changed
        self._templates = load_all()
        self._current: LabelTemplate | None = None
        self._row_frames: list[ttk.Frame] = []
        self._preview_imgtk: ImageTk.PhotoImage | None = None

        self._build()
        self._select(get_default_key())
        fit_window(self, 700, 980, 460, 780)

    # ---------- 界面 ----------
    def _build(self) -> None:
        main = ttk.Frame(self)
        main.pack(fill="both", expand=True)

        body = ttk.Frame(main)
        body.pack(side="left", fill="both", expand=True, padx=10, pady=8)

        # 左栏：模板列表
        left = ttk.Frame(body, width=210)
        left.pack(side="left", fill="y", padx=(0, 10))
        left.pack_propagate(False)
        ttk.Label(left, text="模板列表").pack(anchor="w")
        self._listbox = tk.Listbox(left, height=16, font=("Microsoft YaHei", 10))
        self._listbox.pack(fill="both", expand=True, pady=(4, 6))
        self._listbox.bind("<<ListboxSelect>>", self._on_select)

        for b in ("另存为新模板", "设为默认", "删除模板"):
            ttk.Button(left, text=b, command=lambda t=b: self._on_list_action(t)).pack(
                fill="x", pady=2,
            )
        self._var_hint = tk.StringVar(value="内置模板只读，另存后可改")
        ttk.Label(left, textvariable=self._var_hint, foreground="#5F5E5A",
                  wraplength=195, justify="left").pack(anchor="w", pady=(8, 0))

        # 右栏：编辑区
        right = ttk.Frame(body)
        right.pack(side="left", fill="both", expand=True)

        head = ttk.Frame(right)
        head.pack(fill="x")
        ttk.Label(head, text="模板名称：").pack(side="left")
        self._var_name = tk.StringVar()
        self._ent_name = ttk.Entry(head, textvariable=self._var_name, width=28)
        self._ent_name.pack(side="left")
        self._var_locked = tk.StringVar(value="")
        ttk.Label(head, textvariable=self._var_locked, foreground="#A32D2D").pack(
            side="left", padx=8,
        )

        fmt = ttk.LabelFrame(right, text="格式")
        fmt.pack(fill="x", pady=(6, 4))
        self._var_title_size = tk.IntVar()
        self._var_body_size = tk.IntVar()
        self._var_line_h = tk.IntVar()
        self._var_margin = tk.IntVar()
        self._var_font = tk.StringVar()
        self._var_cb1 = tk.StringVar()
        self._var_cb2 = tk.StringVar()
        self._fmt_widgets: list[tk.Widget] = []

        def add_spin(col, label, var, lo, hi, w=5):
            ttk.Label(fmt, text=label).grid(row=col // 4, column=(col % 4) * 2,
                                            padx=4, pady=3, sticky="e")
            sp = ttk.Spinbox(fmt, from_=lo, to=hi, width=w, textvariable=var,
                             command=self._on_edit)
            sp.grid(row=col // 4, column=(col % 4) * 2 + 1, padx=4, pady=3, sticky="w")
            self._fmt_widgets.append(sp)

        add_spin(0, "标题字号", self._var_title_size, 12, 32)
        add_spin(1, "正文字号", self._var_body_size, 10, 28)
        add_spin(2, "行高", self._var_line_h, 14, 40)
        add_spin(3, "左右边距", self._var_margin, 0, 24)
        ttk.Label(fmt, text="字体").grid(row=1, column=0, padx=4, pady=3, sticky="e")
        cb = ttk.Combobox(fmt, width=12, state="readonly", textvariable=self._var_font,
                          values=[v[0] for v in FONTS.values()])
        cb.grid(row=1, column=1, padx=4, pady=3, sticky="w")
        cb.bind("<<ComboboxSelected>>", lambda e: self._on_edit())
        self._fmt_widgets.append(cb)
        ttk.Label(fmt, text="勾选框").grid(row=1, column=2, padx=4, pady=3, sticky="e")
        e1 = ttk.Entry(fmt, width=10, textvariable=self._var_cb1)
        e1.grid(row=1, column=3, padx=2, sticky="w")
        e2 = ttk.Entry(fmt, width=10, textvariable=self._var_cb2)
        e2.grid(row=1, column=4, padx=2, sticky="w")
        self._fmt_widgets += [e1, e2]
        for w in (self._ent_name, e1, e2):
            w.bind("<KeyRelease>", lambda e: self._on_edit())

        # 行列表
        rows_box = ttk.LabelFrame(right, text="标签行（从上到下）")
        rows_box.pack(fill="both", expand=True, pady=4)
        # 行多时可滚动，不会把预览区挤没
        self._rows_outer, self._rows_host = make_scrollable(rows_box)
        self._rows_outer.pack(fill="both", expand=True)
        ttk.Button(rows_box, text="＋ 添加行", command=self._add_row).pack(
            anchor="w", padx=4, pady=(0, 6),
        )

        # 预览
        prev = ttk.LabelFrame(main, text="预览")
        prev.pack(side="left", fill="y", padx=(0, 10), pady=8)
        self._canvas = tk.Canvas(prev, width=PREVIEW_W, height=PREVIEW_H,
                                 background="white", highlightthickness=1,
                                 highlightbackground="#B4B2A9")
        self._canvas.pack(padx=6, pady=6)
        ttk.Label(prev, text="占位符：" + "  ".join(f"{{{k}}}" for k in FIELDS),
                  foreground="#5F5E5A", wraplength=PREVIEW_W, justify="left").pack(
            padx=6, pady=(0, 6),
        )

        # 底部按钮
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=10, pady=(0, 10))
        ttk.Button(bar, text="保存", command=self._save).pack(side="right", padx=4)
        ttk.Button(bar, text="另存为新模板", command=self._save_as).pack(side="right", padx=4)
        ttk.Button(bar, text="关闭", command=self.destroy).pack(side="right", padx=4)

    # ---------- 列表 ----------
    def _refresh_list(self) -> None:
        self._templates = load_all()
        self._listbox.delete(0, "end")
        dk = get_default_key()
        for t in self._templates:
            mark = " ★" if t.key == dk else ""
            lock = "🔒 " if t.builtin else "   "
            self._listbox.insert("end", f"{lock}{t.name}{mark}")

    def _select(self, key: str) -> None:
        self._refresh_list()
        for i, t in enumerate(self._templates):
            if t.key == key:
                self._listbox.selection_clear(0, "end")
                self._listbox.selection_set(i)
                self._listbox.see(i)
                self._load(t)
                return
        if self._templates:
            self._listbox.selection_set(0)
            self._load(self._templates[0])

    def _on_select(self, _e=None) -> None:
        sel = self._listbox.curselection()
        if not sel:
            return
        self._load(self._templates[sel[0]])

    def _load(self, t: LabelTemplate) -> None:
        self._current = LabelTemplate.from_dict(t.to_dict())
        self._var_name.set(t.name)
        self._var_title_size.set(self._current.title_size)
        self._var_body_size.set(self._current.body_size)
        self._var_line_h.set(self._current.line_height)
        self._var_margin.set(self._current.margin_x)
        self._var_font.set(FONTS.get(self._current.font, FONTS["simhei"])[0])
        cbs = self._current.checkbox + ["", ""]
        self._var_cb1.set(cbs[0])
        self._var_cb2.set(cbs[1])

        locked = self._current.builtin or self._current.key == BUILTIN_KEY
        self._var_locked.set("（只读）" if locked else "")
        self._var_hint.set(
            "内置模板只读，改前请先「另存为新模板」" if locked
            else "改动会实时反映到右侧预览"
        )
        state = "disabled" if locked else "normal"
        self._ent_name.config(state=state)
        for w in self._fmt_widgets:
            try:
                w.config(state=state if not isinstance(w, ttk.Combobox) else
                         ("disabled" if locked else "readonly"))
            except tk.TclError:
                pass
        self._rebuild_rows_ui()
        self._refresh_preview()

    # ---------- 行编辑 ----------
    def _rebuild_rows_ui(self) -> None:
        for f in self._row_frames:
            f.destroy()
        self._row_frames.clear()
        if self._current is None:
            return
        locked = self._current.builtin or self._current.key == BUILTIN_KEY
        for i, row in enumerate(self._current.rows):
            self._row_frames.append(self._build_row_ui(i, row, locked))
        bind_wheel_to(self._rows_outer)

    def _build_row_ui(self, idx: int, row: TemplateRow, locked: bool) -> ttk.Frame:
        f = ttk.Frame(self._rows_host)
        f.pack(fill="x", padx=4, pady=2)

        ttk.Label(f, text=f"{idx + 1}.", width=3).pack(side="left")
        kind_var = tk.StringVar(value=ROW_KINDS.get(row.kind, row.kind))
        cb = ttk.Combobox(f, width=12, state="readonly", textvariable=kind_var,
                          values=list(ROW_KINDS.values()))
        cb.pack(side="left", padx=(0, 4))
        cb.bind("<<ComboboxSelected>>",
                lambda e, i=idx, v=kind_var: self._on_row_kind(i, v.get()))

        text_var = tk.StringVar(value=row.text)
        ent = ttk.Entry(f, textvariable=text_var)
        ent.pack(side="left", fill="x", expand=True, padx=(0, 4))
        ent.bind("<KeyRelease>", lambda e, i=idx, v=text_var: self._on_row_text(i, v.get()))

        # 插入字段
        fld = tk.StringVar()
        fc = ttk.Combobox(f, width=10, state="readonly", textvariable=fld,
                          values=["插入字段"] + [f"{{{k}}}" for k in FIELDS])
        fc.set("插入字段")
        fc.pack(side="left", padx=(0, 4))
        fc.bind("<<ComboboxSelected>>",
                lambda e, i=idx, v=fld, c=fc, w=ent: self._insert_field(w, v, c))

        editable = not locked and row.kind in (ROW_TEXT, ROW_TITLE, ROW_EMPHASIS, ROW_META)
        cb.config(state="disabled" if locked else "readonly")
        ent.config(state="normal" if editable else "disabled")
        fc.config(state="readonly" if editable else "disabled")

        for txt, cmd in (("↑", lambda i=idx: self._move_row(i, -1)),
                         ("↓", lambda i=idx: self._move_row(i, 1)),
                         ("✕", lambda i=idx: self._del_row(i))):
            b = ttk.Button(f, text=txt, width=2, command=cmd)
            b.pack(side="left", padx=1)
            if locked:
                b.config(state="disabled")
        return f

    def _insert_field(self, entry: ttk.Entry, var: tk.StringVar, combo: ttk.Combobox) -> None:
        val = var.get()
        if not val.startswith("{"):
            return
        entry.insert(tk.INSERT, val)
        combo.set("插入字段")
        entry.focus_set()
        self._on_edit()

    def _on_row_kind(self, idx: int, kind_label: str) -> None:
        kind = next((k for k, v in ROW_KINDS.items() if v == kind_label), ROW_TEXT)
        self._current.rows[idx].kind = kind
        self._rebuild_rows_ui()
        self._on_edit()

    def _on_row_text(self, idx: int, text: str) -> None:
        self._current.rows[idx].text = text
        self._refresh_preview()

    def _move_row(self, idx: int, delta: int) -> None:
        j = idx + delta
        if 0 <= j < len(self._current.rows):
            self._current.rows[idx], self._current.rows[j] = (
                self._current.rows[j], self._current.rows[idx])
            self._rebuild_rows_ui()
            self._on_edit()

    def _del_row(self, idx: int) -> None:
        if len(self._current.rows) <= 1:
            messagebox.showinfo("提示", "至少要保留一行")
            return
        del self._current.rows[idx]
        self._rebuild_rows_ui()
        self._on_edit()

    def _add_row(self) -> None:
        if self._current is None:
            return
        if self._current.builtin or self._current.key == BUILTIN_KEY:
            messagebox.showinfo("只读", "内置模板不能改，请先「另存为新模板」")
            return
        self._current.rows.append(TemplateRow(ROW_TEXT, ""))
        self._rebuild_rows_ui()
        self._on_edit()

    # ---------- 改动与预览 ----------
    def _collect(self) -> None:
        """把界面上的值收进 self._current。"""
        if self._current is None:
            return
        self._current.title_size = int(self._var_title_size.get() or 20)
        self._current.body_size = int(self._var_body_size.get() or 17)
        self._current.line_height = int(self._var_line_h.get() or 21)
        self._current.margin_x = int(self._var_margin.get() or 8)
        self._current.title_height = max(self._current.title_size + 4, 20)
        fname = self._var_font.get()
        self._current.font = next(
            (k for k, v in FONTS.items() if v[0] == fname), "simhei")
        cbs = [s.strip() for s in (self._var_cb1.get(), self._var_cb2.get()) if s.strip()]
        self._current.checkbox = cbs
        if not self._current.builtin:
            self._current.name = self._var_name.get().strip() or self._current.key

    def _on_edit(self) -> None:
        self._collect()
        self._refresh_preview()

    def _refresh_preview(self) -> None:
        self._canvas.delete("all")
        if self._current is None:
            return
        try:
            img, _ = render_label(self._sample, include_gap=False, tmpl=self._current)
        except Exception as e:
            self._canvas.create_text(
                PREVIEW_W // 2, PREVIEW_H // 2, text=f"预览失败：{e}",
                fill="#A32D2D", font=("Microsoft YaHei", 10), width=PREVIEW_W - 20,
            )
            return
        iw, ih = img.size
        scale = min(PREVIEW_W / iw, PREVIEW_H / ih, 1.6)
        nw, nh = max(1, int(iw * scale)), max(1, int(ih * scale))
        scaled = img.resize((nw, nh), Image.LANCZOS)
        self._preview_imgtk = ImageTk.PhotoImage(scaled)
        x = (PREVIEW_W - nw) // 2
        y = 8
        self._canvas.create_image(x, y, anchor="nw", image=self._preview_imgtk)
        self._canvas.create_text(
            x, y + nh + 8, anchor="nw",
            text=f"{iw}×{ih}px　≈{ih / 200 * 25.4:.1f}mm",
            fill="#5F5E5A", font=("Microsoft YaHei", 9),
        )

    # ---------- 操作 ----------
    def _on_list_action(self, action: str) -> None:
        if action == "另存为新模板":
            self._save_as()
        elif action == "设为默认":
            self._make_default()
        elif action == "删除模板":
            self._delete()

    def _save(self) -> None:
        self._collect()
        t = self._current
        if t.builtin or t.key == BUILTIN_KEY:
            messagebox.showinfo("只读", "内置模板不能保存修改，请用「另存为新模板」")
            return
        if not t.name.strip():
            messagebox.showinfo("提示", "请填写模板名称")
            return
        old_key = t.key
        t.key = tpl._safe_key(t.name)
        try:
            save(t)
        except Exception as e:
            t.key = old_key
            messagebox.showerror("保存失败", str(e))
            return
        if old_key != t.key:
            try:
                tpl.delete(LabelTemplate.from_dict({**t.to_dict(), "key": old_key}))
            except Exception:
                pass
            set_default(t.key)
        self._select(t.key)
        if self._on_changed:
            self._on_changed()
        messagebox.showinfo("已保存", f"模板「{t.name}」已保存")

    def _save_as(self) -> None:
        if self._current is None:
            return
        self._collect()
        name = simpledialog.askstring(
            "另存为新模板", "新模板名称：", parent=self,
            initialvalue=f"{self._current.name} 副本",
        )
        if not name or not name.strip():
            return
        name = name.strip()
        new_t = self._current.clone(tpl._safe_key(name), name)
        try:
            save(new_t)
        except Exception as e:
            messagebox.showerror("保存失败", str(e))
            return
        self._select(new_t.key)
        if self._on_changed:
            self._on_changed()
        messagebox.showinfo("已创建", f"模板「{name}」已创建，可自由修改")

    def _make_default(self) -> None:
        if self._current is None:
            return
        set_default(self._current.key)
        self._refresh_list()
        if self._on_changed:
            self._on_changed()
        messagebox.showinfo("已设置", f"「{self._current.name}」已设为默认模板")

    def _delete(self) -> None:
        t = self._current
        if t is None:
            return
        if t.builtin or t.key == BUILTIN_KEY:
            messagebox.showinfo("只读", "内置模板不可删除")
            return
        if not messagebox.askyesno("删除模板", f"确定删除「{t.name}」？此操作不可撤销。"):
            return
        try:
            delete(t)
        except Exception as e:
            messagebox.showerror("删除失败", str(e))
            return
        self._select(BUILTIN_KEY)
        if self._on_changed:
            self._on_changed()
