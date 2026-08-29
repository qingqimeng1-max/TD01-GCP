"""把一条监查问题按指定模板渲染成 384px 宽的热敏标签位图。

输出两张东西：
  - PIL Image：给界面预览用
  - list[int]：黑=1 / 白=0 的一维像素，直接喂给打印机的 BW1 栅格缓冲
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

import config
import template as tpl_mod
from excel_reader import Issue
from template import (
    ROW_CHECKBOX, ROW_SEP, ROW_TEXT, ROW_TITLE, LabelTemplate,
    get_default, render_row_text,
)

# ---------- 字体 ----------
_font_cache: dict[tuple[str, int], ImageFont.FreeTypeFont] = {}


def _font(size: int, font_key: str = tpl_mod.DEFAULT_FONT) -> ImageFont.FreeTypeFont:
    key = (font_key, size)
    if key in _font_cache:
        return _font_cache[key]
    paths = [tpl_mod.FONTS.get(font_key, (None, ""))[1]] + list(config.FONT_CANDIDATES)
    for p in paths:
        if p and Path(p).exists():
            try:
                fnt = ImageFont.truetype(p, size)
            except Exception:
                continue
            _font_cache[key] = fnt
            return fnt
    fnt = ImageFont.load_default()
    _font_cache[key] = fnt
    return fnt


# ---------- 排版 ----------
@dataclass
class _Line:
    kind: str
    text: str = ""


def _wrap(text: str, fnt: ImageFont.FreeTypeFont, max_w: int) -> list[str]:
    """按像素宽度换行。中文逐字断行；英文优先在空格处断，避免单词被切开。"""
    out: list[str] = []
    for para in str(text).split("\n"):
        cur = ""
        for ch in para:
            if fnt.getlength(cur + ch) > max_w and cur:
                cut = len(cur)
                if ch.isascii() and ch.isalnum():
                    sp = cur.rfind(" ")
                    if sp > len(cur) * 0.6:
                        cut = sp + 1
                out.append(cur[:cut])
                cur = cur[cut:] + ch
            else:
                cur += ch
        out.append(cur)
    return out or [""]


def _layout(issue: Issue, tmpl: LabelTemplate) -> list[_Line]:
    """按模板把一条问题拆成待绘制的行。"""
    body = _font(tmpl.body_size, tmpl.font)
    max_w = config.PRINT_WIDTH - tmpl.margin_x * 2

    out: list[_Line] = []
    for row in tmpl.rows:
        if row.kind == ROW_SEP:
            out.append(_Line(ROW_SEP))
        elif row.kind == ROW_CHECKBOX:
            out.append(_Line(ROW_CHECKBOX))
        elif row.kind == ROW_TITLE:
            out.append(_Line(ROW_TITLE, row.text))
        else:
            rendered = render_row_text(row.text, issue)
            if rendered is None:
                continue  # 该行所有字段都为空，整行跳过
            for seg in _wrap(rendered, body, max_w):
                out.append(_Line(ROW_TEXT, seg))
    return out


def _line_height(kind: str, tmpl: LabelTemplate) -> int:
    if kind == ROW_TITLE:
        return tmpl.title_height
    if kind == ROW_SEP:
        return 1 + config.BLOCK_GAP * 2
    return tmpl.line_height


def render_label(
    issue: Issue,
    include_gap: bool = True,
    tmpl: LabelTemplate | None = None,
) -> tuple[Image.Image, list[int]]:
    """渲染单条标签。返回 (预览图, 一维像素列表)。

    include_gap=True  在底部追加撕纸空白（打印时用）
    include_gap=False 只画内容（界面预览时用）
    tmpl=None         用当前默认模板
    """
    if tmpl is None:
        tmpl = get_default()

    title_fnt = _font(tmpl.title_size, tmpl.font)
    body_fnt = _font(tmpl.body_size, tmpl.font)
    lines = _layout(issue, tmpl)

    height = tmpl.margin_top + tmpl.margin_bottom
    for ln in lines:
        height += _line_height(ln.kind, tmpl)
    if include_gap:
        height += config.mm_to_px(max(0.0, config.TEAR_GAP_MM))

    img = Image.new("L", (config.PRINT_WIDTH, height), 255)
    draw = ImageDraw.Draw(img)
    W = config.PRINT_WIDTH
    x0 = tmpl.margin_x
    x1 = W - tmpl.margin_x
    y = tmpl.margin_top

    for ln in lines:
        if ln.kind == ROW_SEP:
            y += config.BLOCK_GAP
            cx = x0
            while cx < x1:
                cx2 = min(cx + config.SEP_DASH[0], x1)
                draw.line([(cx, y), (cx2, y)], fill=0, width=1)
                cx = cx2 + config.SEP_DASH[1]
            y += 1 + config.BLOCK_GAP

        elif ln.kind == ROW_TITLE:
            bbox = draw.textbbox((0, 0), ln.text, font=title_fnt)
            tw = bbox[2] - bbox[0]
            tx = (W - tw) // 2 - bbox[0]
            ty = y + (tmpl.title_height - tmpl.title_size) // 2
            draw.text((tx, ty), ln.text, font=title_fnt, fill=0,
                      stroke_width=config.STROKE_WIDTH)
            y += tmpl.title_height

        elif ln.kind == ROW_CHECKBOX:
            _draw_checkboxes(draw, y, body_fnt, tmpl)
            y += tmpl.line_height

        else:
            ty = y + (tmpl.line_height - tmpl.body_size) // 2
            draw.text((x0, ty), ln.text, font=body_fnt, fill=0,
                      stroke_width=config.STROKE_WIDTH)
            y += tmpl.line_height

    pixels = [1 if v < 128 else 0 for v in img.getdata()]
    return img, pixels


def _draw_checkboxes(draw: ImageDraw.ImageDraw, y: int, fnt, tmpl: LabelTemplate) -> None:
    """底部勾选框，研究者收到后手勾。文字来自模板配置。"""
    labels = [s for s in (tmpl.checkbox or []) if str(s).strip()]
    if not labels:
        return
    box = 12
    top = y + (tmpl.line_height - box) // 2
    n = len(labels)
    col_w = (config.PRINT_WIDTH - tmpl.margin_x * 2) // max(1, n)

    for i, label in enumerate(labels):
        x = tmpl.margin_x + i * col_w
        draw.rectangle([(x, top), (x + box, top + box)], outline=0, width=1)
        draw.text((x + box + 4, y + (tmpl.line_height - tmpl.body_size) // 2),
                  label, font=fnt, fill=0, stroke_width=config.STROKE_WIDTH)


def render_test_page() -> tuple[Image.Image, list[int]]:
    """测试页：宽度标尺 + 中英数字符 + 实心/空心块，用于校准清晰度和走纸。"""
    W = config.PRINT_WIDTH
    H = 150
    img = Image.new("L", (W, H), 255)
    draw = ImageDraw.Draw(img)
    fnt = _font(config.BODY_SIZE)

    draw.text((8, 6), "PD01 打印测试", font=fnt, fill=0)
    draw.text((8, 28), "中文监查问题 ABC 123", font=fnt, fill=0)
    draw.text((8, 50), "2026-08-29 ｜ S08001", font=fnt, fill=0)

    y = 76
    draw.rectangle([(8, y), (60, y + 20)], fill=0)
    draw.rectangle([(70, y), (122, y + 20)], outline=0, width=1)
    for i in range(0, W, 8):
        draw.point((i, y + 34), fill=0)

    draw.text((140, y + 2), "实心/空心/点线", font=fnt, fill=0)
    pixels = [1 if v < 128 else 0 for v in img.getdata()]
    return img, pixels
