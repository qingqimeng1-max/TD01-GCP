"""标签模板：数据模型、内置模板、占位符渲染、磁盘持久化。

内置模板（builtin）只读，永远不可修改 —— 改错模板时可以随时切回去。
用户模板存在 exe 同目录的 templates/ 下，一个模板一个 JSON 文件。
"""

from __future__ import annotations

import json
import re
import sys
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import Any

# ---------- 可用字段（占位符） ----------
FIELDS: dict[str, str] = {
    "seq": "问题序号",
    "subject": "筛选号",
    "found_by": "发现人员",
    "visit": "问题所在周期",
    "document": "文件名称",
    "action": "整改建议",
    "found_date": "发现日期",
    "edc": "涉及EDC",
    "desc": "问题描述",
    "owner": "整改跟进人",
    "due": "截止期限",
}

# ---------- 可选字体 ----------
FONTS: dict[str, tuple[str, str]] = {
    "simhei": ("黑体", r"C:\Windows\Fonts\simhei.ttf"),
    "msyh": ("微软雅黑", r"C:\Windows\Fonts\msyh.ttc"),
    "msyhbd": ("微软雅黑粗体", r"C:\Windows\Fonts\msyhbd.ttc"),
    "simsun": ("宋体", r"C:\Windows\Fonts\simsun.ttc"),
}
DEFAULT_FONT = "simhei"

# ---------- 行类型 ----------
ROW_TITLE = "title"        # 居中大标题
ROW_SEP = "sep"            # 虚线分隔
ROW_TEXT = "text"          # 普通文本，支持占位符
ROW_CHECKBOX = "checkbox"  # 底部勾选框

ROW_EMPHASIS = "emphasis"
ROW_META = "meta"

ROW_KINDS = {
    ROW_EMPHASIS: "重点行",
    ROW_META: "辅助信息",
    ROW_TITLE: "标题（居中）",
    ROW_TEXT: "文本行",
    ROW_SEP: "分隔虚线",
    ROW_CHECKBOX: "勾选框",
}

BUILTIN_KEY = "builtin_default"
DEFAULT_MARKER = "_default.json"


def app_dir() -> Path:
    """程序所在目录。打包成 exe 后 __file__ 指向临时目录，必须用 sys.executable。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def templates_dir() -> Path:
    return app_dir() / "templates"


# ---------- 数据结构 ----------
@dataclass
class TemplateRow:
    kind: str = ROW_TEXT
    text: str = ""


@dataclass
class LabelTemplate:
    key: str = ""
    name: str = ""
    builtin: bool = False
    rows: list[TemplateRow] = field(default_factory=list)
    # 格式
    title_size: int = 20
    body_size: int = 17
    line_height: int = 21
    title_height: int = 24
    margin_x: int = 8
    margin_top: int = 6
    margin_bottom: int = 8
    font: str = DEFAULT_FONT
    checkbox: list[str] = field(default_factory=lambda: ["已处理", "需要确认"])

    def to_dict(self) -> dict[str, Any]:
        d = asdict(self)
        d["rows"] = [asdict(r) for r in self.rows]
        return d

    @classmethod
    def from_dict(cls, d: dict[str, Any]) -> "LabelTemplate":
        rows = [TemplateRow(**r) for r in d.get("rows", [])]
        return cls(
            key=d.get("key", ""),
            name=d.get("name", ""),
            builtin=bool(d.get("builtin", False)),
            rows=rows,
            title_size=int(d.get("title_size", 20)),
            body_size=int(d.get("body_size", 17)),
            line_height=int(d.get("line_height", 21)),
            title_height=int(d.get("title_height", 24)),
            margin_x=int(d.get("margin_x", 8)),
            margin_top=int(d.get("margin_top", 6)),
            margin_bottom=int(d.get("margin_bottom", 8)),
            font=d.get("font", DEFAULT_FONT),
            checkbox=list(d.get("checkbox", ["已关闭", "需要确认"])),
        )

    def clone(self, new_key: str, new_name: str) -> "LabelTemplate":
        t = LabelTemplate.from_dict(self.to_dict())
        t.key = new_key
        t.name = new_name
        t.builtin = False
        return t


def builtin_template() -> LabelTemplate:
    return LabelTemplate(
        key=BUILTIN_KEY, name="日常监查精简版", builtin=True,
        rows=[
            TemplateRow(ROW_TITLE, "监查问题提醒"),
            TemplateRow(ROW_EMPHASIS, "#{seq} ｜ {subject} ｜ {visit}"),
            TemplateRow(ROW_META, "资料：{document}"),
            TemplateRow(ROW_SEP),
            TemplateRow(ROW_TEXT, "{desc}"),
            TemplateRow(ROW_TEXT, "整改：{action}"),
            TemplateRow(ROW_SEP),
            TemplateRow(ROW_META, "跟进：{owner}　截止：{due}"),
            TemplateRow(ROW_CHECKBOX),
        ],
        title_size=24, title_height=32, body_size=20, line_height=27,
        margin_x=12, margin_top=9, margin_bottom=10,
        checkbox=["已处理", "待确认"],
    )


def builtin_templates() -> list[LabelTemplate]:
    daily = builtin_template()
    quality = daily.clone("builtin_quality", "质控整改版")
    quality.rows[0].text = "质控整改提醒"
    quality.rows[4].text = "问题：{desc}"
    quality.rows[5].text = "整改建议：{action}"
    daily.rows.pop(5)
    compact = daily.clone("builtin_compact", "省纸便签版")
    compact.rows = [
        compact.rows[1], compact.rows[4], TemplateRow(ROW_CHECKBOX),
    ]
    compact.body_size, compact.line_height = 18, 23
    compact.margin_top = compact.margin_bottom = 6
    compact.checkbox = ["已处理"]
    review = daily.clone("builtin_review", "研究者确认版")
    review.rows[0].text = "请研究者确认"
    review.rows.insert(5, TemplateRow(ROW_TEXT, "{action}"))
    review.checkbox = ["已核实", "需沟通"]
    for template in (quality, compact, review):
        template.builtin = True
    return [daily, quality, compact, review]


# ---------- 占位符渲染 ----------
_PH_RE = re.compile(r"\{(\w+)\}")


def render_row_text(tpl: str, issue: Any) -> str | None:
    """把占位符模板渲染成实际文字。

    按"片段"处理：某个占位符取值为空时，连同它前面的修饰文字一起跳过。
    例："跟进：{owner}　截止：{due}"，due 为空时只输出 "跟进：孟亚莉"。
    整行所有占位符都为空时返回 None（调用方整行跳过）。
    """
    if not _PH_RE.search(tpl):
        return tpl if tpl.strip() else None

    parts: list[str] = []
    pos = 0
    for m in _PH_RE.finditer(tpl):
        prefix = tpl[pos:m.start()]
        value = str(getattr(issue, m.group(1), "") or "").strip()
        if value:
            parts.append(prefix + value)
        pos = m.end()
    tail = tpl[pos:]
    if tail.strip() and parts:
        parts.append(tail.rstrip())

    out = "".join(parts).strip()
    return out.lstrip(" ｜|　") or None


# ---------- 磁盘读写 ----------
def load_all(warnings=None) -> list[LabelTemplate]:
    """内置模板 + 磁盘上的用户模板。内置永远排在最前。"""
    out = builtin_templates()
    d = templates_dir()
    if not d.exists():
        return out
    for p in sorted(d.glob("*.json")):
        if p.name == DEFAULT_MARKER:
            continue
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
            t = LabelTemplate.from_dict(data)
            if not t.rows or any(r.kind not in ROW_KINDS or not isinstance(r.text, str) for r in t.rows):
                raise ValueError("行格式错误")
            if not (0 <= t.margin_x < 160 and 6 <= t.body_size <= 80 and 6 <= t.title_size <= 80
                    and 0 <= t.margin_top <= 500 and 0 <= t.margin_bottom <= 500
                    and 1 <= t.line_height <= 150 and 1 <= t.title_height <= 150):
                raise ValueError("字号或边距异常")
            if not isinstance(t.name, str) or not all(isinstance(v, str) for v in t.checkbox):
                raise ValueError("名称或勾选项格式异常")
            if warnings is not None and not Path(FONTS.get(t.font, ("", ""))[1]).is_file():
                warnings.append(f"{p.name} 字体缺失，已使用备用字体")
        except Exception:
            if warnings is not None:
                warnings.append(f"{p.name} 无法读取，已跳过并保留原件")
            continue
        t.key = p.stem
        t.builtin = False  # 磁盘上的一律不是内置
        out.append(t)
    return out


def save(t: LabelTemplate) -> None:
    if t.builtin or t.key == BUILTIN_KEY:
        raise ValueError("内置模板不可修改，请另存为新模板")
    d = templates_dir()
    d.mkdir(parents=True, exist_ok=True)
    t.key = _safe_key(t.key or t.name)
    (d / f"{t.key}.json").write_text(
        json.dumps(t.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8",
    )


def delete(t: LabelTemplate) -> None:
    if t.builtin or t.key == BUILTIN_KEY:
        raise ValueError("内置模板不可删除")
    p = templates_dir() / f"{t.key}.json"
    if p.exists():
        p.unlink()


def _safe_key(name: str) -> str:
    s = re.sub(r"[^\w一-龥]+", "_", str(name)).strip("_")
    return s or "template"


def get_default_key() -> str:
    p = templates_dir() / DEFAULT_MARKER
    if p.exists():
        try:
            return json.loads(p.read_text(encoding="utf-8")).get("key", BUILTIN_KEY)
        except Exception:
            pass
    return BUILTIN_KEY


def set_default(key: str) -> None:
    d = templates_dir()
    d.mkdir(parents=True, exist_ok=True)
    (d / DEFAULT_MARKER).write_text(
        json.dumps({"key": key}, ensure_ascii=False), encoding="utf-8",
    )


def get_default() -> LabelTemplate:
    """取当前默认模板。找不到就回落到内置模板（永远不会打不开软件）。"""
    key = get_default_key()
    for t in load_all():
        if t.key == key:
            return t
    return builtin_template()
