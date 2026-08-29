"""读取监查问题打印 Excel，按表头名匹配字段，不依赖列顺序。"""

from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from typing import Any

import openpyxl

# 标准字段 -> 可识别的表头别名（不区分大小写，忽略空格与全角括号内容）
FIELD_ALIASES: dict[str, list[str]] = {
    "seq": ["问题序号", "序号", "问题编号", "编号", "问题号"],
    "subject": ["筛选号", "受试者编号", "受试者号", "筛选编号", "入组号"],
    "found_by": ["发现人员", "发现人", "监查员", "监察员"],
    "found_date": ["问题发现日期", "发现日期", "问题日期"],
    "edc": ["是否涉及EDC修改", "是否涉及edc修改", "涉及EDC修改", "是否涉及EDC"],
    "desc": ["问题描述", "监察问题描述", "监查问题描述", "问题", "问题描述内容"],
    "owner": ["整改跟进人姓名", "整改跟进人", "整改责任人", "责任人", "跟进人"],
    "due": ["问题整改截止期限", "整改截止期限", "截止期限", "截止日期"],
}

DATE_FIELDS = ("found_date", "due")


@dataclass
class Issue:
    """一条待打印的监查问题。"""
    seq: str = ""
    subject: str = ""
    found_by: str = ""
    found_date: str = ""
    edc: str = ""
    desc: str = ""
    owner: str = ""
    due: str = ""


class ExcelReadError(Exception):
    pass


def _norm(header: Any) -> str:
    """归一化表头：转字符串、去空白、去全角/半角括号内容、小写。"""
    if header is None:
        return ""
    s = str(header).strip()
    s = re.sub(r"[（(][^）)]*[）)]", "", s)   # 去掉括号及其中内容
    s = re.sub(r"\s+", "", s)
    return s.lower()


def _build_lookup(headers: list[Any]) -> dict[int, str]:
    """把列序号映射到标准字段名。先精确匹配，再包含匹配。"""
    normed = {i: _norm(h) for i, h in enumerate(headers)}
    lookup: dict[int, str] = {}
    taken: set[str] = set()

    # 第一轮：精确匹配
    for i, h in normed.items():
        if not h:
            continue
        for field, aliases in FIELD_ALIASES.items():
            if field in taken:
                continue
            if h in {_norm(a) for a in aliases}:
                lookup[i] = field
                taken.add(field)
                break

    # 第二轮：包含匹配（兜底，处理表头带了额外前后缀的情况）
    for i, h in normed.items():
        if i in lookup or not h:
            continue
        for field, aliases in FIELD_ALIASES.items():
            if field in taken:
                continue
            if any(_norm(a) in h or h in _norm(a) for a in aliases if _norm(a)):
                lookup[i] = field
                taken.add(field)
                break

    return lookup


def _fmt_date(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (dt.datetime, dt.date)):
        return value.strftime("%Y-%m-%d")
    s = str(value).strip()
    # Excel 里日期被存成文本时的常见形态
    m = re.match(r"^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return s


def _fmt_cell(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (dt.datetime, dt.date)):
        return _fmt_date(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def read_issues(path: str, sheet: str | None = None) -> tuple[list[Issue], list[str]]:
    """读取 Excel，返回 (问题列表, 提示信息列表)。

    提示信息用于界面展示，例如跳过了多少空行、哪些字段没匹配到。
    """
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception as e:
        raise ExcelReadError(f"无法打开 Excel 文件：{e}") from e

    ws = wb[sheet] if sheet else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if not rows:
        raise ExcelReadError("Excel 是空的")

    # 找表头行：前 10 行里第一个非空行
    header_idx = None
    for i, row in enumerate(rows[:10]):
        if any(_norm(c) for c in row):
            header_idx = i
            break
    if header_idx is None:
        raise ExcelReadError("找不到表头行")

    headers = list(rows[header_idx])
    lookup = _build_lookup(headers)

    notes: list[str] = []
    if "desc" not in lookup.values():
        raise ExcelReadError(
            "找不到「问题描述」列。当前读到的表头："
            + "、".join(str(h) for h in headers if _norm(h))
        )

    missing = [f for f in ("seq", "subject", "owner") if f not in lookup.values()]
    if missing:
        names = {"seq": "问题序号", "subject": "筛选号", "owner": "整改跟进人姓名"}
        notes.append("未识别到列（已留空）：" + "、".join(names[m] for m in missing))

    issues: list[Issue] = []
    skipped = 0
    for row in rows[header_idx + 1:]:
        if not any(_norm(c) for c in row):
            continue
        data: dict[str, str] = {}
        for col, field in lookup.items():
            raw = row[col] if col < len(row) else None
            data[field] = _fmt_date(raw) if field in DATE_FIELDS else _fmt_cell(raw)
        if not data.get("desc"):
            skipped += 1
            continue
        issues.append(Issue(**data))

    if skipped:
        notes.append(f"已跳过 {skipped} 行问题描述为空的记录")
    if not issues:
        raise ExcelReadError("没有读到任何有效问题（问题描述列全为空）")

    return issues, notes
