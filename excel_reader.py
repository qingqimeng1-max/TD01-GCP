"""读取监查问题打印 Excel，按表头名匹配字段，不依赖列顺序。"""

from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from typing import Any

import openpyxl

# 标准字段 -> 可识别的表头别名（不区分大小写，忽略空格与全角括号内容）
FIELD_ALIASES: dict[str, list[str]] = {
    "visit": ["问题所在周期", "访视周期", "访视"],
    "document": ["文件名称", "文件名"],
    "action": ["整改建议"],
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
    source_row: int = 0
    hidden: bool = False
    visit: str = ""
    document: str = ""
    action: str = ""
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


def sheet_names(path):
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        try:
            return [ws.title for ws in wb if ws.sheet_state == "visible"]
        finally:
            wb.close()
    except Exception as exc:
        raise ExcelReadError(f"无法打开工作簿：{exc}") from exc


def read_issues(path, sheet=None, *, include_hidden=False, header_row=None):
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        try:
            ws = wb[sheet] if sheet else next(w for w in wb if w.sheet_state == "visible")
            return _read_sheet(ws, include_hidden, header_row)
        finally:
            wb.close()
    except ExcelReadError:
        raise
    except Exception as exc:
        raise ExcelReadError(f"无法读取工作表：{exc}") from exc


def _read_sheet(ws, include_hidden, header_row):
    aliases = {field: {_norm(a) for a in names if a not in {"问题", "编号"}}
               for field, names in FIELD_ALIASES.items()}
    header_rows = [header_row] if header_row else range(1, min(10, ws.max_row) + 1)
    candidates = [(n, {field: [c.column for c in ws[n] if _norm(c.value) in names]
                       for field, names in aliases.items()}) for n in header_rows]
    candidates = [(n, mapping) for n, mapping in candidates if mapping["desc"]]
    if len(candidates) != 1:
        raise ExcelReadError("无法唯一识别表头，请指定表头行或核对「问题描述」列")
    n, mapping = candidates[0]
    duplicates = [field for field, cols in mapping.items() if len(cols) > 1]
    if duplicates:
        raise ExcelReadError("表头存在重复候选列，请在 Excel 核对：" + "、".join(duplicates))
    issues, notes, hidden_count = [], [], 0
    for row in ws.iter_rows(min_row=n + 1):
        if not any(c.value is not None for c in row):
            continue
        data = {}
        for field, cols in mapping.items():
            if not cols:
                continue
            c = row[cols[0] - 1]
            if field in {"subject", "seq"} and isinstance(c.value, int) and re.fullmatch(r"0+", c.number_format):
                data[field] = str(c.value).zfill(len(c.number_format))
            else:
                data[field] = _fmt_date(c.value) if field in DATE_FIELDS else _fmt_cell(c.value)
        source_row = row[0].row
        if not data.get("desc"):
            notes.append(f"第 {source_row} 行缺少描述，请检查空值或公式缓存")
            continue
        dimension = ws.row_dimensions.get(source_row)
        hidden = bool(dimension and dimension.hidden)
        hidden_count += hidden
        if include_hidden or not hidden:
            issues.append(Issue(source_row=source_row, hidden=hidden, **data))
    notes.insert(0, f"隐藏有效行 {hidden_count} 条，当前范围 {len(issues)} 条")
    return issues, notes
