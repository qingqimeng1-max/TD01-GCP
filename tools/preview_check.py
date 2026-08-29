"""用示例 Excel 渲染标签预览图，不连打印机。用于确认中文排版效果。"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from excel_reader import read_issues
from label_render import render_label, render_test_page

SAMPLE = r"D:/MQQ/监查热敏打印/需要打印问题清单示例.xlsx"
OUT = ROOT / "preview"


def main() -> None:
    OUT.mkdir(exist_ok=True)
    issues, notes = read_issues(SAMPLE)
    print(f"读到 {len(issues)} 条问题")
    for n in notes:
        print("  提示:", n)
    print()

    for i, issue in enumerate(issues, 1):
        # 预览不含撕纸留白，否则底部一大片空白妨碍检查排版
        img, pixels = render_label(issue, include_gap=False)
        w, h = img.size
        path = OUT / f"label_{i}.png"
        img.save(path)
        print(f"[{i}] {w}x{h}px  ≈{h / 200 * 25.4:.1f}mm   黑点={sum(pixels)}")
        print(f"      {issue.seq} ｜ {issue.subject} ｜ 发现：{issue.found_date}")
        print(f"      {issue.desc[:40]}")
        print(f"      跟进：{issue.owner}  截止：{issue.due}")
        print(f"      -> {path.name}")
        print()

    img, _ = render_test_page()
    img.save(OUT / "test_page.png")
    print(f"测试页 -> {OUT / 'test_page.png'}")


if __name__ == "__main__":
    main()
