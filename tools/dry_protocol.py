"""无硬件协议构建验证：渲染 → RasterBuffer → build_job，检查 payload 长度和步数。

不连接打印机，验证 v5g 编码路径正常工作。
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "vendor"))

from timiniprint.devices import PrinterCatalog
from timiniprint.protocol import PrinterProtocol
from timiniprint.raster import PixelFormat, RasterBuffer, RasterSet

import config
from label_render import render_label, render_test_page
from excel_reader import read_issues


def main() -> None:
    catalog = PrinterCatalog.load()
    device = catalog.device_from_model(config.MODEL_KEY)
    proto = PrinterProtocol(device)

    print(f"device: model_key={device.model_key}  name={device.name}  profile={device.profile.profile_key}  dpi={device.profile.dev_dpi}")
    print(f"paper presets: {[p.key for p in device.profile.paper_presets]}")
    print(f"stream: chunk_size={device.profile.stream.chunk_size} delay_ms={device.profile.stream.delay_ms}")
    print(f"post_print_feed_count={device.profile.post_print_feed_count}")
    print()

    # 测试页
    img, pixels = render_test_page()
    print(f"测试页: {img.size[0]}x{img.size[1]}px  黑点={sum(pixels)}")
    buf = RasterBuffer(pixels=pixels, width=img.size[0], pixel_format=PixelFormat.BW1)
    job = proto.build_job(RasterSet.from_single(buf), is_text=False, blackening=3)
    print(f"  payload bytes: {len(job.payload)}  steps: {len(job.steps)}")
    print(f"  payload hex head: {job.payload[:24].hex()}")
    print()

    # 真实标签
    issues, _ = read_issues(r"D:/MQQ/监查热敏打印/需要打印问题清单示例.xlsx")
    for i, issue in enumerate(issues, 1):
        img, pixels = render_label(issue)
        h = img.size[1]
        print(f"标签 {i}: {img.size[0]}x{h}px  {h/200*25.4:.1f}mm  黑点={sum(pixels)}")
        buf = RasterBuffer(pixels=pixels, width=img.size[0], pixel_format=PixelFormat.BW1)
        job = proto.build_job(RasterSet.from_single(buf), is_text=False, blackening=3)
        print(f"  payload bytes: {len(job.payload)}  steps: {len(job.steps)}")
        print(f"  payload hex head: {job.payload[:24].hex()}")
        print()

    print("协议构建路径无异常。")


if __name__ == "__main__":
    main()
