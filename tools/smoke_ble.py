"""最小连通性验证：扫描 → 连接 → 打印一张测试页 → 断开。

用法：
    python tools/smoke_ble.py
    python tools/smoke_ble.py 04:11:22:33:44:55   # 指定 MAC

确保 PD01 已开机、已与本机蓝牙配对。
"""

from __future__ import annotations

import asyncio
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "vendor"))

from timiniprint.devices import PrinterCatalog
from timiniprint.printing.connected import connect_printer
from timiniprint.raster import PixelFormat, RasterBuffer, RasterSet
from timiniprint.transport.bluetooth import (
    BluetoothDiscovery, BleakBluetoothConnector,
)

import config
from label_render import render_test_page

MAC = config.PRINTER_MAC


async def scan(known_mac: str | None, timeout: float = 8.0) -> list[tuple[str, str]]:
    catalog = PrinterCatalog.load()
    discovery = BluetoothDiscovery(catalog)
    print(f"扫描 BLE 设备（最多 {timeout:.0f} 秒）...")
    t0 = time.time()
    try:
        devices = await discovery.scan_devices(timeout=timeout)
    except Exception as e:
        print(f"扫描异常：{e}")
        return []
    print(f"扫描完成，耗时 {time.time() - t0:.1f}s，找到 {len(devices)} 台支持的打印机")
    rows = []
    for d in devices:
        addr = "?"
        if d.transport_target is not None:
            for ep in (d.transport_target.ble_endpoint, d.transport_target.classic_endpoint):
                if ep is not None and ep.address:
                    addr = ep.address
                    break
        print(f"  - {d.profile.profile_key:18s} {d.model_name:20s} {addr}")
        rows.append((d.model_name, addr))
    if known_mac:
        match = [r for r in rows if r[1].lower() == known_mac.lower()]
        if not match:
            print(f"  ⚠️ 没有发现指定 MAC {known_mac}（是否已配对 / 已开机？）")
    return rows


async def print_one(known_mac: str | None) -> bool:
    catalog = PrinterCatalog.load()

    if known_mac:
        try:
            device = await BluetoothDiscovery(catalog).resolve_device(known_mac)
        except Exception as e:
            print(f"按 MAC 解析失败：{e}")
            return False
    else:
        devices = await scan(None, timeout=8.0)
        if not devices:
            return False
        device = await BluetoothDiscovery(catalog).resolve_device(devices[0][1])
    print(f"已解析设备：{device.model_name}")

    print("正在连接...")
    t0 = time.time()
    try:
        printer = await connect_printer(device, BleakBluetoothConnector(), timeout=15.0)
    except Exception as e:
        print(f"连接失败：{e}")
        return False
    print(f"连接成功，耗时 {time.time() - t0:.1f}s")

    try:
        img, pixels = render_test_page()
        print(f"测试页：{img.size[0]}x{img.size[1]}px，黑点={sum(pixels)}")
        buf = RasterBuffer(pixels=pixels, width=img.size[0], pixel_format=PixelFormat.BW1)
        job = printer.raster_page_job(RasterSet.from_single(buf), is_text=False)
        print("正在发送...")
        t0 = time.time()
        await printer.send_job(job, timeout=15.0)
        print(f"发送耗时 {time.time() - t0:.2f}s（注意：send_job 不等打印完成，机械打印还在进行）")
        await asyncio.sleep(4.0)  # 给打印机时间走纸出图
        print("已补 4s 等待，请观察出纸情况。")
        return True
    except Exception as e:
        print(f"打印失败：{e}")
        return False
    finally:
        try:
            await printer.disconnect()
            print("已断开")
        except Exception as e:
            print(f"断开异常：{e}")


async def main():
    mac_arg = sys.argv[1] if len(sys.argv) > 1 else MAC
    print(f"目标 MAC：{mac_arg}")
    ok = await print_one(mac_arg)
    print()
    print("结果：" + ("成功 ✅" if ok else "失败 ❌"))
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    asyncio.run(main())
