"""端到端验证 PrintWorker 的事件流与设备缓存。需要 PD01 开机。

验证点：
1. scan_async 一定会回传 scan_done（不会卡住）
2. 扫描到 PD01 后设备被缓存
3. 缓存命中后，打印测试页不再重新扫描 15 秒
"""

from __future__ import annotations

import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "vendor"))

from printer_worker import PrintWorker


def drain_until(worker: PrintWorker, wanted: set[str], timeout: float = 90.0):
    """轮询事件直到拿到目标事件，返回 (事件, 耗时, 全部事件)。"""
    got = None
    seen: list[dict] = []
    t0 = time.time()
    while time.time() - t0 < timeout:
        for ev in worker.drain_events():
            seen.append(ev)
            print(f"  [{time.time()-t0:5.1f}s] {ev['kind']}  "
                  + "  ".join(f"{k}={v}" for k, v in ev.items() if k != "kind"))
            if ev["kind"] in wanted:
                got = ev
        if got:
            return got, time.time() - t0, seen
        time.sleep(0.1)
    return None, time.time() - t0, seen


def main() -> None:
    w = PrintWorker()
    print(f"目标 MAC: {w.mac}")
    print()

    # ---- 1. 扫描 ----
    print("=== 1. 扫描（预期约 19 秒，之后必须回传 scan_done）===")
    w.scan_async()
    ev, dt, _ = drain_until(w, {"scan_done"})
    if ev is None:
        print("❌ 超时未收到 scan_done —— 界面会卡在「扫描中」")
        return
    print(f"✅ scan_done  ok={ev.get('ok')}  耗时 {dt:.1f}s")
    print(f"   设备: {ev.get('devices')}")
    print(f"   已缓存: {ev.get('cached')}")
    print()

    if not ev.get("ok") or not ev.get("devices"):
        print("❌ 没扫描到设备，后续测试跳过")
        return

    # ---- 2. 第一次打印测试页（应命中缓存，不再重扫）----
    print("=== 2. 打印测试页（缓存命中时不应出现 resolving_printer）===")
    w.print_test_page_async()
    ev2, dt2, seen2 = drain_until(w, {"test_page_done", "fatal"})
    if ev2 is None:
        print("❌ 超时未收到 test_page_done")
        return
    kinds = [e["kind"] for e in seen2]
    print(f"✅ test_page_done  ok={ev2.get('ok')}  耗时 {dt2:.1f}s")
    print(f"   事件序列: {kinds}")
    print(f"   走缓存: {ev2.get('cached')}")
    if "resolving_printer" in kinds:
        print("⚠️  仍触发了 resolving_printer（缓存没生效）")
    else:
        print("✅ 未触发 resolving_printer —— 缓存生效，省掉约 15 秒重扫")
    print()

    # ---- 3. 再打一次，确认稳定复用 ----
    print("=== 3. 再打一次测试页（验证缓存持续有效）===")
    w.print_test_page_async()
    ev3, dt3, seen3 = drain_until(w, {"test_page_done", "fatal"})
    if ev3:
        print(f"✅ test_page_done  ok={ev3.get('ok')}  耗时 {dt3:.1f}s  "
              f"事件序列={[e['kind'] for e in seen3]}")
    else:
        print("❌ 超时")
    print()
    print("结论：若三项均为 ✅，界面状态回显与缓存逻辑正常。")


if __name__ == "__main__":
    main()
