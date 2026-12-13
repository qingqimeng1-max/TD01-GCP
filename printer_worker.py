"""批量打印工作线程。

把 BLE 异步操作封装成线程安全的同步接口，UI 端只需要：
  - worker.start(issues)
  - worker.drain_events() 轮询
  - worker.decide_failure(choice)  应 worker 的"需要决策"事件
  - worker.cancel() / worker.wait()
"""

from __future__ import annotations

import asyncio
import queue
import sys
import threading
import time
from pathlib import Path
from typing import Any, Callable, Iterable

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from timiniprint.printing.settings import PrintSettings
from timiniprint.devices import PrinterCatalog
from timiniprint.printing.connected import connect_printer
from timiniprint.raster import PixelFormat, RasterBuffer, RasterSet
from timiniprint.transport.bluetooth import (
    BleakBluetoothConnector, BluetoothDiscovery,
)

import config
from excel_reader import Issue
from label_render import render_label, render_test_page

CHOICE_RETRY = "retry"
CHOICE_SKIP = "skip"
CHOICE_CONFIRMED = "confirmed"
CHOICE_PENDING = "pending"
CHOICE_ABORT = "abort"

Event = dict[str, Any]


class PrintWorker:
    """后台打印线程，事件通过 queue 推给 UI。"""

    def __init__(
        self,
        mac: str = config.PRINTER_MAC,
        density: int = config.DENSITY,
        gap_sec: float = config.GAP_SEC,
        tear_feed_count: int = config.TEAR_FEED_COUNT,
    ) -> None:
        self.mac = mac
        self.density = max(1, min(5, density))
        self.gap_sec = max(0.0, gap_sec)
        self.tear_feed_count = max(0, tear_feed_count)
        self._events: queue.Queue[Event] = queue.Queue()
        self._issues: list[Issue] = []
        self._thread: threading.Thread | None = None
        self._cancel = threading.Event()
        self._decision_lock = threading.Lock()
        self._decision_pending = False
        self._decision_event = threading.Event()
        self._decision_value = CHOICE_ABORT
        self._exited: tuple[bool, int, int, str] | None = None  # (ok, success, fail, reason)
        # 设备解析缓存：resolve_device 每次要全量扫描约 15 秒，解析一次后复用
        self._catalog: Any = None
        self._device: Any = None
        # 本次打印用的标签模板；None = 用系统默认模板
        self.template: Any = None

    # ---------- 设备解析（带缓存） ----------
    def _get_catalog(self) -> Any:
        if self._catalog is None:
            self._catalog = PrinterCatalog.load()
        return self._catalog

    def _forget_device(self) -> None:
        """连接失败时清缓存，下次强制重新扫描。"""
        self._device = None

    async def _resolve_device(self) -> Any:
        """解析 PD01。已缓存则直接复用，避免每次操作都重扫 15 秒。"""
        if self._device is not None:
            return self._device
        if not self.mac:
            raise RuntimeError("请先扫描并选择 PD01")
        self._emit("resolving_printer", mac=self.mac)
        try:
            device = await BluetoothDiscovery(self._get_catalog()).resolve_device(self.mac)
            if device.model_key != config.MODEL_KEY:
                raise RuntimeError("设备型号不匹配，请重新选择 PD01")
            self._device = device
        except Exception:
            self._device = None
            raise
        return self._device

    # ---------- 控制 ----------
    def start(self, issues: list[Issue]) -> None:
        if self._thread and self._thread.is_alive():
            raise RuntimeError("打印已在进行")
        self._issues = list(issues)
        self._cancel.clear()
        self._exited = None
        self._thread = threading.Thread(
            target=self._run, name="print-worker", daemon=True,
        )
        self._thread.start()

    def cancel(self) -> None:
        self._cancel.set()
        with self._decision_lock:
            if self._decision_pending:
                self._decision_value = CHOICE_ABORT
                self._decision_event.set()

    def wait(self, timeout: float | None = None) -> tuple[bool, int, int, str]:
        if self._thread:
            self._thread.join(timeout)
        return self._exited or (False, 0, 0, "未完成")

    def decide_failure(self, choice: str) -> None:
        with self._decision_lock:
            if not self._decision_pending:
                return
            self._decision_value = choice
            self._decision_event.set()

    def drain_events(self) -> list[Event]:
        out: list[Event] = []
        while True:
            try:
                out.append(self._events.get_nowait())
            except queue.Empty:
                break
        return out

    # ---------- 内部 ----------
    def _emit(self, kind: str, **kw: Any) -> None:
        ev = {"kind": kind}
        ev.update(kw)
        self._events.put(ev)

    def _await_decision(self, sig: str, err: str) -> str:
        with self._decision_lock:
            if self._cancel.is_set():
                return CHOICE_ABORT
            self._decision_pending = True
            self._decision_value = CHOICE_ABORT
            self._decision_event.clear()
        self._emit("needs_decision", sig=sig, err=err)
        self._decision_event.wait()
        with self._decision_lock:
            self._decision_pending = False
            return self._decision_value

    def _run(self) -> None:
        try:
            asyncio.run(self._async_main())
        except Exception as e:
            self._emit("fatal", err=str(e))
            self._exited = (False, 0, 0, f"异常：{e}")

    async def _async_main(self) -> None:
        self._emit("started", total=len(self._issues))
        try:
            device = await self._resolve_device()
        except Exception as e:
            self._forget_device()
            self._emit("connect_failed", stage="resolve", err=str(e))
            self._exited = (False, 0, 0, f"无法找到 PD01：{e}")
            self._emit("done", ok=False, success=0, fail=0, reason=str(e))
            return
        self._emit("printer_found", name=device.name)

        self._emit("connecting")
        t0 = time.time()
        try:
            printer = await connect_printer(
                device, BleakBluetoothConnector(), timeout=20.0,
            )
        except Exception as e:
            self._forget_device()
            self._emit("connect_failed", stage="connect", err=str(e))
            self._exited = (False, 0, 0, f"连接失败：{e}")
            self._emit("done", ok=False, success=0, fail=0, reason=str(e))
            return
        self._emit("connected", elapsed=round(time.time() - t0, 2))

        success = 0
        fail = 0
        total = len(self._issues)
        aborted = False
        try:
            for i, issue in enumerate(self._issues, 1):
                if self._cancel.is_set():
                    aborted = True
                    break
                sig = f"#{issue.seq}" if issue.seq else f"第{i}条"
                self._emit("item_started", index=i, total=total, sig=sig)

                result = "未执行"
                while not self._cancel.is_set():
                    sending = False
                    try:
                        img, pixels = render_label(issue, tmpl=self.template)
                        buf = RasterBuffer(
                            pixels=pixels, width=img.size[0], pixel_format=PixelFormat.BW1,
                        )
                        job = printer.raster_page_job(
                            RasterSet.from_single(buf), is_text=False, settings=PrintSettings(blackening=self.density),
                        )
                        if self._cancel.is_set():
                            break
                        sending = True
                        await printer.send_job(job)
                        if self.gap_sec > 0:
                            await asyncio.sleep(self.gap_sec)
                        for _ in range(self.tear_feed_count):
                            if self._cancel.is_set():
                                break
                            await printer.feed()
                        result = "已发送未核实"
                        success += 1
                        break
                    except Exception as exc:
                        result = "待核对" if sending else "失败"
                        reason = "可能已出纸，请先检查纸张。" if sending else "发送前失败。"
                        choice = self._await_decision(
                            sig=f"Excel 第 {issue.source_row} 行 {sig}",
                            err=f"{reason} {exc}",
                        )
                        if choice == CHOICE_RETRY and not self._cancel.is_set():
                            continue
                        if choice == CHOICE_CONFIRMED and sending:
                            result = "已确认出纸"
                            success += 1
                        else:
                            if choice == CHOICE_SKIP and not sending:
                                result = "已跳过"
                            fail += 1
                        aborted = choice == CHOICE_ABORT
                        break
                self._emit("item_result", row=issue.source_row, result=result)
                aborted = aborted or self._cancel.is_set()
                if aborted:
                    break
                self._emit("item_done", index=i, total=total, sig=sig, success=success, fail=fail)
        finally:
            try:
                await printer.disconnect()
                self._emit("disconnected")
            except Exception as e:
                self._emit("disconnect_error", err=str(e))

        ok = (not aborted) and fail == 0
        reason = "" if ok else ("用户取消" if aborted else f"失败 {fail} 条")
        self._exited = (ok, success, fail, reason)
        self._emit("done", ok=ok, success=success, fail=fail, reason=reason)

    # ---------- 独立动作（不走批量流程） ----------
    async def _print_oneshot(self, pixels: list[int], width: int) -> None:
        # 复用已解析的设备，避免每次测试页都重扫 15 秒
        device = await self._resolve_device()
        try:
            printer = await connect_printer(
                device, BleakBluetoothConnector(), timeout=20.0,
            )
        except Exception as e:
            self._forget_device()
            raise RuntimeError(f"连接失败：{e}") from e
        try:
            buf = RasterBuffer(pixels=pixels, width=width, pixel_format=PixelFormat.BW1)
            job = printer.raster_page_job(RasterSet.from_single(buf), is_text=False, settings=PrintSettings(blackening=self.density))
            await printer.send_job(job)
            await asyncio.sleep(3.0)
        finally:
            try:
                await printer.disconnect()
            except Exception:
                pass

    def print_test_page_async(self) -> threading.Thread:
        """打印测试页。一次连接、独立完成、不与批量流程冲突。"""
        def _go():
            try:
                img, pixels = render_test_page()
                asyncio.run(self._print_oneshot(pixels, img.size[0]))
                self._emit("test_page_done", ok=True, cached=self._device is not None)
            except Exception as e:
                self._forget_device()
                self._emit("test_page_done", ok=False, err=f"{type(e).__name__}: {e}")
        t = threading.Thread(target=_go, daemon=True)
        t.start()
        return t

    def feed_only_async(self, count: int) -> threading.Thread:
        def _go():
            async def _do():
                device = await self._resolve_device()
                try:
                    printer = await connect_printer(
                        device, BleakBluetoothConnector(), timeout=20.0,
                    )
                except Exception as e:
                    self._forget_device()
                    raise RuntimeError(f"连接失败：{e}") from e
                try:
                    for _ in range(count):
                        await printer.feed()
                finally:
                    try: await printer.disconnect()
                    except Exception: pass
            try:
                asyncio.run(_do())
                self._emit("feed_done", count=count, ok=True, cached=self._device is not None)
            except Exception as e:
                self._forget_device()
                self._emit("feed_done", count=count, ok=False, err=f"{type(e).__name__}: {e}")
        t = threading.Thread(target=_go, daemon=True)
        t.start()
        return t

    def scan_async(self) -> threading.Thread:
        """扫描附近支持的打印机。

        注意：必须同时扫 Classic + BLE。实测 PD01 只被 Classic 扫描路径发现，
        设 include_classic=False 会导致 found=0，尽管它本身打印走 BLE。
        代价是完整扫描约 19 秒（不是 timeout 参数决定的）。
        """
        def _go():
            async def _do():
                self._emit("scan_started")
                discovery = BluetoothDiscovery(self._get_catalog())
                devices = await discovery.scan_devices(timeout=8.0)
                rows = []
                for d in devices:
                    addr = ""
                    if d.transport_target is not None:
                        for ep in (d.transport_target.ble_endpoint,
                                   d.transport_target.classic_endpoint):
                            if ep is not None and ep.address:
                                addr = ep.address
                                break
                    rows.append((d.name, addr, d.model_key))
                    # 扫描到的设备直接缓存，后续打印/测试页省掉 15 秒重扫
                    if d.model_key == config.MODEL_KEY and addr and addr.lower() == self.mac.lower():
                        self._device = d
                self._emit("scan_done", ok=True, devices=rows,
                           cached=self._device is not None)
            try:
                asyncio.run(_do())
            except Exception as e:
                # 兜底：任何异常都必须回传事件，否则界面会一直卡在"扫描中"
                self._emit("scan_done", ok=False, err=f"{type(e).__name__}: {e}")
        t = threading.Thread(target=_go, daemon=True)
        t.start()
        return t

