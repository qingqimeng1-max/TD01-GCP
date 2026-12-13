import unittest
from unittest.mock import AsyncMock, MagicMock, patch

from excel_reader import Issue
from printer_worker import PrintWorker, CHOICE_SKIP, CHOICE_CONFIRMED


class WorkerAcceptance(unittest.IsolatedAsyncioTestCase):
    async def run_batch(self, *, send_error=None, feed_error=None, choice=CHOICE_SKIP, cancel=False):
        worker = PrintWorker(mac="TEST", density=4, gap_sec=0, tear_feed_count=1)
        worker._issues = [Issue(desc="虚构资料", source_row=3), Issue(desc="第二条", source_row=4)]
        worker._resolve_device = AsyncMock(return_value=MagicMock(name="device"))
        worker._await_decision = MagicMock(return_value=choice)
        printer = MagicMock()
        printer.disconnect = AsyncMock()
        printer.feed = AsyncMock(side_effect=feed_error)
        printer.send_job = AsyncMock(side_effect=send_error)
        if cancel:
            printer.send_job.side_effect = lambda _job: worker.cancel()

        with patch("printer_worker.connect_printer", AsyncMock(return_value=printer)):
            await worker._async_main()
        if printer.raster_page_job.called:
            self.assertEqual(printer.raster_page_job.call_args.kwargs["settings"].blackening, worker.density)
        results = [ev["result"] for ev in worker.drain_events() if ev["kind"] == "item_result"]
        return results, printer.send_job.await_count

    async def test_success_means_sent(self):
        self.assertEqual(await self.run_batch(), (["已发送未核实"] * 2, 2))

    async def test_ambiguous_feed_failure_does_not_resend(self):
        self.assertEqual(await self.run_batch(feed_error=OSError("feed")), (["待核对"] * 2, 2))

    async def test_confirm_output_after_error(self):
        self.assertEqual(await self.run_batch(send_error=OSError("link"), choice=CHOICE_CONFIRMED),
                         (["已确认出纸"] * 2, 2))

    async def test_cancel_does_not_send_next_item(self):
        self.assertEqual(await self.run_batch(cancel=True), (["已发送未核实"], 1))
