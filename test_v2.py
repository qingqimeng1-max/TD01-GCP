import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch, MagicMock
import app
from ui import CRAApp
from excel_reader import Issue
from template import load_all, builtin_templates, LabelTemplate
from label_render import render_label, _layout
from printer_worker import PrintWorker
import config


class VersionTwo(unittest.TestCase):
    def test_templates(self):
        templates = builtin_templates()
        self.assertEqual(len(templates), 4)
        for template in templates:
            copy = LabelTemplate.from_dict(template.to_dict())
            issue = Issue(subject="S0001", desc="核对资料" * 45)
            lines = _layout(issue, copy)
            self.assertFalse(any(line.text.startswith("｜") for line in lines))
            self.assertEqual(render_label(issue, False, copy)[0].width, 384)

    def test_old_and_broken_template(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            (root / "old.json").write_text('{"name":"old","rows":[{"kind":"text","text":"{desc}"}]}')
            (root / "broken.json").write_text("invalid")
            with patch("template.templates_dir", return_value=root):
                warnings = []
                items = load_all(warnings)
                self.assertEqual(items[-1].name, "old")
                self.assertIn("broken.json", warnings[0])
                self.assertEqual((root / "broken.json").read_text(), "invalid")

    def test_gui(self):
        gui = CRAApp()
        self.addCleanup(gui.destroy)
        gui.withdraw()
        gui._set_selection([Issue(desc="样例",source_row=2),Issue(desc="13800000000" * 1 + "资料" * 80, source_row=6)])
        gui._longest()
        self.assertEqual(gui._preview_offset,1)
        self.assertGreater(gui._heights[1], 300)
        gui._worker.mac = "TEST"
        with patch("ui.messagebox.askyesno",return_value=False) as prompt, patch.object(gui._worker,"start") as start:
            gui._on_start()
            prompt.assert_called_once()
            start.assert_not_called()
        gui._set_busy(True)
        self.assertTrue(gui._cmb_tpl.instate(["disabled"]))
        gui._set_busy(False)
        gui._worker._issues = gui._issues
        gui._clear_task()
        self.assertFalse(gui._worker._issues)
        self.assertFalse(gui._history)

    def test_model_selection(self):
        worker = PrintWorker()
        mock_device = MagicMock(model_key=config.MODEL_KEY)
        mock_device.profile.profile_key = "v5g_small_203"
        mock_device.transport_target.ble_endpoint.address = "AA:BB"
        with patch("printer_worker.BluetoothDiscovery") as discovery:
            from unittest.mock import AsyncMock
            discovery.return_value.scan_devices = AsyncMock(return_value=[mock_device])
            worker.scan_async().join(5)
        last = worker.drain_events()[-1]
        self.assertEqual(last["devices"][0][2], config.MODEL_KEY)
