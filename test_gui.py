import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook
from ui import CRAApp


class GuiAcceptance(unittest.TestCase):
    def test_failed_reimport_disables_old_print(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "valid.xlsx"
            book = Workbook()
            book.active.append(["问题描述"])
            book.active.append(["虚构资料"])
            book.save(path)
            app = CRAApp()
            self.addCleanup(app.destroy)
            app.withdraw()
            with patch("ui.filedialog.askopenfilename", return_value=str(path)):
                app._on_select_excel()
            self.assertEqual(len(app._issues), 1)
            with patch("ui.filedialog.askopenfilename", return_value=""):
                app._on_select_excel()
            self.assertEqual(len(app._issues), 1)
            app._busy = True
            with patch("ui.filedialog.askopenfilename") as chooser:
                app._on_select_excel()
                chooser.assert_not_called()
            app._busy = False
            with patch("ui.filedialog.askopenfilename", return_value=str(path.with_name("missing.xlsx"))):
                with patch("ui.messagebox.showerror") as error:
                    app._on_select_excel()
                    error.assert_called_once()
            self.assertEqual(app._issues, [])
            self.assertEqual(str(app._btn_start["state"]), "disabled")
