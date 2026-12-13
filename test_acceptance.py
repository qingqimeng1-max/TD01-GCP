import hashlib
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
from excel_reader import ExcelReadError, read_issues, sheet_names
from label_render import render_label


class Acceptance(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.path = Path(temporary.name) / "虚构监查问题.xlsx"
        self.book = Workbook()
        self.sheet = self.book.active
        self.sheet.title = "整改"
        self.sheet.append(["现场清单"])
        self.sheet.append(["问题序号", "筛选号", "问题描述", "问题所在周期"])

    def test_visibility_order_counts_and_source_integrity(self):
        for i in range(86):
            self.sheet.append([i + 1, "0007", "核对虚构资料" if i < 84 else None, "C2D1"])
            if i < 51:
                self.sheet.row_dimensions[i + 3].hidden = True
        self.sheet.auto_filter.ref = "A2:D88"
        self.book.save(self.path)
        digest = hashlib.sha256(self.path.read_bytes()).digest()
        shown, notes = read_issues(self.path)
        all_rows, _ = read_issues(self.path, include_hidden=True)
        self.assertEqual((len(shown), len(all_rows)), (33, 84))
        self.assertEqual([row.source_row for row in shown], list(range(54, 87)))
        self.assertEqual((shown[0].subject, shown[0].visit), ("0007", "C2D1"))
        self.assertEqual(len(notes), 3)
        self.assertEqual(hashlib.sha256(self.path.read_bytes()).digest(), digest)

    def test_ambiguous_and_false_match(self):
        for headings in (["问题分类"], ["问题描述", "监查问题描述"]):
            ws = self.book.create_sheet()
            ws.append(headings)
            ws.append(["示例"])
            self.book.save(self.path)
            with self.assertRaises(ExcelReadError):
                read_issues(self.path, ws.title)

    def test_visible_sheet_formula_and_number_format(self):
        self.sheet.append([7, 5, "=1", ""])
        self.sheet.append([7, 5, "资料核对", ""])
        self.sheet["B4"].number_format = "0000"
        self.book.create_sheet("内部").sheet_state = "hidden"
        self.book.save(self.path)
        rows, notes = read_issues(self.path)
        self.assertEqual(sheet_names(self.path), ["整改"])
        self.assertEqual((rows[0].subject, rows[0].source_row), ("0005", 4))
        self.assertIn("公式缓存", notes[-1])

    def test_render_long_mixed_text(self):
        self.sheet.append([7, "0005", "核对资料 English " * 20, "C2D1"])
        self.book.save(self.path)
        rows, _ = read_issues(self.path)
        image, bits = render_label(rows[0])
        self.assertEqual(image.width, 384)
        self.assertGreater(image.height, 100)
        self.assertEqual(len(bits), image.width * image.height)


if __name__ == "__main__":
    unittest.main()
