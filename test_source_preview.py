"""原始資料預覽的串流、座標和大範圍空白驗收。"""
import tempfile
import threading
import time
import unittest
from pathlib import Path

from openpyxl import Workbook

from source_preview import sheet_batches


class SourcePreviewData(unittest.TestCase):
    def test_batches_stream_many_rows_and_sparse_columns(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "大量資料.xlsx"
            book = Workbook(write_only=True)
            sheet = book.create_sheet("資料")
            for row in range(1, 20001):
                sheet.append((row, "02", None, "=A1"))
            sheet.append([None] * 16383 + ["末欄"])
            book.save(path)
            book.close()
            count, batch_count = 0, 0
            start = time.monotonic()
            for rows, columns, batch in sheet_batches(path, "資料", threading.Event()):
                count += len(batch)
                batch_count += 1
                self.assertLessEqual(len(batch), 128)
                if 10000 in batch:
                    self.assertEqual(batch[10000], {1: "10000", 2: "02", 4: "=A1"})
                if 20001 in batch:
                    self.assertEqual(batch[20001], {16384: "末欄"})
            self.assertEqual((count, rows, columns), (20001, 20001, 16384))
            self.assertGreater(batch_count, 100)
            self.assertLess(time.monotonic() - start, 12)

    def test_cancelled_scan_closes_workbook(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "稀疏.xlsx"
            book = Workbook()
            book.active["XFD1048576"] = "末格"
            book.save(path)
            book.close()
            cancelled = threading.Event()
            batches = sheet_batches(path, "Sheet", cancelled)
            self.assertEqual(next(batches), (1048576, 16384, {}))
            cancelled.set()
            self.assertEqual(list(batches), [])
            path.unlink()
