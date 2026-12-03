"""以 openpyxl 的唯讀解析器串流既有儲存格及實際列號。"""
from contextlib import closing, contextmanager

from openpyxl.worksheet._reader import WorkSheetParser


@contextmanager
def stored_rows(sheet):
    book = sheet.parent
    with sheet._get_source() as stream:
        parser = WorkSheetParser(
            stream, sheet._shared_strings, epoch=book.epoch,
            date_formats=book._date_formats, timedelta_formats=book._timedelta_formats,
        )
        with closing(parser.parse()) as rows:
            yield rows
