"""使用獨立的 Microsoft Excel COM 實例插欄及另存活頁簿。"""
from __future__ import annotations

import os
import sys
from collections import defaultdict
from contextlib import closing
from dataclasses import dataclass
from pathlib import Path
from uuid import uuid4
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

MAX_COLUMN = 16384
MAX_ROW = 1048576
BATCH_ROWS = 4096
SAVE_FORMATS = {".xlsx": 51, ".xlsm": 52}
XL_SHIFT_TO_RIGHT = -4161
XL_FORMAT_FROM_LEFT = 0
MSO_FORCE_DISABLE_MACROS = 3


class ExcelUnavailable(RuntimeError):
    """Windows 版 Microsoft Excel 無法用於自動輸出。"""


class ExcelApplication:
    """COM 的初始化、使用與釋放皆在呼叫端的同一執行緒。"""

    def __enter__(self):
        self.app = self.book = None
        self.com = None
        if sys.platform != "win32":
            raise ExcelUnavailable("輸出 Excel 需要 Windows 桌面版 Microsoft Excel。")
        try:
            import pythoncom
            from win32com.client import DispatchEx
        except ImportError as exc:
            raise ExcelUnavailable("Excel COM 元件無法載入，請確認已安裝 pywin32 或重新安裝本工具。") from exc
        try:
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        except pythoncom.com_error as exc:
            raise ExcelUnavailable("無法初始化 Excel COM 執行緒。") from exc
        self.com = pythoncom
        try:
            self.app = DispatchEx("Excel.Application")
            self.app.Visible = False
            self.app.DisplayAlerts = False
            self.app.AutomationSecurity = MSO_FORCE_DISABLE_MACROS
            self.app.EnableEvents = False
        except BaseException as exc:
            self.__exit__(type(exc), exc, exc.__traceback__)
            if isinstance(exc, pythoncom.com_error):
                raise ExcelUnavailable("無法啟動 Microsoft Excel。請安裝並啟用 Windows 桌面版 Excel。") from exc
            raise
        return self

    def __exit__(self, exc_type, exc, traceback):
        try:
            try:
                if self.book is not None:
                    self.book.Close(SaveChanges=False)
            finally:
                self.book = None
                try:
                    if self.app is not None:
                        self.app.Quit()
                finally:
                    self.app = None
                    if self.com is not None:
                        self.com.CoUninitialize()
                        self.com = None
        except Exception as cleanup_error:
            if exc is None:
                raise
            exc.add_note(f"釋放 Excel 資源時發生錯誤：{cleanup_error}")

    def open(self, source):
        self.book = self.app.Workbooks.Open(
            str(source), UpdateLinks=0, ReadOnly=True, Password="", WriteResPassword="",
            IgnoreReadOnlyRecommended=True, Notify=False, AddToMru=False, CorruptLoad=0,
        )

    def save_as(self, destination, file_format):
        self.book.SaveAs(str(destination), FileFormat=file_format, AddToMru=False)


@dataclass
class ResultColumn:
    insertion_column: int
    final_column: int
    first_row: int
    last_row: int
    values: dict[int, str]

    def batches(self):
        for start in range(self.first_row, self.last_row + 1, BATCH_ROWS):
            stop = min(start + BATCH_ROWS, self.last_row + 1)
            yield start, stop - 1, tuple(self.values.get(row) for row in range(start, stop))


def build_plan(jobs, validate_text):
    by_sheet = defaultdict(lambda: defaultdict(list))
    for scan, header, create_header in jobs:
        by_sheet[scan.sheet_name][scan.column].append((scan, header, create_header))

    plan = {}
    for name, groups in by_sheet.items():
        left_insertions = 0
        columns = {}
        for column, tasks in sorted(groups.items()):
            if column < 1 or column + left_insertions + len(tasks) > MAX_COLUMN:
                raise ValueError(f"工作表「{name}」的結果欄超出 Excel 欄位上限。")
            results = []
            for offset, (scan, header, create_header) in enumerate(tasks, 1):
                first = scan.start_row
                last = first + scan.total - 1
                if not 1 <= first <= MAX_ROW or last > MAX_ROW or not 0 <= scan.blank <= scan.total:
                    raise ValueError(f"工作表「{name}」的暫存資料範圍無效，請重新轉換。")
                values = {}
                seen = set()
                for entry in scan.entries:
                    if entry.error or entry.conversion is None:
                        raise ValueError("轉換含失敗資料，請先修正")
                    result = entry.conversion.result
                    validate_text(result)
                    for row in entry.rows:
                        if not first <= row <= last or row in seen:
                            raise ValueError(f"工作表「{name}」的暫存列號無效或重複，請重新轉換。")
                        seen.add(row)
                        if result:
                            values[row] = result
                if len(seen) != scan.total - scan.blank:
                    raise ValueError(f"工作表「{name}」的暫存資料筆數不符，請重新轉換。")
                if create_header and header and first > 1:
                    validate_text(header)
                    first -= 1
                    values[first] = header
                results.append(ResultColumn(column + offset, column + offset + left_insertions, first, last, values))
            columns[column] = results
            left_insertions += len(tasks)
        plan[name] = columns
    return plan


def _write_column(sheet, name, result):
    letter = get_column_letter(result.insertion_column)
    for first, last, values in result.batches():
        address = f"{letter}{first}:{letter}{last}"
        target = sheet.Range(address)
        try:
            target.NumberFormat = "@"
            # 使用 Excel 的文字前置字元，連以 = 或單引號開頭的字串也照原樣寫入。
            encoded = tuple(("'" + value if value is not None else None,) for value in values)
            target.Value2 = encoded if len(encoded) > 1 else encoded[0][0]
            stored = target.Value2
            actual = (stored,) if len(values) == 1 else tuple(row[0] for row in stored)
            if target.HasFormula is not False or actual != values:
                raise ValueError(f"工作表「{name}」的結果範圍 {address} 與預覽不符。")
        finally:
            del target


def _insert_results(book, plan):
    for name, groups in plan.items():
        sheet = book.Worksheets.Item(name)
        try:
            for column, results in reversed(tuple(groups.items())):
                try:
                    width = sheet.Columns.Item(column).ColumnWidth
                    start = get_column_letter(column + 1)
                    end = get_column_letter(column + len(results))
                    sheet.Range(f"{start}:{end}").EntireColumn.Insert(
                        Shift=XL_SHIFT_TO_RIGHT, CopyOrigin=XL_FORMAT_FROM_LEFT,
                    )
                    for result in results:
                        sheet.Columns.Item(result.insertion_column).ColumnWidth = width
                        _write_column(sheet, name, result)
                except Exception as exc:
                    source = get_column_letter(column)
                    raise ValueError(f"Excel 無法在工作表「{name}」的 {source} 欄右側輸出：{exc}") from exc
        finally:
            del sheet


def _workbook_flags(path):
    with ZipFile(path) as archive:
        manifest = ElementTree.fromstring(archive.read("[Content_Types].xml"))
        media_types = {node.get("ContentType", "").lower() for node in manifest}
        if any(kind.endswith(("macrosheet+xml", "intlmacrosheet+xml")) for kind in media_types):
            # AutomationSecurity 不涵蓋 Excel 4.0 巨集。
            raise ValueError("活頁簿包含 Excel 4.0 巨集工作表，無法保證在停用巨集的情況下開啟。")
        return "xl/vbaProject.bin" in archive.namelist(), media_types


def _verify_saved(path, plan, sheet_names, has_macros):
    saved_macros, media_types = _workbook_flags(path)
    expected_type = (
        "application/vnd.ms-excel.sheet.macroenabled.main+xml" if path.suffix.lower() == ".xlsm"
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
    )
    if saved_macros != has_macros or expected_type not in media_types:
        raise ValueError("暫存成品的活頁簿格式或 VBA 巨集與來源不符。")
    # 直接管理檔案，避免驗證例外的 traceback 延長唯讀 XML 串流的生命週期。
    with path.open("rb") as stream, closing(load_workbook(stream, read_only=True, data_only=False)) as book:
        if book.sheetnames != sheet_names:
            raise ValueError("暫存成品的工作表與來源不符。")
        for name, groups in plan.items():
            sheet = book[name]
            for results in groups.values():
                for result in results:
                    column = result.final_column
                    letter = get_column_letter(column)
                    verified = 0
                    with closing(sheet.iter_rows(min_row=result.first_row, max_row=result.last_row,
                                                 min_col=column, max_col=column)) as rows:
                        for row, (cell,) in enumerate(rows, result.first_row):
                            expected = result.values.get(row)
                            if cell.value != expected or (expected is not None and cell.data_type != "s"):
                                raise ValueError(f"暫存成品中工作表「{name}」的 {letter}{row} 與轉換預覽不符。")
                            verified += expected is not None
                    if verified != len(result.values):
                        raise ValueError(f"暫存成品中工作表「{name}」的 {letter} 欄缺少結果。")


def _version(path):
    try:
        stat = path.lstat()
    except FileNotFoundError:
        return None
    return stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns


def _validate_paths(source, destination):
    if source.resolve() == destination.resolve() or (destination.exists() and source.samefile(destination)):
        raise ValueError("輸出檔不可覆蓋原始 Excel")
    if destination.is_symlink() or (destination.exists() and not destination.is_file()):
        raise ValueError("請選擇一般檔案作為輸出位置。")


def publish_excel(source, destination, jobs, validate_text, verify_source=None):
    """先另存及驗證，再安全發布到使用者選擇的路徑。"""
    source, destination = source.absolute(), destination.absolute()
    _validate_paths(source, destination)
    source_version, destination_version = _version(source), _version(destination)
    if verify_source:
        verify_source()
    plan = build_plan(jobs, validate_text)
    has_macros, _ = _workbook_flags(source)
    with source.open("rb") as stream:
        original = load_workbook(stream, read_only=True)
        try:
            sheet_names = original.sheetnames
            if any(name not in [sheet.title for sheet in original.worksheets] for name in plan):
                raise ValueError("暫存任務指定的工作表已不存在，請重新轉換。")
        finally:
            original.close()
    destination.parent.mkdir(parents=True, exist_ok=True)
    staged = destination.with_name(f"~TSMC-{uuid4().hex}{destination.suffix}")
    try:
        with ExcelApplication() as excel:
            excel.open(source)
            _insert_results(excel.book, plan)
            excel.save_as(staged, SAVE_FORMATS[destination.suffix.lower()])
        _verify_saved(staged, plan, sheet_names, has_macros)
        if verify_source:
            verify_source()
        if _version(source) != source_version:
            raise ValueError("原始 Excel 已變更，請重新匯入後再轉換。")
        _validate_paths(source, destination)
        if _version(destination) != destination_version:
            raise ValueError("輸出檔案在處理期間已有變更，請重新確認後再執行。")
        if destination_version is not None:
            staged.replace(destination)
        elif os.name == "nt":
            staged.rename(destination)
        else:
            os.link(staged, destination)
    except BaseException as error:
        try:
            staged.unlink(missing_ok=True)
        except OSError as cleanup_error:
            error.add_note(f"無法清除暫存 Excel 檔案 {staged}：{cleanup_error}")
        raise
    else:
        staged.unlink(missing_ok=True)
