"""使用獨立的 Microsoft Excel COM 實例插欄及另存活頁簿。"""
from __future__ import annotations

import os
import sys
from bisect import bisect_left
from collections import defaultdict
from contextlib import closing
from dataclasses import dataclass
from pathlib import Path
from uuid import uuid4
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.formula.tokenizer import Tokenizer, TokenizerError
from openpyxl.utils import get_column_letter, range_boundaries

from excel_reader import stored_rows

MAX_COLUMN = 16384
MAX_ROW = 1048576
BATCH_ROWS = 4096
INSERT_RIGHT = "insert_right"
REPLACE_SOURCE = "replace_source"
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
    column: int
    final_column: int
    first_row: int
    last_row: int
    values: dict[int, str | None]
    replace: bool

    def batches(self):
        if self.replace:
            # 僅寫入連續的目標列；間隔中的原有儲存格完全不碰。
            ordered = sorted(self.values)
            index = 0
            while index < len(ordered):
                start = index
                index += 1
                while (index < len(ordered) and index - start < BATCH_ROWS
                       and ordered[index] == ordered[index - 1] + 1):
                    index += 1
                rows = ordered[start:index]
                yield rows[0], rows[-1], tuple(self.values[row] for row in rows)
        else:
            for start in range(self.first_row, self.last_row + 1, BATCH_ROWS):
                stop = min(start + BATCH_ROWS, self.last_row + 1)
                yield start, stop - 1, tuple(self.values.get(row) for row in range(start, stop))


@dataclass
class SheetPlan:
    replacements: list[ResultColumn]
    insertions: dict[int, list[ResultColumn]]

    def results(self):
        yield from self.replacements
        for columns in self.insertions.values():
            yield from columns


def _result_column(scan, header, create_header, column, final_column, replace, validate_text):
    first = scan.start_row
    last = first + scan.total - 1
    if not 1 <= first <= MAX_ROW or last > MAX_ROW or not 0 <= scan.blank <= scan.total:
        raise ValueError(f"工作表「{scan.sheet_name}」的暫存資料範圍無效，請重新轉換。")
    values = {}
    for entry in scan.entries:
        if entry.error or entry.conversion is None:
            raise ValueError("轉換含失敗資料，請先修正")
        result = entry.conversion.result
        validate_text(result)
        for row in entry.rows:
            if not first <= row <= last or row in values:
                raise ValueError(f"工作表「{scan.sheet_name}」的暫存列號無效或重複，請重新轉換。")
            values[row] = result or None
    if len(values) != scan.total - scan.blank:
        raise ValueError(f"工作表「{scan.sheet_name}」的暫存資料筆數不符，請重新轉換。")
    if create_header and header and first > 1:
        validate_text(header)
        first -= 1
        values[first] = header
    return ResultColumn(column, final_column, first, last, values, replace)


def build_plan(jobs, validate_text):
    by_sheet = defaultdict(lambda: defaultdict(list))
    for scan, header, create_header, *mode in jobs:
        write_mode = mode[0] if mode else INSERT_RIGHT
        if write_mode not in (INSERT_RIGHT, REPLACE_SOURCE):
            raise ValueError("結果寫入方式無效")
        by_sheet[scan.sheet_name][scan.column].append((scan, header, create_header, write_mode))

    plan = {}
    for name, groups in by_sheet.items():
        left_insertions = 0
        sheet = plan[name] = SheetPlan([], {})
        for column, tasks in sorted(groups.items()):
            new_count = sum(mode == INSERT_RIGHT for _, _, _, mode in tasks)
            if column < 1 or column + left_insertions + new_count > MAX_COLUMN:
                raise ValueError(f"工作表「{name}」的結果欄超出 Excel 欄位上限。")
            new_columns, replacements = [], []
            for scan, header, create_header, mode in tasks:
                replace = mode == REPLACE_SOURCE
                offset = 0 if replace else len(new_columns) + 1
                result = _result_column(scan, header, create_header, column + offset,
                                        column + left_insertions + offset, replace, validate_text)
                (replacements if replace else new_columns).append(result)
            last_row = 0
            for result in sorted(replacements, key=lambda item: item.first_row):
                if result.first_row <= result.last_row:
                    if result.first_row <= last_row:
                        address = f"{get_column_letter(column)}{result.first_row}"
                        raise ValueError(f"工作表「{name}」的 {address} 有重疊的取代範圍或標題寫入衝突。")
                    last_row = result.last_row
                sheet.replacements.append(result)
            if new_columns:
                sheet.insertions[column] = new_columns
            left_insertions += new_count
    return plan


def _write_column(sheet, name, result):
    letter = get_column_letter(result.column)
    for first, last, values in result.batches():
        address = f"{letter}{first}:{letter}{last}"
        target = sheet.Range(address)
        try:
            if result.replace:
                if target.MergeCells is not False:
                    raise ValueError(f"工作表「{name}」的 {address} 含合併儲存格，無法安全取代。")
            else:
                target.NumberFormat = "@"
            # Excel 的文字前置字元可保留前導零或等號，同時讓取代保有原格式。
            encoded = tuple(("'" + value if value is not None else None,) for value in values)
            target.Value2 = encoded if len(encoded) > 1 else encoded[0][0]
        finally:
            del target


def _write_results(book, plan):
    for replacing in (True, False):
        for name, group in plan.items():
            if not (group.replacements if replacing else group.insertions):
                continue
            sheet = book.Worksheets.Item(name)
            try:
                if replacing:
                    for result in group.replacements:
                        _write_column(sheet, name, result)
                    continue
                for column, results in reversed(tuple(group.insertions.items())):
                    width = sheet.Columns.Item(column).ColumnWidth
                    start = get_column_letter(column + 1)
                    end = get_column_letter(column + len(results))
                    sheet.Range(f"{start}:{end}").EntireColumn.Insert(
                        Shift=XL_SHIFT_TO_RIGHT, CopyOrigin=XL_FORMAT_FROM_LEFT,
                    )
                    for result in results:
                        sheet.Columns.Item(result.column).ColumnWidth = width
                        _write_column(sheet, name, result)
            except Exception as exc:
                raise ValueError(f"Excel 無法寫入工作表「{name}」：{exc}") from exc
            finally:
                del sheet


def formula_warnings(path, plan):
    """確認實際被寫入的公式及可辨識的 A1 參照，供輸出前提示。"""
    replacements = {}
    for name, group in plan.items():
        columns = defaultdict(set)
        for result in group.replacements:
            columns[result.column].update(result.values)
        replacements[name.casefold()] = {column: sorted(rows) for column, rows in columns.items() if rows}
    insertions = {name.casefold(): tuple(group.insertions) for name, group in plan.items()}

    replaced, affected = [], []
    with path.open("rb") as stream, closing(load_workbook(
        stream, read_only=True, data_only=False, keep_links=False,
    )) as book:
        for sheet in book.worksheets:
            scope = sheet.title.casefold()
            with stored_rows(sheet) as rows:
                for row, cells in rows:
                    for cell in cells:
                        if cell["data_type"] != "f":
                            continue
                        col = cell["column"]
                        address = f"{sheet.title}!{get_column_letter(col)}{row}"
                        target_rows = replacements.get(scope, {}).get(col, ())
                        index = bisect_left(target_rows, row)
                        if index < len(target_rows) and target_rows[index] == row:
                            if len(replaced) < 5:
                                replaced.append(address)
                        elif len(affected) < 5 and _formula_affected(
                            cell["value"], scope, replacements, insertions,
                        ):
                            affected.append(address)
    return replaced, affected


def _formula_affected(formula, sheet, replacements, insertions):
    formula = formula if isinstance(formula, str) else getattr(formula, "text", "")
    if not formula:
        return False
    try:
        tokens = Tokenizer(formula).items
    except TokenizerError:
        return False
    for token in tokens:
        if token.type != "OPERAND" or token.subtype != "RANGE":
            continue
        prefix, bang, address = token.value.rpartition("!")
        scope = prefix.strip("'").replace("''", "'").casefold() if bang else sheet
        if scope not in replacements:
            continue
        try:
            left, top, right, bottom = range_boundaries(address)
        except ValueError:
            continue
        if ":" not in address and (left is None or top is None):
            continue  # 定義名稱可能看起來像欄名。
        left, right = left or 1, right or MAX_COLUMN
        top, bottom = top or 1, bottom or MAX_ROW
        if any(left <= column < right for column in insertions[scope]):
            return True
        if any(left <= col <= right and (index := bisect_left(rows, top)) < len(rows)
               and rows[index] <= bottom for col, rows in replacements[scope].items()):
            return True
    return False


def _workbook_flags(path):
    with ZipFile(path) as archive:
        manifest = ElementTree.fromstring(archive.read("[Content_Types].xml"))
        media_types = {node.get("ContentType", "").lower() for node in manifest}
        if any(kind.endswith(("macrosheet+xml", "intlmacrosheet+xml")) for kind in media_types):
            # AutomationSecurity 不涵蓋 Excel 4.0 巨集。
            raise ValueError("活頁簿包含 Excel 4.0 巨集工作表，無法保證在停用巨集的情況下開啟。")
        return "xl/vbaProject.bin" in archive.namelist()


def _verify_saved(path, plan, sheet_names, has_macros):
    saved_macros = _workbook_flags(path)
    if saved_macros != has_macros:
        raise ValueError("暫存成品的 VBA 巨集與來源不符。")
    # 直接管理檔案，避免錯誤 traceback 延長唯讀 XML 串流的生命週期。
    with path.open("rb") as stream, closing(load_workbook(
        stream, read_only=True, data_only=False, keep_links=False,
    )) as book:
        if book.sheetnames != sheet_names:
            raise ValueError("暫存成品的工作表與來源不符。")
        for name, group in plan.items():
            columns = defaultdict(list)
            remaining = {}
            for result in group.results():
                column = result.final_column
                columns[column].append(result)
                remaining.update(((row, column), value) for row, value in result.values.items() if value is not None)
            with stored_rows(book[name]) as rows:
                for row, cells in rows:
                    for cell in cells:
                        column = cell["column"]
                        for result in columns.get(column, ()):
                            if not result.first_row <= row <= result.last_row:
                                continue
                            if result.replace and row not in result.values:
                                continue
                            expected = result.values.get(row)
                            if (cell["value"] != expected
                                    or (expected is not None and cell["data_type"] != "s")):
                                address = f"{get_column_letter(column)}{row}"
                                raise ValueError(f"暫存成品中工作表「{name}」的 {address} 與轉換預覽不符。")
                            remaining.pop((row, column), None)
            if remaining:
                row, column = next(iter(remaining))
                address = f"{get_column_letter(column)}{row}"
                raise ValueError(f"暫存成品中工作表「{name}」的 {address} 缺少結果。")


def file_version(path):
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


def publish_excel(source, destination, jobs, validate_text, verify_source=None, *,
                  plan=None, expected_destination=...):
    """先另存及驗證，再安全發布到使用者選擇的路徑。"""
    source, destination = source.absolute(), destination.absolute()
    _validate_paths(source, destination)
    source_version, destination_version = file_version(source), file_version(destination)
    if expected_destination is not ... and destination_version != expected_destination:
        raise ValueError("輸出檔案在確認後已有變更，請重新確認後再執行。")
    if verify_source:
        verify_source()
    if plan is None:
        plan = build_plan(jobs, validate_text)
    has_macros = _workbook_flags(source)
    with source.open("rb") as stream:
        original = load_workbook(stream, read_only=True, keep_links=False)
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
            _write_results(excel.book, plan)
            excel.save_as(staged, SAVE_FORMATS[destination.suffix.lower()])
        _verify_saved(staged, plan, sheet_names, has_macros)
        if verify_source:
            verify_source()
        if file_version(source) != source_version:
            raise ValueError("原始 Excel 已變更，請重新匯入後再轉換。")
        _validate_paths(source, destination)
        if file_version(destination) != destination_version:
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
