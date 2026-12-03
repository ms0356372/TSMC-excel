"""COM 替身用於驗證可跨平台執行的輸出編排及 GUI 測試。"""
from contextlib import contextmanager
from copy import copy
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries


class SimulatedComError(Exception):
    pass


class SimulatedColumn:
    def __init__(self, sheet, column):
        self.dimension = sheet.column_dimensions[get_column_letter(column)]

    @property
    def ColumnWidth(self):
        return self.dimension.width

    @ColumnWidth.setter
    def ColumnWidth(self, value):
        self.dimension.width = value


class SimulatedRange:
    def __init__(self, worksheet, address, calls):
        self.sheet = worksheet
        self.address = address
        self.calls = calls
        self.left, self.first, self.right, self.last = range_boundaries(address)
        self.EntireColumn = self

    def Insert(self, *, Shift, CopyOrigin):
        self.calls.append(("insert", self.sheet.title, self.address, Shift, CopyOrigin))
        amount = self.right - self.left + 1
        for letter in sorted(self.sheet.column_dimensions, key=column_index_from_string, reverse=True):
            col = column_index_from_string(letter)
            if col >= self.left:
                moved = self.sheet.column_dimensions.pop(letter)
                moved.index = get_column_letter(col + amount)
                moved.min = (moved.min or col) + amount
                moved.max = (moved.max or col) + amount
                self.sheet.column_dimensions[moved.index] = moved
        self.sheet.insert_cols(self.left, amount)
        for row in range(1, self.sheet.max_row + 1):
            for column in range(self.left, self.right + 1):
                self.sheet.cell(row, column)._style = copy(self.sheet.cell(row, self.left - 1)._style)

    @property
    def cells(self):
        return [self.sheet.cell(row, self.left) for row in range(self.first, self.last + 1)]

    @property
    def NumberFormat(self):
        return self.cells[0].number_format

    @NumberFormat.setter
    def NumberFormat(self, value):
        for cell in self.cells:
            cell.number_format = value

    @property
    def HasFormula(self):
        return any(cell.data_type == "f" for cell in self.cells)

    @property
    def Value2(self):
        values = tuple((cell.value,) for cell in self.cells)
        return values[0][0] if len(values) == 1 else values

    @Value2.setter
    def Value2(self, values):
        if self.first == self.last:
            values = ((values,),)
        self.calls.append(("write", self.sheet.title, self.address, len(values)))
        for cell, (value,) in zip(self.cells, values, strict=True):
            assert value is None or (cell.number_format == "@" and value.startswith("'"))
            cell.value = None if value is None else value[1:]
            cell.data_type = "s"


class SimulatedExcel:
    def __init__(self, calls, *, fail_at=None, after_save=None):
        self.calls = calls
        self.fail_at = fail_at
        self.after_save = after_save
        self.Workbooks = SimpleNamespace(Open=self.open)
        self.Version = "模擬"
        self.book = None

    def fail(self, name):
        if self.fail_at == name:
            raise SimulatedComError(f"模擬 {name} 失敗")

    def open(self, path, **options):
        self.calls.append(("open", path, options, self.Visible, self.DisplayAlerts,
                           self.AutomationSecurity, self.EnableEvents))
        self.fail("open")
        self.book = load_workbook(path, keep_vba=Path(path).suffix.lower() == ".xlsm")
        return SimpleNamespace(Worksheets=SimpleNamespace(Item=self.worksheet), Close=self.close, SaveAs=self.save)

    def worksheet(self, name):
        worksheet = self.book[name]
        return SimpleNamespace(
            Columns=SimpleNamespace(Item=lambda index: SimulatedColumn(worksheet, index)),
            Range=lambda address: SimulatedRange(worksheet, address, self.calls),
        )

    def save(self, path, **options):
        self.calls.append(("save", Path(path), options))
        self.book.save(path)
        if self.after_save:
            self.after_save(Path(path))
        self.fail("save")

    def close(self, **options):
        self.calls.append(("close", options))
        self.book.close()
        if self.book.vba_archive is not None:
            self.book.vba_archive.close()
        self.fail("close")

    def Quit(self):
        self.calls.append(("quit",))
        self.fail("quit")


@contextmanager
def simulated_excel(*, fail_at=None, after_save=None):
    calls = []
    app = SimulatedExcel(calls, fail_at=fail_at, after_save=after_save)

    def dispatch(name):
        calls.append(("dispatch", name))
        app.fail("dispatch")
        return app

    com = SimpleNamespace(
        COINIT_APARTMENTTHREADED=2, com_error=SimulatedComError,
        CoInitializeEx=lambda mode: calls.append(("init", mode)),
        CoUninitialize=lambda: calls.append(("uninit",)),
    )
    client = SimpleNamespace(DispatchEx=dispatch)
    with patch("excel_com.sys", SimpleNamespace(platform="win32")), patch.dict(
        "sys.modules", {"pythoncom": com, "win32com": SimpleNamespace(client=client), "win32com.client": client}
    ):
        yield calls
