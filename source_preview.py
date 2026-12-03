"""唯讀工作表掃描與可捲動的原始資料預覽。"""
from __future__ import annotations

import queue
import re
import threading
import tkinter as tk
from bisect import bisect_right
from collections import OrderedDict
from tkinter import ttk

from openpyxl import load_workbook
from openpyxl.cell.read_only import ReadOnlyCell
from openpyxl.utils import get_column_letter

from excel_processor import MAX_COLUMN, MAX_ROW
from excel_reader import stored_rows


def _cell_text(sheet, cell):
    value = cell["value"]
    if cell["data_type"] == "n" and cell["style_id"]:
        number_format = ReadOnlyCell(sheet, **cell).number_format
        if re.fullmatch(r"0+", number_format) and int(value) == value:
            sign = "-" if value < 0 else ""
            return sign + str(abs(int(value))).zfill(len(number_format))
    if cell["data_type"] == "f" and not isinstance(value, str):
        return getattr(value, "text", None) or "（Excel 資料表公式）"
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    return str(value)


def sheet_batches(path, name, cancelled):
    """串流讀取實際存在的儲存格，避免展開大片空白區域。"""
    with path.open("rb") as stream:
        book = load_workbook(stream, read_only=True, data_only=False, keep_links=False)
        try:
            sheet = book[name]
            rows, columns = sheet.max_row or 0, sheet.max_column or 0
            yield rows, columns, {}
            with stored_rows(sheet) as stored:
                batch, size = {}, 0
                for row, cells in stored:
                    if cancelled.is_set():
                        return
                    rows = max(rows, row)
                    if cells:
                        columns = max(columns, max(cell["column"] for cell in cells))
                        values = {cell["column"]: _cell_text(sheet, cell)
                                  for cell in cells if cell["value"] is not None}
                        if values:
                            batch[row] = values
                            size += len(values)
                    if len(batch) >= 128 or size >= 4096:
                        yield rows, columns, batch
                        batch, size = {}, 0
                yield rows, columns, batch
        finally:
            book.close()


class SourcePreview(ttk.LabelFrame):
    ROW_HEIGHT = 25
    GUTTER = 56
    COLUMN_WIDTH = 108
    HEADER = 27

    def __init__(self, parent, on_select, on_context):
        super().__init__(parent, text="Excel 原始資料預覽", padding=7)
        self.rowconfigure(1, weight=1)
        self.columnconfigure(0, weight=1)
        self.on_select, self.on_context = on_select, on_context
        self.caption = tk.StringVar(self, value="請先匯入 Excel")
        ttk.Label(self, textvariable=self.caption).grid(row=0, column=0, sticky="w", pady=(0, 5))
        self.canvas = tk.Canvas(self, background="white", highlightthickness=0,
                                width=360, height=320, takefocus=True)
        self.canvas.grid(row=1, column=0, sticky="nsew")
        self.vertical = ttk.Scrollbar(self, orient="vertical", command=lambda *args: self.scroll("y", *args))
        self.horizontal = ttk.Scrollbar(self, orient="horizontal", command=lambda *args: self.scroll("x", *args))
        self.vertical.grid(row=1, column=1, sticky="ns")
        self.horizontal.grid(row=2, column=0, sticky="ew")

        self.coordinate = tk.StringVar(self, value="選取位置 —")
        ttk.Label(self, textvariable=self.coordinate).grid(row=3, column=0, sticky="w", pady=(7, 3))
        self.detail = tk.Text(self, height=3, wrap="word", state="disabled", width=1)
        self.detail.grid(row=4, column=0, sticky="ew")
        detail_scroll = ttk.Scrollbar(self, orient="vertical", command=self.detail.yview)
        detail_scroll.grid(row=4, column=1, sticky="ns")
        self.detail.configure(yscrollcommand=detail_scroll.set)
        self.menu = tk.Menu(self, tearoff=False)
        self.menu.add_command(label="複製", command=self.copy_cell)

        self.data = {}
        self._sheet_cache = OrderedDict()
        self._sheet_key = None
        self.widths = {}
        self.rows, self.columns = 20, 12
        self.x = self.y = 0
        self.selection = self.resizing = None
        self.request = None
        self.cancelled = None
        self.poll_id = self.draw_id = None
        self.canvas.bind("<Configure>", self.schedule_draw)
        self.canvas.bind("<Button-1>", self.click)
        self.canvas.bind("<B1-Motion>", self.resize_column)
        self.canvas.bind("<ButtonRelease-1>", self.end_resize)
        self.canvas.bind("<Motion>", self.set_cursor)
        self.canvas.bind("<Button-3>", self.context_menu)
        self.canvas.bind("<Control-c>", self.copy_cell)
        for sequence in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.canvas.bind(sequence, self.mousewheel)
        self.bind("<Destroy>", self.destroy_preview)

    def clear_cache(self):
        self._sheet_cache.clear()

    def show_sheet(self, path, name, verify_source):
        self.stop_loading()
        self.data = {}
        self._sheet_key = (path, name)
        cached = self._sheet_cache.get(self._sheet_key)
        self.widths.clear()
        self.rows, self.columns = 20, 12
        self.x = self.y = 0
        self.selection = self.resizing = None
        self.update_detail()
        self.caption.set(f"{name}　正在讀取…")
        self.schedule_draw()
        self.cancelled = cancelled = threading.Event()
        self.request = events = queue.Queue(maxsize=12)

        def publish(*message):
            while not cancelled.is_set():
                try:
                    events.put(message, timeout=0.05)
                    return
                except queue.Full:
                    continue

        def worker():
            try:
                verify_source()
                if cached is not None:
                    publish("batch", cached)
                else:
                    for rows, cols, data in sheet_batches(path, name, cancelled):
                        publish("batch", (rows, cols, data))
                if not cancelled.is_set():
                    verify_source()
                    publish("done", name)
            except Exception as exc:
                publish("error", str(exc))

        threading.Thread(target=worker, daemon=True).start()
        self.poll_id = self.after(25, self.poll_sheet)

    def stop_loading(self):
        if self.cancelled is not None:
            self.cancelled.set()
        if self.poll_id is not None:
            self.after_cancel(self.poll_id)
            self.poll_id = None
        self.request = None

    def destroy_preview(self, event):
        if event.widget is self:
            self.stop_loading()
            if self.draw_id is not None:
                self.after_cancel(self.draw_id)

    def poll_sheet(self):
        self.poll_id = None
        for _ in range(6):
            try:
                kind, data = self.request.get_nowait()
            except queue.Empty:
                break
            if kind == "batch":
                rows, columns, values = data
                self.rows = min(MAX_ROW, max(self.rows, rows))
                self.columns = min(MAX_COLUMN, max(self.columns, columns))
                self.data.update(values)
            else:
                self.request = None
                if kind == "done":
                    if len(self.data) <= 20000 and sum(map(len, self.data.values())) <= 100000:
                        self._sheet_cache[self._sheet_key] = (self.rows, self.columns, self.data)
                        self._sheet_cache.move_to_end(self._sheet_key)
                        if len(self._sheet_cache) > 2:
                            self._sheet_cache.popitem(last=False)
                    self.caption.set(data)
                else:
                    self._sheet_cache.pop(self._sheet_key, None)
                    self.data.clear()
                    self.selection = None
                    self.caption.set(f"無法讀取原始資料：{data}")
                break
        self.update_detail()
        self.schedule_draw()
        if self.request is not None:
            self.poll_id = self.after(25, self.poll_sheet)

    def column_start(self, column):
        return (column - 1) * self.COLUMN_WIDTH + sum(
            width - self.COLUMN_WIDTH for key, width in self.widths.items() if key < column
        )

    def column_at(self, x):
        if x >= self.column_start(self.columns + 1):
            return self.columns + 1
        return bisect_right(range(1, self.columns + 1), x, key=self.column_start)

    def dimensions(self, axis):
        if axis == "x":
            return self.column_start(self.columns + 1), max(1, self.canvas.winfo_width() - self.GUTTER)
        return self.rows * self.ROW_HEIGHT, max(1, self.canvas.winfo_height() - self.HEADER)

    def scroll(self, axis, command, amount, units=None):
        extent, viewport = self.dimensions(axis)
        if command == "moveto":
            position = round(float(amount) * extent)
        else:
            step = viewport * 0.9 if units == "pages" else (
                self.COLUMN_WIDTH if axis == "x" else self.ROW_HEIGHT
            )
            position = getattr(self, axis) + round(int(amount) * step)
        setattr(self, axis, max(0, min(position, extent - viewport)))
        self.schedule_draw()

    def mousewheel(self, event):
        delta = event.delta
        direction = (-1 if delta > 0 else 1) if delta else (-1 if event.num == 4 else 1)
        self.scroll("x" if event.state & 1 else "y", "scroll", direction * 3, "units")
        return "break"

    def schedule_draw(self, _event=None):
        if self.draw_id is None:
            self.draw_id = self.after_idle(self.draw)

    def draw(self):
        self.draw_id = None
        c = self.canvas
        width, height = c.winfo_width(), c.winfo_height()
        for axis, bar in (("x", self.horizontal), ("y", self.vertical)):
            extent, viewport = self.dimensions(axis)
            position = min(getattr(self, axis), max(0, extent - viewport))
            setattr(self, axis, position)
            bar.set(position / extent, min(1, (position + viewport) / extent))

        c.delete("grid")
        first_column = self.column_at(self.x)
        first_row = self.y // self.ROW_HEIGHT + 1
        last_row = min(self.rows, (self.y + max(0, height-self.HEADER)) // self.ROW_HEIGHT + 1)
        columns = []
        for column in range(first_column, self.columns + 1):
            left = self.GUTTER + self.column_start(column) - self.x
            if left >= width:
                break
            right = left + self.widths.get(column, self.COLUMN_WIDTH)
            columns.append((column, left, right))
        for row in range(first_row, last_row + 1):
            top = self.HEADER + (row - 1) * self.ROW_HEIGHT - self.y
            for column, left, right in columns:
                value = self.data.get(row, {}).get(column, "")
                selected = self.selection == (row, column)
                c.create_rectangle(left, top, right, top + self.ROW_HEIGHT,
                                   fill="#deedff" if selected else "white",
                                   outline="#2877bd" if selected else "#e3e8ed", tags="grid")
                if value:
                    # 儲存格只顯示單行摘要；下方可查看和複製完整內容。
                    limit = max(1, (right-left-10) // 8)
                    short = value[:limit].replace("\r", " ").replace("\n", " ").replace("\t", " ")
                    if len(value) > limit:
                        short = short[:-1] + "…"
                    c.create_text(left+5, top+self.ROW_HEIGHT/2, text=short, anchor="w",
                                  font="TkDefaultFont", tags="grid")
        header_bg = "#edf2f6"
        c.create_rectangle(0, 0, width, self.HEADER, fill=header_bg, outline="", tags="grid")
        c.create_rectangle(0, 0, self.GUTTER, height, fill=header_bg, outline="", tags="grid")
        for column, left, right in columns:
            c.create_rectangle(max(left, self.GUTTER), 0, right, self.HEADER,
                               fill=header_bg, outline="#d6dee6", tags="grid")
            c.create_text((max(left, self.GUTTER)+right)/2, self.HEADER/2, text=get_column_letter(column),
                          font="TkDefaultFont", tags="grid")
        for row in range(first_row, last_row + 1):
            top = self.HEADER + (row-1)*self.ROW_HEIGHT - self.y
            c.create_rectangle(0, max(top, self.HEADER), self.GUTTER, top+self.ROW_HEIGHT,
                               fill=header_bg, outline="#d6dee6", tags="grid")
            c.create_text(self.GUTTER-6, (max(top, self.HEADER)+top+self.ROW_HEIGHT)/2,
                          text=str(row), anchor="e", font="TkDefaultFont", tags="grid")

    def cell_at(self, event):
        if event.x < self.GUTTER or event.y < self.HEADER:
            return None
        column = self.column_at(event.x - self.GUTTER + self.x)
        row = (event.y - self.HEADER + self.y) // self.ROW_HEIGHT + 1
        if row <= self.rows and 1 <= column <= self.columns:
            return row, column
        return None

    def edge_at(self, event):
        if event.y >= self.HEADER or event.x < self.GUTTER:
            return None
        x = event.x - self.GUTTER + self.x
        column = self.column_at(x)
        if column > 1 and abs(x - self.column_start(column)) <= 5:
            return column - 1
        if column <= self.columns and self.column_start(column + 1) - x <= 5:
            return column
        return None

    def click(self, event):
        self.canvas.focus_set()
        column = self.edge_at(event)
        if column:
            self.resizing = (column, event.x, self.widths.get(column, self.COLUMN_WIDTH))
            return
        position = self.cell_at(event)
        if position:
            self.select(position)
            row, column = position
            self.on_select(f"{get_column_letter(column)}{row}")

    def select(self, position):
        self.selection = position
        self.update_detail()
        self.schedule_draw()

    def update_detail(self):
        if self.selection is None:
            label, value = "選取位置 —", ""
        else:
            row, column = self.selection
            label, value = f"選取位置 {get_column_letter(column)}{row}", self.data.get(row, {}).get(column, "")
        self.coordinate.set(label)
        if self.detail.get("1.0", "end-1c") != value:
            self.detail.configure(state="normal")
            self.detail.delete("1.0", "end")
            self.detail.insert("1.0", value)
            self.detail.configure(state="disabled")

    def context_menu(self, event):
        self.on_context()
        position = self.cell_at(event)
        if position:
            self.canvas.focus_set()
            self.select(position)
            self.menu.tk_popup(event.x_root, event.y_root)
        return "break"

    def copy_cell(self, _event=None):
        if self.selection is not None:
            row, column = self.selection
            self.clipboard_clear()
            self.clipboard_append(self.data.get(row, {}).get(column, ""))
        return "break"

    def set_cursor(self, event):
        self.canvas.configure(cursor="sb_h_double_arrow" if self.edge_at(event) else "")

    def resize_column(self, event):
        if self.resizing:
            column, start, width = self.resizing
            self.widths[column] = max(40, width + event.x - start)
            self.schedule_draw()

    def end_resize(self, _event):
        self.resizing = None
