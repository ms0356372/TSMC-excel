"""可排序的完整預覽及實際辨識明細。"""
from __future__ import annotations

import csv
import io
import tkinter as tk
from tkinter import ttk
from config_manager import WRITE_MODE_LABELS

from openpyxl.utils import get_column_letter


def scroll_table(parent, columns, *, height=8):
    frame = ttk.Frame(parent)
    frame.columnconfigure(0, weight=1)
    frame.rowconfigure(0, weight=1)
    tree = ttk.Treeview(frame, columns=[key for key, _, _ in columns],
                        show="headings", selectmode="browse", height=height)
    vertical = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    horizontal = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
    tree.grid(row=0, column=0, sticky="nsew")
    vertical.grid(row=0, column=1, sticky="ns")
    horizontal.grid(row=1, column=0, sticky="ew")
    for key, label, width in columns:
        tree.heading(key, text=label)
        tree.column(key, width=width, minwidth=45, stretch=False)
    return frame, tree


def scroll_text(parent, text, *, wrap="word"):
    frame = ttk.Frame(parent)
    frame.pack(fill="both", expand=True, padx=10, pady=8)
    widget = tk.Text(frame, wrap=wrap, padx=10, pady=10)
    bar = ttk.Scrollbar(frame, orient="vertical", command=widget.yview)
    widget.configure(yscrollcommand=bar.set)
    bar.pack(side="right", fill="y")
    widget.pack(fill="both", expand=True)
    widget.insert("1.0", text)
    widget.configure(state="disabled")


class StatisticsTable:
    def __init__(self, parent, columns, *, percentage_column=None):
        self.columns = columns
        self.percentage_column = percentage_column
        self.rows = []
        self.footer = None
        self.sort_column = None
        self.reverse = False
        self.render_id = None
        frame, self.tree = scroll_table(parent, columns)
        frame.pack(fill="both", expand=True, pady=(3, 6))
        for index, (key, _, _) in enumerate(columns):
            self.tree.heading(key, command=lambda index=index: self.sort(index))
        self.tree.bind("<Control-c>", lambda event: self.copy())
        buttons = ttk.Frame(parent)
        buttons.pack(fill="x")
        ttk.Button(buttons, text="複製選取", command=self.copy).pack(side="left", padx=(0, 5))
        ttk.Button(buttons, text="複製全部統計", command=lambda: self.copy(all_rows=True)).pack(side="left")

    def set_rows(self, rows=(), footer=None):
        self.rows = list(rows)
        self.footer = footer
        self.redraw()

    def sort(self, column):
        self.reverse = not self.reverse if column == self.sort_column else False
        self.sort_column = column
        self.redraw()

    def redraw(self):
        if self.render_id is not None:
            self.tree.after_cancel(self.render_id)
        self.tree.delete(*self.tree.get_children())
        if self.sort_column is not None:
            self.rows.sort(key=lambda row: row[self.sort_column], reverse=self.reverse)
        self.render_batch(0)

    def render_batch(self, start):
        self.render_id = None
        for index, row in enumerate(self.rows[start:start + 250], start):
            self.tree.insert("", "end", iid=str(index), values=self.formatted(row))
        if start + 250 < len(self.rows):
            self.render_id = self.tree.after(1, self.render_batch, start + 250)

    def formatted(self, row):
        if self.percentage_column is None:
            return row
        return tuple(
            f"{value * 100:.2f}".rstrip("0").rstrip(".") + "%" if index == self.percentage_column else value
            for index, value in enumerate(row)
        )

    def copy(self, *, all_rows=False):
        buffer = io.StringIO(newline="")
        writer = csv.writer(buffer, delimiter="\t", lineterminator="\r\n")
        if all_rows:
            writer.writerow(label for _, label, _ in self.columns)
            writer.writerows(self.formatted(row) for row in self.rows)
            if self.footer is not None:
                writer.writerow(self.formatted(self.footer))
        else:
            selected = self.tree.selection()
            if not selected:
                return "break"
            writer.writerow(self.formatted(self.rows[int(selected[0])]))
        self.tree.clipboard_clear()
        self.tree.clipboard_append(buffer.getvalue())
        return "break"


class PreviewWindow:
    COLUMNS = (
        ("raw", "原始內容", 310), ("result", "轉換結果", 310),
        ("count", "出現筆數", 90), ("status", "狀態", 125),
        ("ignored", "忽略內容", 180),
    )
    BASE_FILTERS = ("全部", "正常", "待確認", "轉換失敗")

    def __init__(self, root, refresh, on_close):
        self.window = tk.Toplevel(root)
        self.window.title("完整資料預覽")
        self.window.geometry("940x590")
        self.window.minsize(610, 340)
        self.refresh = refresh
        self.on_close = on_close
        self.window.protocol("WM_DELETE_WINDOW", self.close)
        self.summary = tk.StringVar(self.window)
        self.search_raw = tk.StringVar(self.window)
        self.search_result = tk.StringVar(self.window)
        self.filter = tk.StringVar(self.window, value="全部")
        self.scan = self.settings = self.detail = None
        self.sort_key = None
        self.reverse = False
        self.render_id = None

        ttk.Label(self.window, textvariable=self.summary, justify="left").pack(anchor="w", padx=10, pady=8)
        self.tabs = ttk.Notebook(self.window)
        self.tabs.pack(fill="both", expand=True, padx=10, pady=(0, 8))
        detail_tab, value_tab, ignored_tab = (ttk.Frame(self.tabs, padding=8) for _ in range(3))
        for tab, label in ((detail_tab, "轉換明細"), (value_tab, "轉換值統計"), (ignored_tab, "忽略內容統計")):
            self.tabs.add(tab, text=label)
        filters = ttk.Frame(detail_tab)
        filters.pack(fill="x")
        for index, (label, variable) in enumerate((
            ("搜尋原始內容", self.search_raw), ("搜尋轉換結果", self.search_result),
        )):
            ttk.Label(filters, text=label).grid(row=0, column=index * 2, sticky="w")
            ttk.Entry(filters, textvariable=variable, width=15).grid(
                row=0, column=index * 2 + 1, sticky="ew", padx=(5, 12))
            filters.columnconfigure(index * 2 + 1, weight=1)
        self.filter_combo = ttk.Combobox(filters, textvariable=self.filter, state="readonly",
                                         width=12, values=self.BASE_FILTERS)
        self.filter_combo.grid(row=0, column=4)
        frame, self.tree = scroll_table(detail_tab, self.COLUMNS)
        frame.pack(fill="both", expand=True, pady=(8, 0))
        self._set_ignore_display(False)
        self.tree.tag_configure("warning", background="#fff1ba", foreground="#392c00")
        self.tree.tag_configure("error", background="#ffd9d9", foreground="#680909")
        self.tree.bind("<Double-1>", self.open_detail)
        for key, _, _ in self.COLUMNS:
            self.tree.heading(key, command=lambda key=key: self.sort(key))
        self.append_summary = tk.StringVar(self.window)
        ttk.Label(value_tab, textvariable=self.append_summary).pack(anchor="w")
        self.value_table = StatisticsTable(value_tab, (
            ("codes", "原始值", 170), ("result", "轉換值", 305), ("count", "出現數量", 100),
            ("cells", "影響儲存格數", 130), ("share", "占比", 80),
        ), percentage_column=4)
        self.ignored_table = StatisticsTable(ignored_tab, (
            ("text", "忽略字串", 320), ("count", "出現次數", 110), ("cells", "影響儲存格數", 140),
        ))
        footer = ttk.Frame(self.window, padding=(10, 0, 10, 8))
        footer.pack(fill="x")
        ttk.Button(footer, text="重新預覽", command=lambda: self.refresh(self)).pack(side="left")
        ttk.Button(footer, text="關閉", command=self.close).pack(side="right")
        for variable in (self.search_raw, self.search_result, self.filter):
            variable.trace_add("write", self.schedule_render)

    def close(self):
        self.invalidate("")
        self.on_close(self)
        self.window.destroy()

    def invalidate(self, message="設定已變更，請按「重新預覽」。"):
        self.scan = self.settings = None
        if self.detail is not None:
            self.detail.destroy()
            self.detail = None
        if self.render_id is not None:
            self.window.after_cancel(self.render_id)
            self.render_id = None
        self.tree.delete(*self.tree.get_children())
        self.value_table.set_rows()
        self.ignored_table.set_rows()
        self.append_summary.set("")
        self.summary.set(message)

    def _set_ignore_display(self, enabled):
        columns = ("raw", "result", "ignored", "count", "status") if enabled else ("raw", "result", "count", "status")
        filters = self.BASE_FILTERS + ("含忽略內容",) if enabled else self.BASE_FILTERS
        self.tree.configure(displaycolumns=columns)
        self.filter_combo.configure(values=filters)
        if self.filter.get() not in filters:
            self.filter.set("全部")
        if not enabled and self.sort_key == "ignored":
            self.sort_key, self.reverse = None, False

    def show(self, scan, settings):
        self.scan, self.settings = scan, settings
        self._set_ignore_display(settings["unknown_behavior"] == "ignore")
        failed = scan.count("轉換失敗")
        normal = scan.count("正常")
        unknown = scan.total - scan.blank - failed - normal
        self.summary.set(
            f"工作表 {scan.sheet_name}　開始儲存格 {settings['start_cell']}　掃描 {scan.total:,} 格"
            f"　不同原始內容 {len(scan.entries):,} 種\n"
            f"結果寫入方式 {WRITE_MODE_LABELS[settings['write_mode']]}\n"
            f"空白 {scan.blank:,}　正常 {normal:,}　含未知字串／無符合規則 {unknown:,}　轉換失敗 {failed:,}"
        )
        statistics = scan.statistics
        nonblank = scan.total - scan.blank
        value_rows = (
            ("、".join(item.codes), item.text, item.occurrences, item.cells,
             item.cells / nonblank if nonblank else 0)
            for item in statistics.values
        )
        footer = None
        if settings["append_enabled"]:
            text = settings["append_text"]
            count = statistics.appended
            shown = repr(text if len(text) <= 100 else text[:99] + "…")
            self.append_summary.set(f"統一附加項目 {shown}　附加次數 {count:,}")
            footer = ("統一附加項目", text, count, count, count / nonblank if nonblank else 0)
        else:
            self.append_summary.set("")
        self.value_table.set_rows(value_rows, footer)
        self.ignored_table.set_rows((item.text, item.occurrences, item.cells) for item in statistics.ignored)
        self.schedule_render()

    def schedule_render(self, *_):
        if self.render_id is not None:
            self.window.after_cancel(self.render_id)
        self.render_id = self.window.after(90, self.render)

    def sort(self, key):
        self.reverse = not self.reverse if key == self.sort_key else False
        self.sort_key = key
        self.schedule_render()

    def render(self):
        self.render_id = None
        self.tree.delete(*self.tree.get_children())
        if self.scan is None:
            return
        raw_query = self.search_raw.get().casefold()
        result_query = self.search_result.get().casefold()
        selected_filter = self.filter.get()
        rows = []
        for index, entry in enumerate(self.scan.entries):
            status = entry.status
            group = "待確認" if status in ("含未知字串", "無符合規則") else status
            raw = str(entry.raw)
            result = entry.conversion.result if entry.conversion else ""
            ignored = entry.conversion.ignored if entry.conversion else ()
            matches_filter = selected_filter in ("全部", group) or (selected_filter == "含忽略內容" and ignored)
            if (matches_filter and raw_query in raw.casefold()
                    and result_query in result.casefold()):
                display_ignored = "、".join(dict.fromkeys(ignored)) if ignored else "—"
                rows.append((index, (raw, result, len(entry.rows), status, display_ignored), group))
        if self.sort_key is not None:
            column = next(i for i, (key, _, _) in enumerate(self.COLUMNS) if key == self.sort_key)
            rows.sort(key=lambda row: row[1][column], reverse=self.reverse)
        self._render_batch(rows, 0)

    def _render_batch(self, rows, start):
        self.render_id = None
        for index, values, group in rows[start:start + 250]:
            tag = {"待確認": "warning", "轉換失敗": "error"}.get(group, "")
            self.tree.insert("", "end", iid=str(index), values=values, tags=(tag,))
        if start + 250 < len(rows):
            self.render_id = self.window.after(1, self._render_batch, rows, start + 250)

    def open_detail(self, event):
        row = self.tree.identify_row(event.y)
        if not row or self.scan is None:
            return
        if self.detail is not None:
            self.detail.destroy()
        entry = self.scan.entries[int(row)]
        settings = self.settings
        detail = self.detail = tk.Toplevel(self.window)
        detail.title("詳細轉換過程")
        detail.geometry("770x640")
        input_sep = repr(settings["input_delimiter"]) if settings["input_enabled"] else "停用"
        output_sep = repr(settings["output_delimiter"]) if settings["output_enabled"] else "停用"
        unknown = "保留" if settings["unknown_behavior"] == "keep" else "忽略"
        dedupe = "啟用" if settings["remove_duplicates"] else "停用"
        lines = [f"完整原始內容\n{entry.raw}",
                 f"輸入分隔符 {input_sep}　輸出分隔符 {output_sep}　移除重複 {dedupe}　未知代碼 {unknown}"]
        if entry.error:
            lines.append(entry.error)
        if entry.conversion is not None:
            conversion = entry.conversion
            recognition = []
            for index, step in enumerate(conversion.steps, 1):
                match = "符合規則" if step.known else "未知字串"
                status = f"{match}，{step.disposition}" if step.disposition else match
                recognition.append(f"{index}. {step.source!r} → {step.target!r}　{status}")
            lines.extend([
                "辨識順序\n" + ("\n".join(recognition) or "—"),
                "最終排列順序\n" + "、".join(step.source for step in conversion.ordered),
            ])
            if conversion.appended:
                lines.extend([
                    "附加前結果\n" + conversion.before_append,
                    "附加字串\n" + conversion.appended,
                ])
            lines.append("最終轉換結果\n" + conversion.result)
        letter = get_column_letter(self.scan.column)
        lines.append(f"出現筆數 {len(entry.rows):,}\n儲存格位置\n"
                     + "、".join(f"{letter}{row}" for row in entry.rows))
        scroll_text(detail, "\n\n".join(lines))
        ttk.Button(detail, text="關閉", command=self.close_detail).pack(pady=(0, 8))
        detail.protocol("WM_DELETE_WINDOW", self.close_detail)

    def close_detail(self):
        self.detail.destroy()
        self.detail = None
