"""有桌面時執行的 Tkinter 操作驗收。"""
import csv
import io
import os
import tempfile
import time
import tkinter as tk
import unittest
from contextlib import closing
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from config_manager import DEFAULT_SETTINGS
from conversion_tasks import DONE, STALE
from gui import MainWindow
from excel_com import REPLACE_SOURCE
from test_excel_com_support import simulated_excel


def descendants(widget):
    for child in widget.winfo_children():
        yield child
        yield from descendants(child)


class DesktopWorkflow(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError as exc:
            if os.name == "nt":
                raise
            self.skipTest(f"需要 Tkinter 圖形顯示環境：{exc}")
        self.addCleanup(self.root.destroy)
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)
        environment = patch.dict(os.environ, APPDATA=str(self.folder))
        environment.start()
        self.addCleanup(environment.stop)
        self.window = MainWindow(self.root)
        self.addCleanup(self.cancel_callbacks)
        self.root.update()

    def cancel_callbacks(self):
        self.window._close_previews()
        self.window.source_preview.stop_loading()
        if self.window.save_id is not None:
            self.root.after_cancel(self.window.save_id)

    def wait_until(self, condition):
        deadline = time.monotonic() + 5
        while time.monotonic() < deadline:
            self.root.update()
            if condition():
                return
            time.sleep(0.01)
        self.fail("Tkinter 操作逾時")

    def test_rule_double_click_edit_add_and_delimiters(self):
        tree = self.window.rule_tree
        x, y, _, height = tree.bbox("1")
        self.assertTrue(tree.bind("<Double-1>"))
        self.window._double(SimpleNamespace(x=x + 10, y=y + height // 2), tree, self.window.edit_rule)
        dialog = self.window.rule_dialog
        self.assertEqual(dialog.title(), "修改規則")
        self.assertEqual({key: entry.get() for key, entry in dialog.entries.items()},
                         {"source": "02", "target": "噪音"})
        dialog.entries["target"].delete(0, "end")
        dialog.entries["target"].insert(0, "噪音檢查")
        dialog.ok()
        self.assertEqual(self.window.rules[1], {"source": "02", "target": "噪音檢查"})

        self.window.add_rule()
        dialog = self.window.rule_dialog
        self.assertEqual([entry.get() for entry in dialog.entries.values()], ["", ""])
        self.assertTrue(dialog.bind("<Escape>") and dialog.bind("<Return>"))
        dialog.cancel()

        self.window.editor["input_delimiter"].set("；")
        self.window.editor["input_enabled"].set(False)
        self.window.editor["output_enabled"].set(False)
        self.assertTrue(all(entry.instate(["disabled"]) for entry in self.window.delimiter_entries.values()))
        self.window.editor["input_enabled"].set(True)
        self.assertFalse(self.window.delimiter_entries["input"].instate(["disabled"]))
        self.assertEqual(self.window.delimiter_entries["input"].get(), "；")

    def test_help_and_template_switch_confirmation(self):
        self.window.show_help()
        help_window = self.window.help_window
        text = next(widget for widget in descendants(help_window) if isinstance(widget, tk.Text))
        self.assertIn("詳細檢查", text.get("1.0", "end"))
        self.assertIn("多任務", text.get("1.0", "end"))
        self.assertTrue(text.cget("yscrollcommand"))
        with patch("gui.simpledialog.askstring", return_value="模板一"):
            self.assertTrue(self.window._new_template(self.root))
        self.window.editor["start_cell"].set("J4")
        with patch("gui.simpledialog.askstring", return_value="模板二"):
            self.assertTrue(self.window._new_template(self.root))
        self.window.editor["input_enabled"].set(False)
        with patch("gui.messagebox.askyesnocancel", return_value=None):
            self.window.switch_template("模板一")
        self.assertEqual(self.window.active_template, "模板二")
        with patch("gui.messagebox.askyesnocancel", return_value=True):
            self.window.switch_template("模板一")
        self.assertEqual(self.window.editor["start_cell"].get(), DEFAULT_SETTINGS["start_cell"])
        self.window.switch_template("模板二")
        self.assertFalse(self.window.editor["input_enabled"].get())
        self.assertEqual(self.window.editor["start_cell"].get(), "J4")

    def test_preview_search_sort_detail_refresh_and_task_output(self):
        source = self.folder / "來源.xlsx"
        destination = self.folder / "結果.xlsx"
        book = Workbook()
        book.active["E4"] = "102"
        book.active["E6"] = "102"
        book.active["E7"] = "99"
        book.save(source)
        with patch("gui.filedialog.askopenfilename", return_value=str(source)):
            self.window.browse()
        self.wait_until(lambda: not self.window.busy)
        self.window.editor["input_enabled"].set(False)
        self.window.editor["output_delimiter"].set(",")
        self.window.preview_current()
        preview = self.window.previews[None]
        self.wait_until(lambda: len(preview.tree.get_children()) == 2)
        self.assertIn("掃描 4 格", preview.summary.get())
        self.assertEqual(preview.tree.item("0", "values"), ("102", "噪音,1", "2", "含未知字串", "—"))
        self.assertTrue(preview.tree.bind("<Double-1>"))
        _, y, _, h = preview.tree.bbox("0")
        preview.open_detail(SimpleNamespace(y=y + h // 2))
        details = next(widget for widget in descendants(preview.detail) if isinstance(widget, tk.Text))
        self.assertIn("'02' → '噪音'", details.get("1.0", "end"))
        self.assertIn("E4、E6", details.get("1.0", "end"))
        preview.close_detail()
        preview.search_result.set("一般")
        self.wait_until(lambda: preview.tree.get_children() == ("1",))
        preview.search_result.set("")
        preview.sort("count")
        self.wait_until(lambda: preview.tree.get_children() == ("1", "0"))
        self.window.editor["unknown_behavior"].set("忽略未知代碼")
        self.assertFalse(preview.tree.get_children())
        self.window.refresh_preview(None, preview)
        self.wait_until(lambda: len(preview.tree.get_children()) == 2)
        preview.filter.set("待確認")
        self.wait_until(lambda: preview.tree.get_children() == ("0",))
        self.assertEqual(preview.tree.item("0", "values"), ("102", "噪音", "2", "含未知字串", "1"))

        with patch("gui.simpledialog.askstring", return_value="測試任務"):
            self.window.add_task()
        task = self.window.selected_task()
        self.window.run_tasks([task])
        self.wait_until(lambda: not self.window.busy)
        self.assertEqual(task.status, DONE)
        self.assertTrue(self.window.session.has_unexported)
        self.window.edit_task()
        self.window.editor["result_header"].set("新標題")
        self.window.save_task_edit()
        self.assertEqual(task.status, STALE)
        self.window.run_tasks(self.window.session.tasks)
        self.wait_until(lambda: not self.window.busy)
        with patch("gui.messagebox.askyesno", return_value=False) as confirm, \
                patch("gui.filedialog.asksaveasfilename") as save_dialog:
            self.window.export()
            confirm.assert_called_once()
            save_dialog.assert_not_called()
            self.assertFalse(destination.exists())
        with patch("gui.messagebox.askyesno", return_value=True) as confirm, \
                patch("gui.filedialog.asksaveasfilename", return_value=str(destination)), \
                patch("gui.messagebox.showinfo"), simulated_excel():
            self.window.export()
            self.wait_until(lambda: not self.window.busy)
            confirm.assert_called_once()
        self.assertFalse(self.window.session.has_unexported)
        result = load_workbook(destination)
        try:
            self.assertEqual(result.active["F3"].value, "新標題")
            self.assertEqual(result.active["F6"].value, "噪音")
        finally:
            result.close()

    def workbook_with_source_data(self, filename):
        path = self.folder / filename
        book = Workbook()
        sheet = book.active
        sheet.title = "原始工作表"
        sheet["A1"] = "02"
        sheet["B2"] = 2
        sheet["B2"].number_format = "00"
        sheet["C3"] = "第一行\n第二行"
        sheet["J4"] = "特殊作業"
        book.create_sheet("下一張")["A1"] = "另一張的資料"
        book.save(path)
        book.close()
        return path

    def import_by_browse(self, path):
        with patch("gui.filedialog.askopenfilename", return_value=str(path)):
            self.window.browse()
        preview = self.window.source_preview
        self.wait_until(lambda: self.window.session.path == path and preview.request is None)
        return preview

    def drop_event(self, *paths):
        # 用 Tcl 產生與 TkDND 相同的清單格式，包括括號與空格的轉義。
        data = self.root.tk.call("format", "%s", self.root.tk.call("list", *map(str, paths)))
        return SimpleNamespace(widget=self.root, data=data)

    def test_browse_drop_and_unsaved_tasks_use_same_import(self):
        path = self.workbook_with_source_data("健檢 資料 [A] {甲} & 100%.xlsx")
        other = self.workbook_with_source_data("其他 資料 [B] {乙}.xlsm")
        self.assertTrue(self.root.tk.call("package", "present", "tkdnd"))
        preview = self.import_by_browse(path)
        self.assertEqual(preview.data[1][1], "02")
        self.assertEqual(self.window.sheet_combo.cget("values"), ("原始工作表", "下一張"))
        self.window.session.tasks.append(SimpleNamespace(result=object()))
        with patch("gui.messagebox.askyesno", return_value=False) as confirm:
            self.assertEqual(self.window._drop_excel(self.drop_event(other)), "refuse_drop")
            confirm.assert_called_once()
        self.assertEqual(self.window.session.path, path)
        self.assertEqual(len(self.window.session.tasks), 1)
        with patch("gui.messagebox.askyesno", return_value=True):
            self.assertEqual(self.window._drop_excel(self.drop_event(other)), "copy")
        self.wait_until(lambda: self.window.session.path == other and preview.request is None)
        self.assertEqual(preview.data[4][10], "特殊作業")
        self.assertFalse(self.window.session.tasks)
        with patch("gui.messagebox.showerror") as error:
            self.assertEqual(self.window._drop_excel(self.drop_event(self.folder / "說明.txt")), "refuse_drop")
            self.assertIn("只支援 .xlsx 與 .xlsm", error.call_args.args[1])
            self.assertEqual(self.window._drop_excel(self.drop_event(path, other)), "refuse_drop")
            self.assertIn("一次拖曳一個", error.call_args.args[1])
        self.assertEqual(self.window.session.path, other)

    def click_source(self, preview, row, column):
        x = preview.GUTTER + preview.column_start(column) - preview.x + 8
        y = preview.HEADER + (row - 1) * preview.ROW_HEIGHT - preview.y + 8
        preview.canvas.event_generate("<Button-1>", x=x, y=y)
        self.root.update_idletasks()

    def test_source_grid_coordinates_width_copy_and_start_pick(self):
        path = self.workbook_with_source_data("預覽.xlsx")
        original = path.read_bytes()
        preview = self.import_by_browse(path)
        self.root.update_idletasks()
        titles = [preview.canvas.itemcget(item, "text") for item in preview.canvas.find_all()
                  if preview.canvas.type(item) == "text"]
        self.assertIn("A", titles)
        self.assertIn("1", titles)
        self.click_source(preview, 2, 2)
        self.assertEqual(preview.coordinate.get(), "選取位置 B2")
        self.assertEqual(preview.detail.get("1.0", "end-1c"), "02")
        preview.canvas.focus_force()
        preview.canvas.event_generate("<Control-KeyPress-c>")
        self.assertEqual(self.root.clipboard_get(), "02")
        self.assertEqual(self.window.editor["start_cell"].get(), "E4")

        edge = preview.GUTTER + preview.COLUMN_WIDTH
        preview.canvas.event_generate("<Button-1>", x=edge, y=12)
        preview.canvas.event_generate("<B1-Motion>", x=edge+38, y=12)
        preview.canvas.event_generate("<ButtonRelease-1>", x=edge+38, y=12)
        self.assertEqual(preview.widths[1], preview.COLUMN_WIDTH + 38)

        preview.scroll("x", "scroll", 9, "units")
        self.root.update_idletasks()
        self.window.start_entry.event_generate("<Button-1>", x=5, y=5)
        self.click_source(preview, 4, 10)
        self.assertEqual(preview.detail.get("1.0", "end-1c"), "特殊作業")
        self.assertEqual(self.window.editor["start_cell"].get(), "J4")
        self.click_source(preview, 5, 10)
        self.assertEqual(self.window.editor["start_cell"].get(), "J4")
        self.window.start_entry.event_generate("<Button-1>", x=5, y=5)
        self.window.sheet_var.set("下一張")
        self.wait_until(lambda: preview.request is None)
        self.click_source(preview, 1, 1)
        self.assertEqual(preview.detail.get("1.0", "end-1c"), "另一張的資料")
        self.assertEqual(self.window.editor["start_cell"].get(), "J4")
        self.window.start_entry.event_generate("<Button-1>", x=5, y=5)
        self.window.start_entry.focus_force()
        self.window.start_entry.event_generate("<KeyPress-Right>")
        self.window.editor["start_cell"].set("B7")
        self.click_source(preview, 1, 2)
        self.assertEqual(self.window.editor["start_cell"].get(), "B7")
        self.assertEqual(path.read_bytes(), original)

    def test_rule_editor_allows_right_click_copy_and_paste(self):
        preview = self.import_by_browse(self.workbook_with_source_data("規則.xlsx"))
        self.window.add_rule()
        self.root.update()
        dialog = self.window.rule_dialog
        self.assertIsNone(self.root.grab_current())
        with patch.object(preview.menu, "tk_popup") as popup:
            preview.canvas.event_generate("<Button-3>", x=preview.GUTTER+6, y=preview.HEADER+6)
            popup.assert_called_once()
        preview.menu.invoke(0)
        entry = dialog.entries["source"]
        entry.focus_force()
        entry.event_generate("<<Paste>>")
        self.assertEqual(entry.get(), "02")
        self.assertEqual(preview.coordinate.get(), "選取位置 A1")
        self.assertEqual(self.window.editor["start_cell"].get(), "E4")
        dialog.cancel()

    def test_statistics_tabs_copy_sort_and_append_refresh(self):
        source = self.folder / "統計.xlsx"
        workbook = Workbook()
        for row, raw in enumerate(("99;88;88;02", "99;88;88;02", "02", "03"), 4):
            workbook.active.cell(row, 5, raw)
        workbook.save(source)
        workbook.close()
        self.import_by_browse(source)
        editor = self.window.editor
        editor["unknown_behavior"].set("忽略未知代碼")
        self.assertTrue(self.window.append_entry.instate(["disabled"]))
        editor["append_enabled"].set(True)
        editor["append_text"].set("噪音")
        editor["append_enabled"].set(False)
        self.assertTrue(self.window.append_entry.instate(["disabled"]))
        self.assertEqual(self.window.append_entry.get(), "噪音")
        editor["append_enabled"].set(True)
        self.assertFalse(self.window.append_entry.instate(["disabled"]))
        self.window.preview_current()
        preview = self.window.previews[None]
        self.wait_until(lambda: bool(preview.tree.get_children()))
        self.assertEqual([preview.tabs.tab(tab, "text") for tab in preview.tabs.tabs()],
                         ["轉換明細", "轉換值統計", "忽略內容統計"])
        self.assertIn("ignored", preview.tree.cget("displaycolumns"))
        self.assertIn("warning", preview.tree.item("0", "tags"))
        preview.filter.set("含忽略內容")
        self.wait_until(lambda: preview.tree.get_children() == ("0",))
        self.assertEqual(preview.tree.item("0", "values")[-1], "88")
        _, y, _, height = preview.tree.bbox("0")
        preview.open_detail(SimpleNamespace(y=y + height // 2))
        detail = next(widget for widget in descendants(preview.detail) if isinstance(widget, tk.Text))
        self.assertIn("附加前結果\n一般;噪音", detail.get("1.0", "end"))
        self.assertIn("附加字串\n噪音", detail.get("1.0", "end"))
        preview.close_detail()

        def clipboard_rows():
            return list(csv.reader(io.StringIO(self.root.clipboard_get()), delimiter="\t"))

        values = preview.value_table
        values.sort(2)
        values.sort(2)
        values.tree.selection_set("0")
        values.copy()
        self.assertEqual(clipboard_rows(), [["02", "噪音", "3", "3", "75%"]])
        values.copy(all_rows=True)
        rows = clipboard_rows()
        self.assertEqual(rows[0], ["原始值", "轉換值", "出現數量", "影響儲存格數", "占比"])
        self.assertEqual(rows[-1], ["統一附加項目", "噪音", "4", "4", "100%"])
        preview.ignored_table.copy(all_rows=True)
        self.assertEqual(clipboard_rows(), [["忽略字串", "出現次數", "影響儲存格數"], ["88", "4", "2"]])
        editor["append_text"].set(" ;MHQ ")
        self.assertFalse(values.rows)
        self.assertFalse(preview.ignored_table.rows)
        self.window.refresh_preview(None, preview)
        self.wait_until(lambda: preview.tree.get_children() == ("0",))
        self.assertEqual(preview.tree.item("0", "values")[1], "一般;噪音; ;MHQ ")
        values.copy(all_rows=True)
        self.assertEqual(clipboard_rows()[-1][1], " ;MHQ ")

    def test_replace_mode_is_displayed_and_formula_warning_can_cancel_output(self):
        source = self.folder / "公式.xlsx"
        destination = self.folder / "結果.xlsx"
        with closing(Workbook()) as book:
            book.active["A1"], book.active["A2"], book.active["C2"] = ("原標題", "99", "=LEN(A2)")
            book.save(source)
        self.import_by_browse(source)
        self.window.editor["start_cell"].set("A2")
        self.window.editor["write_mode"].set(REPLACE_SOURCE)
        self.window._write_mode_selected()
        self.assertFalse(self.window.editor["create_header"].get())
        with patch("gui.simpledialog.askstring", return_value="取代"):
            self.window.add_task()
        task = self.window.selected_task()
        self.assertIn("取代原本欄位", self.window.task_tree.item("0", "values"))
        self.window.run_tasks([task])
        self.wait_until(lambda: not self.window.busy)
        self.window.preview_task()
        self.wait_until(lambda: not self.window.busy)
        self.assertIn("取代原本欄位", self.window.previews[task].summary.get())
        with patch("gui.filedialog.asksaveasfilename", return_value=str(destination)), \
                patch("gui.messagebox.askyesno", return_value=False) as confirm, simulated_excel() as calls:
            self.window.export()
            self.wait_until(lambda: not self.window.busy)
            self.assertIn("C2", confirm.call_args.args[1])
            self.assertFalse(calls)
        self.assertFalse(destination.exists())

    def test_export_inserts_next_to_source_without_position_confirmation(self):
        source = self.folder / "含公式.xlsx"
        destination = self.folder / "結果.xlsx"
        book = Workbook()
        book.active["A2"] = "99"
        book.active["C2"] = "=COUNTA(A2)"
        book.save(source)
        book.close()
        original = source.read_bytes()
        self.import_by_browse(source)
        self.window.editor["start_cell"].set("A2")
        with patch("gui.simpledialog.askstring", return_value="結果"):
            self.window.add_task()
        self.window.run_tasks(self.window.session.tasks)
        self.wait_until(lambda: not self.window.busy)

        with patch("gui.filedialog.asksaveasfilename", return_value=str(destination)), \
                patch("gui.messagebox.askyesno") as confirmation, \
                patch("gui.messagebox.showerror") as error, patch("gui.messagebox.showinfo"), simulated_excel():
            self.window.export()
            self.wait_until(lambda: not self.window.busy)
            confirmation.assert_not_called()
            error.assert_not_called()
        self.assertEqual(source.read_bytes(), original)
        result = load_workbook(destination)
        try:
            self.assertEqual(result.active["D2"].value, "=COUNTA(A2)")
            self.assertEqual(result.active["B2"].value, "一般")
        finally:
            result.close()
