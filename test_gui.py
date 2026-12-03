"""有桌面時執行的 Tkinter 操作驗收。"""
import os
import tempfile
import time
import tkinter as tk
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from config_manager import DEFAULT_SETTINGS
from conversion_tasks import DONE, STALE
from gui import MainWindow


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
        captured = {}

        def edit_modal():
            dialog = self.root.grab_current()
            captured["title"] = dialog.title()
            captured["values"] = {key: entry.get() for key, entry in dialog.entries.items()}
            dialog.entries["target"].delete(0, "end")
            dialog.entries["target"].insert(0, "噪音檢查")
            dialog.ok()

        self.root.after(50, edit_modal)
        self.window._double(SimpleNamespace(x=x + 10, y=y + height // 2), tree, self.window.edit_rule)
        self.assertEqual(captured, {"title": "修改規則", "values": {"source": "02", "target": "噪音"}})
        self.assertEqual(self.window.rules[1], {"source": "02", "target": "噪音檢查"})

        def cancel_add():
            dialog = self.root.grab_current()
            captured["blank"] = [entry.get() for entry in dialog.entries.values()]
            captured["bindings"] = bool(dialog.bind("<Escape>") and dialog.bind("<Return>"))
            dialog.cancel()

        self.root.after(50, cancel_add)
        self.window.add_rule()
        self.assertEqual(captured["blank"], ["", ""])
        self.assertTrue(captured["bindings"])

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
        self.assertEqual(preview.tree.item("0", "values"), ("102", "噪音,1", "2", "含未知字串"))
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
        self.assertEqual(preview.tree.item("0", "values"), ("102", "噪音", "2", "含未知字串"))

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
        with patch("gui.filedialog.asksaveasfilename", return_value=str(destination)), \
                patch("gui.messagebox.showinfo"):
            self.window.export()
            self.wait_until(lambda: not self.window.busy)
        self.assertFalse(self.window.session.has_unexported)
        result = load_workbook(destination)
        try:
            self.assertEqual(result.active["F3"].value, "新標題")
            self.assertEqual(result.active["F6"].value, "噪音")
        finally:
            result.close()
