"""tkinter/ttk 主畫面與啟動檢查畫面。"""
from __future__ import annotations

import os
import queue
import threading
from copy import deepcopy
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

from config_manager import (
    CONFIG_VERSION, WRITE_MODE_LABELS, load_config, read_json, save_config,
    template_payload, validate_settings, validate_task_config, validate_name, write_json,
)
from conversion_tasks import DONE, FAILED, RUNNING, TaskSession, workbook_digest
from excel_com import INSERT_RIGHT, file_version
from excel_processor import check_extension, get_sheet_names, has_vba
from file_drop import dropped_path, register_file_drop
from preview_window import PreviewWindow, scroll_table, scroll_text
from rule_manager import export_rules, import_rules
from self_check import run_startup_check
from source_preview import SourcePreview
from user_help import HELP_TEXT
from version import APP_NAME, APP_VERSION

JSON_FILES = [("JSON 設定檔", "*.json")]
EXCEL_FILES = [("Excel 活頁簿", "*.xlsx *.xlsm")]
NO_TEMPLATE = "（未選擇模板）"
UNKNOWN_LABELS = {"keep": "保留原始字串", "ignore": "忽略未知代碼"}


class RuleDialog(tk.Toplevel):
    def __init__(self, parent, anchor, existing, apply_rule):
        super().__init__(parent)
        self.title("修改規則" if existing else "新增規則")
        self.transient(parent)
        self.resizable(False, False)
        self.protocol("WM_DELETE_WINDOW", self.cancel)
        self.apply_rule = apply_rule
        existing = existing or {"source": "", "target": ""}
        body = ttk.Frame(self, padding=8)
        body.pack()
        self.entries = {}
        for row, (key, label) in enumerate((("source", "原始值"), ("target", "轉換值"))):
            ttk.Label(body, text=label).grid(row=row, column=0, padx=6, pady=5)
            entry = ttk.Entry(body, width=32)
            entry.grid(row=row, column=1, padx=6, pady=5)
            entry.insert(0, existing[key])
            self.entries[key] = entry
        buttons = ttk.Frame(self, padding=(0, 0, 0, 8))
        ttk.Button(buttons, text="確定", command=self.ok).pack(side="left", padx=4)
        ttk.Button(buttons, text="取消", command=self.cancel).pack(side="left", padx=4)
        buttons.pack()
        self.bind("<Return>", self.ok)
        self.bind("<Escape>", self.cancel)
        self.geometry(f"+{anchor.winfo_rootx() + 16}+{anchor.winfo_rooty() + 90}")
        self.entries["source"].focus_set()

    def ok(self, _event=None):
        pair = {key: entry.get().strip() for key, entry in self.entries.items()}
        if not all(pair.values()):
            messagebox.showwarning("規則錯誤", "原始值與轉換值不可空白", parent=self)
        elif self.apply_rule(pair, self):
            self.destroy()

    def cancel(self, _event=None):
        self.destroy()


class MainWindow:
    def __init__(self, root, config=None):
        self.root = root
        self.config = load_config()[0] if config is None else config
        self.session = TaskSession()
        self.sheets = []
        self.events = queue.Queue()
        self.busy = False
        self.editing = self.before_edit = None
        self.previews = {}
        self.save_id = None
        self.help_window = None
        self.rule_dialog = None
        self.picking_start = False
        self.rules = deepcopy(self.config["rules"])
        self.scratch = validate_settings(self.config, validate_input=False)
        self.active_template = self.config["active_template"]
        root.title(f"{APP_NAME} v{APP_VERSION}")
        root.geometry("1230x735")
        root.minsize(1010, 650)

        self.file_var = tk.StringVar(root)
        self.sheet_var = tk.StringVar(root, value=self.config["last_sheet"])
        self.status_var = tk.StringVar(root, value="請選擇 Excel 檔案")
        self.template_var = tk.StringVar(root, value=self.active_template or NO_TEMPLATE)
        self.editor = {}
        for key, value in self.scratch.items():
            if key == "rules":
                continue
            if key == "unknown_behavior":
                value = UNKNOWN_LABELS[value]
            self.editor[key] = (tk.BooleanVar if isinstance(value, bool) else tk.StringVar)(root, value=value)

        self._last_write_mode = self.editor["write_mode"].get()
        self._layout()
        self._refresh_rules()
        self._refresh_templates()
        self._sync_string_inputs()
        for variable in (*self.editor.values(), self.sheet_var):
            variable.trace_add("write", self._settings_changed)
        self.sheet_var.trace_add("write", self._show_source_sheet)
        root.bind("<Button-1>", self._cancel_pick_on_other_click, add="+")
        root.bind("<Escape>", self._disarm_start, add="+")
        root.protocol("WM_DELETE_WINDOW", self.close)

    def _section(self, title, row):
        frame = ttk.LabelFrame(self.options, text=title, padding=7)
        frame.grid(row=row, column=0, sticky="ew", padx=12, pady=3)
        return frame

    def _button(self, frame, text, action, *, side="left"):
        button = ttk.Button(frame, text=text, command=lambda: self._action(action))
        button.pack(side=side, padx=(0, 4))
        return button

    def _layout(self):
        panes = tk.PanedWindow(self.root, orient="horizontal", sashwidth=7, borderwidth=0)
        panes.pack(fill="both", expand=True, padx=8, pady=6)
        self.source_preview = SourcePreview(panes, self._source_selected, self._disarm_start)
        self.options = root = ttk.Frame(panes, width=740)
        panes.add(self.source_preview, minsize=275, width=440, stretch="always")
        panes.add(root, minsize=720, stretch="always")
        root.columnconfigure(0, weight=1)
        root.rowconfigure(4, weight=1)
        toolbar = ttk.Frame(root, padding=(12, 3, 8, 1))
        toolbar.grid(row=0, column=0, sticky="ew")
        self._button(toolbar, "？使用說明", self.show_help, side="right")

        source = self._section("A. Excel 檔案", 1)
        source.columnconfigure(1, weight=1)
        file_label = ttk.Label(source, text="Excel")
        file_label.grid(row=0, column=0, padx=(0, 6))
        path_entry = ttk.Entry(source, textvariable=self.file_var, state="readonly")
        path_entry.grid(row=0, column=1, sticky="ew")
        browse = ttk.Button(source, text="瀏覽…", command=lambda: self._action(self.browse))
        browse.grid(row=0, column=2, padx=5)
        drop_hint = ttk.Label(source, text="可將 .xlsx 或 .xlsm 拖曳至此")
        drop_hint.grid(row=1, column=1, sticky="w", pady=(4, 0))
        try:
            register_file_drop(self.root, (source, file_label, path_entry, browse, drop_hint), self._drop_excel)
        except (RuntimeError, tk.TclError):
            drop_hint.configure(text="無法啟用拖曳，請使用「瀏覽」。")

        line = ttk.Frame(source)
        line.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(5, 0))
        ttk.Label(line, text="工作表").pack(side="left")
        self.sheet_combo = ttk.Combobox(line, textvariable=self.sheet_var, state="readonly", width=14)
        self.sheet_combo.pack(side="left", padx=(5, 10))
        ttk.Label(line, text="開始儲存格").pack(side="left")
        self.start_entry = ttk.Entry(line, textvariable=self.editor["start_cell"], width=8)
        self.start_entry.pack(side="left", padx=(5, 10))
        self.start_entry.bind("<Button-1>", self._arm_start)
        self.start_entry.bind("<KeyPress>", self._disarm_start)
        ttk.Checkbutton(line, text="建立結果欄標題", variable=self.editor["create_header"]).pack(side="left")
        ttk.Entry(line, textvariable=self.editor["result_header"], width=16).pack(side="left", fill="x", expand=True, padx=4)

        modes = ttk.Frame(source)
        modes.grid(row=3, column=0, columnspan=3, sticky="w", pady=(5, 0))
        ttk.Label(modes, text="結果寫入方式").pack(side="left", padx=(0, 5))
        for value, label in WRITE_MODE_LABELS.items():
            ttk.Radiobutton(modes, text=label, variable=self.editor["write_mode"], value=value,
                            command=self._write_mode_selected).pack(side="left", padx=(0, 6))

        templates = self._section("B. 設定模板", 2)
        self.template_combo = ttk.Combobox(templates, textvariable=self.template_var, state="readonly", width=21)
        self.template_combo.pack(side="left", padx=(0, 6))
        self.template_combo.bind("<<ComboboxSelected>>", self._template_selected)
        self.manage_templates = self._button(templates, "管理模板", self.open_templates)
        self.update_template = self._button(templates, "儲存目前模板", self.save_active_template)

        strings = self._section("C. 字串設定", 3)
        separators = ttk.Frame(strings)
        separators.pack(fill="x")
        self.delimiter_entries = {}
        for key, label in (("input", "輸入分隔符"), ("output", "輸出分隔符")):
            ttk.Checkbutton(separators, text=label, variable=self.editor[key + "_enabled"]).pack(side="left")
            entry = ttk.Entry(separators, textvariable=self.editor[key + "_delimiter"], width=7)
            entry.pack(side="left", padx=(3, 8))
            self.delimiter_entries[key] = entry
        ttk.Checkbutton(separators, text="移除重複項目", variable=self.editor["remove_duplicates"]).pack(side="left")
        unknown_row = ttk.Frame(strings)
        unknown_row.pack(fill="x", pady=(4, 0))
        ttk.Label(unknown_row, text="未知代碼").pack(side="left", padx=(0, 4))
        ttk.Combobox(unknown_row, textvariable=self.editor["unknown_behavior"], state="readonly",
                     values=list(UNKNOWN_LABELS.values()), width=16).pack(side="left")
        ttk.Checkbutton(unknown_row, text="統一附加字串", variable=self.editor["append_enabled"]).pack(
            side="left", padx=(15, 4))
        self.append_entry = ttk.Entry(unknown_row, textvariable=self.editor["append_text"], width=16)
        self.append_entry.pack(side="left", fill="x", expand=True)

        self.tabs = ttk.Notebook(root)
        self.tabs.grid(row=4, column=0, sticky="nsew", padx=12, pady=5)
        self.rule_tab = ttk.Frame(self.tabs, padding=7)
        self.task_tab = ttk.Frame(self.tabs, padding=7)
        self.tabs.add(self.rule_tab, text="D. 轉換規則")
        self.tabs.add(self.task_tab, text="E. 轉換任務清單")
        frame, self.rule_tree = scroll_table(self.rule_tab, (
            ("order", "順序", 60), ("source", "原始值", 260), ("target", "轉換值", 420),
        ), height=4)
        frame.pack(fill="both", expand=True)
        self.rule_tree.bind("<Double-1>", lambda event: self._double(event, self.rule_tree, self.edit_rule))
        rule_buttons = ttk.Frame(self.rule_tab)
        rule_buttons.pack(fill="x", pady=(5, 0))
        for label, command in (
            ("新增", self.add_rule), ("修改", self.edit_rule), ("刪除", self.delete_rule),
            ("上移", lambda: self.move_rule(-1)), ("下移", lambda: self.move_rule(1)),
            ("匯入規則", self.import_rule_file), ("匯出規則", self.export_rule_file),
        ):
            self._button(rule_buttons, label, command)

        frame, self.task_tree = scroll_table(self.task_tab, (
            ("order", "順序", 55), ("name", "任務名稱", 150), ("sheet", "工作表", 125),
            ("start", "開始儲存格", 110), ("mode", "寫入方式", 180),
            ("header", "結果欄標題", 135), ("status", "狀態", 110),
        ), height=4)
        frame.pack(fill="both", expand=True)
        self.task_tree.bind("<Double-1>", lambda event: self._double(event, self.task_tree, self.edit_task))
        task_buttons = ttk.Frame(self.task_tab)
        task_buttons.pack(fill="x", pady=(5, 0))
        task_files = ttk.Frame(self.task_tab)
        task_files.pack(fill="x", pady=(4, 0))
        for label, command in (
            ("修改任務", self.edit_task), ("刪除", self.delete_task), ("清空", self.clear_tasks),
            ("上移", lambda: self.move_task(-1)), ("下移", lambda: self.move_task(1)),
            ("預覽任務", self.preview_task),
        ):
            self._button(task_buttons, label, command)
        self._button(task_files, "儲存任務配置", self.save_tasks)
        self._button(task_files, "載入任務配置", self.load_tasks)

        output = self._section("F. 執行及輸出", 5)
        self.normal_actions = ttk.Frame(output)
        self.normal_actions.pack(fill="x")
        for label, command in (
            ("預覽", self.preview_current), ("加入任務", self.add_task),
            ("執行目前任務", lambda: self.run_tasks([self.selected_task()])),
            ("執行全部任務", lambda: self.run_tasks(self.session.tasks)),
            ("輸出 Excel", self.export),
        ):
            self._button(self.normal_actions, label, command)
        self.edit_actions = ttk.Frame(output)
        self._button(self.edit_actions, "預覽修改", self.preview_current)
        self._button(self.edit_actions, "儲存任務", self.save_task_edit)
        self._button(self.edit_actions, "取消修改", self.cancel_task_edit)
        progress_line = ttk.Frame(output)
        progress_line.pack(fill="x", pady=(5, 0))
        self.progress = ttk.Progressbar(progress_line, mode="determinate", length=160)
        self.progress.pack(side="left", padx=(0, 10))
        ttk.Label(progress_line, textvariable=self.status_var).pack(side="left")

    def _action(self, action, *, parent=None):
        if self.rule_dialog is not None and self.rule_dialog.winfo_exists():
            self.rule_dialog.lift()
            return
        if self.busy:
            self.root.bell()
            return
        try:
            action()
        except Exception as exc:
            messagebox.showerror("操作未完成", str(exc), parent=parent or self.root)

    def _double(self, event, tree, action):
        row = tree.identify_row(event.y)
        if row and tree.identify_region(event.x, event.y) == "cell":
            tree.selection_set(row)
            self._action(action)

    def show_help(self):
        if self.help_window is not None and self.help_window.winfo_exists():
            self.help_window.lift()
            return
        window = self.help_window = tk.Toplevel(self.root)
        window.title("使用說明")
        window.geometry("820x650")
        scroll_text(window, HELP_TEXT)
        ttk.Button(window, text="關閉", command=window.destroy).pack(pady=(0, 8))

    def settings(self, *, validate=True):
        values = {key: variable.get() for key, variable in self.editor.items()}
        values["unknown_behavior"] = next(key for key, label in UNKNOWN_LABELS.items()
                                          if label == values["unknown_behavior"])
        values["rules"] = self.rules
        return validate_settings(values, validate_input=validate)

    def _apply_settings(self, settings):
        self.rules = deepcopy(settings["rules"])
        for key, variable in self.editor.items():
            value = settings[key]
            variable.set(UNKNOWN_LABELS[value] if key == "unknown_behavior" else value)
        self._last_write_mode = settings["write_mode"]
        self._refresh_rules()
        self._settings_changed()

    def _write_mode_selected(self):
        mode = self.editor["write_mode"].get()
        if mode != self._last_write_mode:
            self.editor["create_header"].set(mode == INSERT_RIGHT)
            self._last_write_mode = mode

    def _sync_string_inputs(self):
        for key, entry in self.delimiter_entries.items():
            entry.state(["!disabled" if self.editor[key + "_enabled"].get() else "disabled"])
        self.append_entry.state(["!disabled" if self.editor["append_enabled"].get() else "disabled"])

    def _settings_changed(self, *_):
        self._sync_string_inputs()
        if None in self.previews:
            self.previews[None].invalidate()
        self._schedule_save()

    def _schedule_save(self):
        if self.save_id is not None:
            self.root.after_cancel(self.save_id)
            self.save_id = None
        if self.editing is None:
            self.save_id = self.root.after(450, self._autosave)

    def _autosave(self):
        self.save_id = None
        try:
            self.persist()
        except OSError:
            self.status_var.set("無法寫入使用者設定")

    def persist(self):
        if self.editing is None:
            self.config.update(self.settings(validate=False), last_sheet=self.sheet_var.get())
        self.config["active_template"] = self.active_template
        save_config(self.config)

    def _arm_start(self, _event):
        self.picking_start = True

    def _disarm_start(self, _event=None):
        self.picking_start = False

    def _cancel_pick_on_other_click(self, event):
        if event.widget not in (self.start_entry, self.source_preview.canvas):
            self._disarm_start()

    def _source_selected(self, coordinate):
        if self.picking_start and self.session.path is not None:
            self._disarm_start()
            self.editor["start_cell"].set(coordinate)

    def _show_source_sheet(self, *_):
        self._disarm_start()
        path, digest, name = self.session.path, self.session.digest, self.sheet_var.get()
        if path is None or name not in self.sheets:
            return

        def verify():
            if workbook_digest(path) != digest:
                raise ValueError("原始 Excel 已變更，請重新匯入")

        self.source_preview.show_sheet(path, name, verify)

    def browse(self):
        self._require_no_edit()
        name = filedialog.askopenfilename(parent=self.root, filetypes=EXCEL_FILES)
        if name:
            self._import_excel(name)

    def _drop_excel(self, event):
        if self.busy or (self.rule_dialog is not None and self.rule_dialog.winfo_exists()):
            return "refuse_drop"
        try:
            return "copy" if self._import_excel(dropped_path(event)) else "refuse_drop"
        except Exception as exc:
            messagebox.showerror("無法匯入 Excel", str(exc), parent=self.root)
            return "refuse_drop"

    def _import_excel(self, name):
        self._require_no_edit()
        path = Path(name).absolute()
        check_extension(path)
        if self.session.has_unexported and not messagebox.askyesno(
            "結果尚未輸出", "切換 Excel 會清除尚未輸出的暫存結果，是否繼續？", parent=self.root
        ):
            return False

        def load(progress):
            digest = workbook_digest(path)
            names = get_sheet_names(path)
            if digest != workbook_digest(path):
                raise ValueError("原始 Excel 在讀取期間已變更，請重新匯入")
            return digest, names

        def loaded(result):
            digest, names = result
            self._close_previews()
            self.session.open(path, digest)
            self.source_preview.clear_cache()
            self.sheets = names
            self.file_var.set(str(path))
            prior_sheet = self.sheet_var.get()
            self.sheet_combo.configure(values=names)
            self.sheet_var.set(prior_sheet if prior_sheet in names else names[0])
            self._refresh_tasks()
            self.status_var.set(f"已載入 {path.name}")

        self._background("正在讀取 Excel…", load, loaded)
        return True

    def _refresh_rules(self, selected=None):
        self.rule_tree.delete(*self.rule_tree.get_children())
        for index, rule in enumerate(self.rules):
            self.rule_tree.insert("", "end", iid=str(index),
                                  values=(index + 1, rule["source"], rule["target"]))
        self._select(self.rule_tree, selected)

    @staticmethod
    def _select(tree, index):
        if index is not None and tree.exists(str(index)):
            tree.selection_set(str(index))
            tree.see(str(index))

    @staticmethod
    def _index(tree):
        selection = tree.selection()
        return int(selection[0]) if selection else None

    def _rule_dialog(self, index=None):
        def apply(rule, dialog):
            duplicate = next((i for i, item in enumerate(self.rules)
                              if item["source"] == rule["source"] and i != index), None)
            if duplicate is not None:
                if index is not None:
                    messagebox.showwarning("規則錯誤", "原始值已存在", parent=dialog)
                    return False
                if not messagebox.askyesno("規則已存在", "是否更新既有規則？", parent=dialog):
                    return False
                self.rules[duplicate] = rule
                selected = duplicate
            elif index is None:
                self.rules.append(rule)
                selected = len(self.rules) - 1
            else:
                self.rules[index] = rule
                selected = index
            self._refresh_rules(selected)
            self._settings_changed()
            return True

        self._disarm_start()
        if self.rule_dialog is None or not self.rule_dialog.winfo_exists():
            existing = self.rules[index] if index is not None else None
            self.rule_dialog = RuleDialog(self.root, self.options, existing, apply)
        else:
            self.rule_dialog.lift()

    def add_rule(self):
        self._rule_dialog()

    def edit_rule(self):
        index = self._index(self.rule_tree)
        if index is not None:
            self._rule_dialog(index)

    def delete_rule(self):
        index = self._index(self.rule_tree)
        if index is not None and messagebox.askyesno("刪除規則", "要刪除選取規則嗎？", parent=self.root):
            self.rules.pop(index)
            self._refresh_rules(index)
            self._settings_changed()

    def move_rule(self, delta):
        index = self._index(self.rule_tree)
        if index is not None and 0 <= index + delta < len(self.rules):
            self.rules.insert(index + delta, self.rules.pop(index))
            self._refresh_rules(index + delta)
            self._settings_changed()

    def import_rule_file(self):
        name = filedialog.askopenfilename(parent=self.root, filetypes=JSON_FILES)
        if name:
            self.rules = import_rules(Path(name))
            self._refresh_rules()
            self._settings_changed()

    def export_rule_file(self):
        name = filedialog.asksaveasfilename(parent=self.root, filetypes=JSON_FILES,
                                           defaultextension=".json", initialfile="轉換規則.json")
        if name:
            export_rules(Path(name), self.rules)

    def _refresh_templates(self):
        self.template_combo.configure(values=[NO_TEMPLATE, *self.config["templates"]])
        self.template_var.set(self.active_template or NO_TEMPLATE)

    def _template_selected(self, _event):
        choice = self.template_var.get()
        self._refresh_templates()
        self._action(lambda: self.switch_template("" if choice == NO_TEMPLATE else choice))

    def switch_template(self, name, parent=None):
        self._require_no_edit()
        if name == self.active_template:
            return
        templates = self.config["templates"]
        baseline = templates[self.active_template] if self.active_template else self.scratch
        current = self.settings(validate=False)
        if current != baseline:
            answer = messagebox.askyesnocancel("模板有未儲存修改", "是否先儲存目前的設定？",
                                               parent=parent or self.root)
            if answer is None:
                return
            if answer:
                if self.active_template:
                    self.save_active_template()
                elif not self._new_template(parent or self.root):
                    return
        self.active_template = name
        self._apply_settings(templates[name] if name else self.scratch)
        self._refresh_templates()
        self.persist()

    def save_active_template(self):
        self._require_no_edit()
        if not self.active_template:
            self._new_template(self.root)
            return
        self.config["templates"][self.active_template] = self.settings()
        self.persist()
        self.status_var.set(f"已儲存模板 {self.active_template}")

    def _new_template(self, parent):
        name = simpledialog.askstring("新增模板", "模板名稱", parent=parent)
        if name is None:
            return False
        name = self._template_name(name)
        self.config["templates"][name] = self.settings()
        self.active_template = name
        self._refresh_templates()
        self.persist()
        return True

    def _template_name(self, name):
        name = validate_name(name, "模板名稱")
        if name == NO_TEMPLATE or name in self.config["templates"]:
            raise ValueError("模板名稱已存在或無法使用")
        return name

    def open_templates(self):
        self._require_no_edit()
        window = tk.Toplevel(self.root)
        window.title("管理設定模板")
        window.geometry("550x365")
        window.transient(self.root)
        window.grab_set()
        templates = self.config["templates"]
        frame, tree = scroll_table(window, (("name", "模板名稱", 480),))
        frame.pack(fill="both", expand=True, padx=10, pady=10)
        names_by_row = {}

        def refresh(name=None):
            tree.delete(*tree.get_children())
            names_by_row.clear()
            for item in templates:
                row = tree.insert("", "end", values=(item,))
                names_by_row[row] = item
                if item == (name or self.active_template):
                    tree.selection_set(row)

        def selected():
            rows = tree.selection()
            if not rows:
                raise ValueError("請先選擇模板")
            return names_by_row[rows[0]]

        def new():
            self._new_template(window)
            refresh()

        def update():
            name = selected()
            if messagebox.askyesno("更新模板", f"以目前設定更新「{name}」？", parent=window):
                templates[name] = self.settings()
                self.persist()
                refresh(name)

        def rename():
            old = selected()
            value = simpledialog.askstring("重新命名", "新模板名稱", initialvalue=old, parent=window)
            if value is None or value.strip() == old:
                return
            name = self._template_name(value)
            templates[name] = templates.pop(old)
            if old == self.active_template:
                self.active_template = name
            self._refresh_templates()
            self.persist()
            refresh(name)

        def remove():
            name = selected()
            if messagebox.askyesno("刪除模板", f"要刪除「{name}」嗎？", parent=window):
                del templates[name]
                if name == self.active_template:
                    self.active_template = ""
                    self.scratch = self.settings(validate=False)
                self._refresh_templates()
                self.persist()
                refresh()

        def import_template():
            path = filedialog.askopenfilename(parent=window, filetypes=JSON_FILES)
            if not path:
                return
            data = read_json(Path(path))
            if not isinstance(data, dict):
                raise ValueError("模板檔案必須是 JSON 物件")
            payload = template_payload(data.get("name"), data.get("settings"))
            name = payload["name"]
            if name == NO_TEMPLATE:
                raise ValueError("模板名稱無法使用")
            if name in templates and not messagebox.askyesno("模板已存在", f"要更新「{name}」嗎？", parent=window):
                return
            templates[name] = payload["settings"]
            self._refresh_templates()
            self.persist()
            refresh(name)

        def export_template():
            name = selected()
            path = filedialog.asksaveasfilename(parent=window, filetypes=JSON_FILES,
                                                defaultextension=".json", initialfile="設定模板.json")
            if path:
                write_json(Path(path), {"config_version": CONFIG_VERSION,
                                        **template_payload(name, templates[name])})

        def switch():
            self.switch_template(selected(), window)
            refresh()

        tree.bind("<Double-1>", lambda event: self._double(event, tree, switch))
        actions = ttk.Frame(window)
        actions.pack(padx=8, pady=(0, 8))
        for label, action in (
            ("新增／另存", new), ("更新", update), ("切換", switch), ("重新命名", rename),
            ("刪除", remove), ("匯入", import_template), ("匯出", export_template), ("關閉", window.destroy),
        ):
            ttk.Button(actions, text=label, command=lambda action=action: self._action(action, parent=window)).pack(
                side="left", padx=2)
        refresh()

    def _require_no_edit(self):
        if self.editing is not None:
            raise ValueError("請先儲存或取消目前的任務修改")

    def _require_workbook(self):
        if self.session.path is None:
            raise ValueError("請先匯入 Excel")
        if self.sheet_var.get() not in self.sheets:
            raise ValueError("請選擇有效的工作表")

    def _refresh_tasks(self, selected=None):
        prior = self._index(self.task_tree) if selected is None else selected
        self.task_tree.delete(*self.task_tree.get_children())
        for index, task in enumerate(self.session.tasks):
            self.task_tree.insert("", "end", iid=str(index), values=(
                index + 1, task.name, task.sheet, task.settings["start_cell"],
                WRITE_MODE_LABELS[task.settings["write_mode"]],
                task.settings["result_header"] if task.settings["create_header"] else "（停用）", task.status,
            ))
        self._select(self.task_tree, prior)

    def selected_task(self):
        index = self._index(self.task_tree)
        if index is None:
            raise ValueError("請在轉換任務清單選擇一筆任務")
        return self.session.tasks[index]

    def _task_config(self, name):
        return {"name": validate_name(name, "任務名稱"), "sheet": self.sheet_var.get(), "settings": self.settings()}

    def add_task(self):
        self._require_no_edit()
        self._require_workbook()
        settings = self.settings()
        name = simpledialog.askstring("加入任務", "任務名稱", parent=self.root,
                                     initialvalue=settings["result_header"] or f"任務 {len(self.session.tasks) + 1}")
        if name is not None:
            self.session.add(self._task_config(name))
            self._refresh_tasks(len(self.session.tasks) - 1)
            self.tabs.select(self.task_tab)
            self.status_var.set(f"已加入任務 {name.strip()}")

    def edit_task(self):
        self._require_no_edit()
        task = self.selected_task()
        self.persist()
        self.before_edit = (self.sheet_var.get(), self.settings(validate=False))
        self.editing = task
        self.task_name = tk.StringVar(self.root, value=task.name)
        self.sheet_var.set(task.sheet)
        self._apply_settings(task.settings)
        self.normal_actions.pack_forget()
        self.edit_actions.pack(fill="x", before=self.progress.master)
        self.task_name_box = ttk.Frame(self.edit_actions)
        self.task_name_box.pack(side="right")
        ttk.Label(self.task_name_box, text="任務名稱").pack(side="left", padx=4)
        ttk.Entry(self.task_name_box, textvariable=self.task_name, width=22).pack(side="left")
        self.template_combo.configure(state="disabled")
        self.manage_templates.state(["disabled"])
        self.update_template.state(["disabled"])
        self.status_var.set(f"正在修改任務 {task.name}")

    def save_task_edit(self):
        self._require_workbook()
        task = self.editing
        previous = task.configuration()
        self.session.replace_config(task, self._task_config(self.task_name.get()))
        if previous != task.configuration() and task in self.previews:
            self.previews[task].invalidate("任務設定已變更，請按「重新預覽」。")
        self._finish_edit(f"已儲存任務 {task.name}")
        self._refresh_tasks(self.session.tasks.index(task))
        self.tabs.select(self.task_tab)

    def cancel_task_edit(self):
        self._finish_edit("已取消任務修改")

    def _finish_edit(self, status):
        sheet, settings = self.before_edit
        self.editing = self.before_edit = None
        self.sheet_var.set(sheet)
        self._apply_settings(settings)
        self.task_name_box.destroy()
        self.edit_actions.pack_forget()
        self.normal_actions.pack(fill="x", before=self.progress.master)
        self.template_combo.configure(state="readonly")
        self.manage_templates.state(["!disabled"])
        self.update_template.state(["!disabled"])
        self.status_var.set(status)

    def delete_task(self):
        self._require_no_edit()
        task = self.selected_task()
        if messagebox.askyesno("刪除任務", f"要刪除「{task.name}」及其暫存結果嗎？", parent=self.root):
            if task in self.previews:
                self.previews[task].close()
            self.session.tasks.remove(task)
            self.session.exported = False
            self._refresh_tasks()

    def clear_tasks(self):
        self._require_no_edit()
        if self.session.tasks and messagebox.askyesno("清空任務", "要清空所有任務及暫存結果嗎？", parent=self.root):
            self._discard_task_previews()
            self.session.tasks.clear()
            self.session.exported = False
            self._refresh_tasks()

    def move_task(self, delta):
        self._require_no_edit()
        index = self.session.tasks.index(self.selected_task())
        if 0 <= index + delta < len(self.session.tasks):
            self.session.tasks.insert(index + delta, self.session.tasks.pop(index))
            self.session.exported = False
            self._refresh_tasks(index + delta)

    def save_tasks(self):
        self._require_no_edit()
        path = filedialog.asksaveasfilename(parent=self.root, filetypes=JSON_FILES,
                                            initialfile="轉換任務配置.json", defaultextension=".json")
        if path:
            configs = [task.configuration() for task in self.session.tasks]
            write_json(Path(path), {"config_version": CONFIG_VERSION, "tasks": configs})
            self.config["task_config"] = configs
            self.persist()
            self.status_var.set("已儲存任務配置")

    def load_tasks(self):
        self._require_no_edit()
        self._require_workbook()
        path = filedialog.askopenfilename(parent=self.root, filetypes=JSON_FILES)
        if not path:
            return
        self.session.verify_source()
        payload = read_json(Path(path))
        configs = validate_task_config(payload.get("tasks") if isinstance(payload, dict) else payload, self.sheets)
        if self.session.tasks and not messagebox.askyesno(
            "載入任務配置", "載入配置會取代目前任務並清除暫存結果，要繼續嗎？", parent=self.root
        ):
            return
        self._discard_task_previews()
        self.session.load(configs, self.sheets)
        self.config["task_config"] = configs
        self.persist()
        self._refresh_tasks()
        self.status_var.set("已載入任務配置，請重新執行轉換")

    def preview_current(self):
        self._require_workbook()
        self._preview(None)

    def preview_task(self):
        self._require_workbook()
        self._preview(self.selected_task())

    def _preview(self, task):
        window = self.previews.get(task)
        if window is None:
            window = self.previews[task] = PreviewWindow(
                self.root, lambda win: self._action(lambda: self.refresh_preview(task, win), parent=win.window),
                lambda win: self.previews.pop(task, None),
            )
        window.window.lift()
        self.refresh_preview(task, window)

    def refresh_preview(self, task, window):
        self._require_workbook()
        window.invalidate("正在掃描完整欄位…")
        path = self.session.path
        sheet = self.sheet_var.get() if task is None else task.sheet
        try:
            settings = self.settings() if task is None else deepcopy(task.settings)
        except ValueError:
            window.invalidate("轉換設定有誤，請修正後重新預覽。")
            raise

        def done(scan):
            if self.previews.get(task) is not window:
                return
            if task is None:
                try:
                    unchanged = self.sheet_var.get() == sheet and self.settings() == settings
                except ValueError:
                    unchanged = False
            else:
                unchanged = task in self.session.tasks and task.settings == settings and task.sheet == sheet
            if not unchanged or self.session.path != path:
                window.invalidate()
                return
            window.show(scan, settings)
            self.status_var.set(f"預覽完成，共掃描 {scan.total:,} 格")

        def failed(exc):
            if self.previews.get(task) is window:
                window.invalidate(f"無法預覽：{exc}")

        def display_progress(done, total):
            if self.previews.get(task) is window:
                window.summary.set(f"正在掃描完整欄位… {done:,} / {total:,} 格")

        self._background("正在掃描完整欄位…", lambda progress: self.session.scan(sheet, settings, progress),
                         done, failed, display_progress)

    def _discard_task_previews(self):
        for task, window in list(self.previews.items()):
            if task is not None:
                window.close()

    def _close_previews(self):
        for window in list(self.previews.values()):
            window.close()

    def run_tasks(self, tasks):
        self._require_no_edit()
        self._require_workbook()
        chosen = [task for task in tasks if task.status != DONE]
        if not chosen:
            self.status_var.set("選取的任務已完成" if tasks else "請先加入任務")
            return
        jobs = [(task, task.sheet, deepcopy(task.settings)) for task in chosen]
        self.session.exported = False

        def execute(progress):
            for index, (task, sheet, settings) in enumerate(jobs, 1):
                self.events.put(("task", task, RUNNING, None))
                try:
                    result = self.session.scan(sheet, settings, progress)
                    failed = result.count("轉換失敗")
                    self.events.put(("task", task, FAILED if failed else DONE, None if failed else result))
                    if failed:
                        self.events.put(("issue", task.name, f"{failed:,} 格轉換失敗，請開啟任務預覽檢查。"))
                except Exception as exc:
                    self.events.put(("task", task, FAILED, None))
                    self.events.put(("issue", task.name, str(exc)))
                self.events.put(("batch", index, len(jobs)))

        def finished(_result):
            failed = sum(task.status == FAILED for task in chosen)
            self.status_var.set(f"已完成 {len(chosen) - failed} 項，失敗 {failed} 項")
            if self.issues:
                messagebox.showwarning("部分任務轉換失敗", "\n".join(self.issues), parent=self.root)

        self._background("正在執行任務…", execute, finished)

    def export(self):
        self._require_no_edit()
        self._require_workbook()
        if not self.session.tasks or any(task.status != DONE or task.result is None for task in self.session.tasks):
            raise ValueError("所有任務都須成功轉換後才能輸出")
        ignored = [task.result.statistics.ignored_cells for task in self.session.tasks]
        if any(ignored) and not messagebox.askyesno(
            "確認忽略內容",
            f"{sum(count > 0 for count in ignored):,} 項任務有忽略內容，"
            f"共影響 {sum(ignored):,} 筆儲存格（各任務分別計算）。"
            "\n可在各任務的「忽略內容統計」查看明細。是否繼續輸出？",
            parent=self.root,
        ):
            return
        path = self.session.path
        if path.suffix.lower() == ".xlsm" and has_vba(path) and not messagebox.askyesno(
            "Excel 巨集提醒", "將保留 VBA 巨集。插入欄位可能影響巨集中寫死的欄位位置，"
            "請在輸出後確認巨集。要繼續嗎？", parent=self.root
        ):
            return
        suffix = path.suffix.lower()
        name = filedialog.asksaveasfilename(
            parent=self.root, defaultextension=suffix, filetypes=[("Excel 活頁簿", f"*{suffix}")],
            initialfile=f"{path.stem}_轉換完成_{datetime.now():%Y%m%d_%H%M%S}{suffix}",
            confirmoverwrite=False,
        )
        if not name:
            return
        destination = Path(name)
        if destination.resolve() == path.resolve() or (destination.exists() and path.samefile(destination)):
            raise ValueError("輸出檔不可覆蓋原始 Excel")
        expected = file_version(destination)
        if expected is not None and not messagebox.askyesno(
            "覆蓋既有檔案", f"輸出檔案已存在，確定覆蓋？\n{destination}", parent=self.root,
        ):
            return

        def exported(_result):
            self.session.exported = True
            self.status_var.set("Excel 輸出完成")
            messagebox.showinfo("輸出成功", f"已儲存至\n{name}", parent=self.root)

        def prepared(result):
            plan, (replaced, affected) = result
            warnings = []
            if replaced:
                warnings.append("以下儲存格的公式將被取代，例如 " + "、".join(replaced))
            if affected:
                warnings.append("以下公式的計算可能受影響，例如 " + "、".join(affected))
            if warnings and not messagebox.askyesno(
                "確認公式影響", "\n".join(warnings) + "\n是否繼續輸出？", parent=self.root,
            ):
                self.status_var.set("已取消輸出")
                return
            self._background("正在輸出 Excel…", lambda _: self.session.export(
                destination, plan=plan, expected_destination=expected,
            ), exported)

        self._background("正在檢查寫入範圍及公式…", lambda _: self.session.prepare_export(), prepared)

    def _background(self, message, work, success, failure=None, display_progress=None):
        self.busy = True
        self.issues = []
        self.status_var.set(message)
        self.progress.configure(maximum=1, value=0)

        def worker():
            try:
                result = work(lambda done, total: self.events.put(("progress", done, total)))
                self.events.put(("done", result))
            except Exception as exc:
                self.events.put(("error", exc))

        threading.Thread(target=worker, daemon=True).start()
        self.root.after(45, self._poll, success, failure, display_progress)

    def _poll(self, success, failure, display_progress):
        # Tk 操作全部留在主執行緒，固定批量避免大量進度訊息阻塞畫面。
        for _ in range(200):
            try:
                event, *data = self.events.get_nowait()
            except queue.Empty:
                break
            if event == "progress":
                done, total = data
                self.progress.configure(maximum=max(total, 1), value=done)
                if display_progress:
                    display_progress(done, total)
            elif event == "task":
                task, task.status, task.result = data
                self._refresh_tasks()
            elif event == "issue":
                self.issues.append("：".join(data))
            elif event == "batch":
                self.status_var.set(f"已處理 {data[0]} / {data[1]} 項任務")
            else:
                self.busy = False
                if event == "done":
                    success(data[0])
                else:
                    self.status_var.set("操作失敗")
                    if failure:
                        failure(data[0])
                    else:
                        messagebox.showerror("操作失敗", str(data[0]), parent=self.root)
                return
        self.root.after(45, self._poll, success, failure, display_progress)

    def close(self):
        if self.busy:
            self.root.bell()
            return
        if self.editing is not None and not messagebox.askyesno(
            "任務尚未儲存", "要放棄目前的任務修改嗎？", parent=self.root
        ):
            return
        if self.session.has_unexported and not messagebox.askyesno(
            "結果尚未輸出", "關閉會清除尚未輸出的暫存結果，是否繼續？", parent=self.root
        ):
            return
        try:
            self.persist()
        except OSError as exc:
            if not messagebox.askyesno("無法儲存設定", f"{exc}\n仍要關閉嗎？", parent=self.root):
                return
        if self.save_id is not None:
            self.root.after_cancel(self.save_id)
        self._close_previews()
        self.root.destroy()


def launch_with_splash() -> None:
    """用同一個 Tk 視窗呈現快速檢查並初始化主畫面。"""
    root = tk.Tk()
    root.title("程式啟動檢查")
    root.geometry("420x140")
    splash = ttk.Frame(root, padding=20)
    splash.pack(fill="both", expand=True)
    ttk.Label(splash, text=APP_NAME).pack()
    status = ttk.Label(splash, text="正在啟動…")
    status.pack(pady=8)
    bar = ttk.Progressbar(splash, maximum=6)
    bar.pack(fill="x")

    def progress(item, count):
        status.configure(text=f"{item['name']}　{item['message']}")
        bar.configure(value=count)
        root.update_idletasks()

    def start():
        try:
            results, config = run_startup_check(progress)
            failed = [item["message"] for item in results if item["status"] == "FAIL"]
            if failed:
                raise ValueError("\n".join(failed))
            progress({"name": "GUI", "message": "正在初始化主畫面"}, 6)
            splash.destroy()
            MainWindow(root, config)
        except Exception as exc:
            messagebox.showerror("程式啟動檢查失敗", str(exc), parent=root)
            root.destroy()

    root.after_idle(start)
    root.mainloop()
