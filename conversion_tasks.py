"""一份活頁簿的任務設定與記憶體暫存。"""
from __future__ import annotations

from collections import OrderedDict
from dataclasses import dataclass
from hashlib import file_digest
from pathlib import Path
import json

from config_manager import validate_task_config
from excel_com import build_plan, formula_warnings
from excel_processor import Scan, export_excel, scan_excel, validate_excel_text

PENDING = "待轉換"
RUNNING = "轉換中"
DONE = "已轉換"
STALE = "需要重新轉換"
FAILED = "轉換失敗"


def workbook_digest(path):
    with path.open("rb") as stream:
        return file_digest(stream, "sha256").digest()


@dataclass(eq=False)
class Task:
    name: str
    sheet: str
    settings: dict
    status: str = PENDING
    result: Scan | None = None

    def configuration(self):
        return validate_task_config([{
            "name": self.name, "sheet": self.sheet, "settings": self.settings,
        }])[0]


class TaskSession:
    def __init__(self):
        self.path: Path | None = None
        self.digest: bytes | None = None
        self.tasks: list[Task] = []
        self._scans = OrderedDict()
        self.exported = False

    def open(self, path, digest):
        self.path, self.digest = path, digest
        self.tasks.clear()
        self._scans.clear()
        self.exported = False

    @property
    def has_unexported(self):
        return not self.exported and any(task.result is not None for task in self.tasks)

    def verify_source(self):
        if self.path is None:
            raise ValueError("請先匯入 Excel")
        try:
            current = workbook_digest(self.path)
        except OSError:
            current = None
        if current != self.digest:
            self._scans.clear()
            raise ValueError("原始 Excel 已變更或無法讀取，請重新匯入後再轉換")

    def add(self, config):
        task = Task(**validate_task_config([config])[0])
        self.tasks.append(task)
        self.exported = False
        return task

    def replace_config(self, task, config):
        updated = Task(**validate_task_config([config])[0])
        if task.name != updated.name or task.sheet != updated.sheet or task.settings != updated.settings:
            if task.status != PENDING:
                task.status = STALE
            task.result = None
            self.exported = False
        task.name, task.sheet, task.settings = updated.name, updated.sheet, updated.settings

    def load(self, configs, sheets):
        self.tasks[:] = [Task(**data) for data in validate_task_config(configs, sheets)]
        self.exported = False

    def scan(self, sheet, settings, progress=None):
        self.verify_source()
        options = {key: settings[key] for key in (
            "start_cell", "rules", "input_delimiter", "output_delimiter",
            "unknown_behavior", "remove_duplicates", "input_enabled", "output_enabled",
        )}
        options.update(append_enabled=settings.get("append_enabled", False),
                       append_text=settings.get("append_text", ""))
        key = (sheet, json.dumps(options, sort_keys=True, ensure_ascii=False))
        cached = self._scans.get(key)
        if cached is not None:
            self._scans.move_to_end(key)
            return cached
        scan = scan_excel(self.path, sheet, progress=progress, **options)
        self.verify_source()
        self._scans[key] = scan
        if len(self._scans) > 4:
            self._scans.popitem(last=False)
        return scan

    def _jobs(self):
        if not self.tasks or any(task.status != DONE or task.result is None for task in self.tasks):
            raise ValueError("所有任務都須成功轉換後才能輸出")
        return [(task.result, task.settings["result_header"], task.settings["create_header"],
                 task.settings["write_mode"]) for task in self.tasks]

    def prepare_export(self):
        self.verify_source()
        plan = build_plan(self._jobs(), validate_excel_text)
        return plan, formula_warnings(self.path, plan)

    def export(self, destination, *, plan=None, expected_destination=...):
        export_excel(self.path, destination, self._jobs(), verify_source=self.verify_source,
                     plan=plan, expected_destination=expected_destination)
