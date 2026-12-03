"""一份活頁簿的任務設定與記憶體暫存。"""
from __future__ import annotations

from dataclasses import dataclass
from hashlib import file_digest
from pathlib import Path

from config_manager import validate_task_config
from excel_processor import Scan, export_excel, scan_excel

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
        self.exported = False

    def open(self, path, digest):
        self.path, self.digest = path, digest
        self.tasks.clear()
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
        scan = scan_excel(
            self.path, sheet, progress=progress,
            append_enabled=settings.get("append_enabled", False),
            append_text=settings.get("append_text", ""),
            **{key: settings[key] for key in (
                "start_cell", "rules", "input_delimiter", "output_delimiter",
                "unknown_behavior", "remove_duplicates", "input_enabled", "output_enabled",
            )},
        )
        self.verify_source()
        return scan

    def export(self, destination, *, append=False):
        if not self.tasks or any(task.status != DONE or task.result is None for task in self.tasks):
            raise ValueError("所有任務都須成功轉換後才能輸出")
        export_excel(self.path, destination, [
            (task.result, task.settings["result_header"], task.settings["create_header"])
            for task in self.tasks
        ], verify_source=self.verify_source, append=append)
