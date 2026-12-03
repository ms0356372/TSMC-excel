"""使用者設定、版本遷移及可攜式 JSON。"""
from __future__ import annotations

import json
import os
import shutil
from copy import deepcopy
from datetime import datetime
from pathlib import Path
from tempfile import NamedTemporaryFile

from excel_com import INSERT_RIGHT, REPLACE_SOURCE
from excel_processor import parse_start_cell, validate_excel_text
from rule_manager import validate_rules

CONFIG_VERSION = 4
WRITE_MODE_LABELS = {INSERT_RIGHT: "在來源欄位右側新增一欄", REPLACE_SOURCE: "取代原本欄位"}
DEFAULT_SETTINGS = {
    "start_cell": "E4", "input_delimiter": ";", "output_delimiter": ";",
    "input_enabled": True, "output_enabled": True,
    "append_enabled": False, "append_text": "",
    "remove_duplicates": True, "unknown_behavior": "keep",
    "result_header": "特殊作業轉換", "create_header": True, "write_mode": INSERT_RIGHT,
    "rules": [{"source": "99", "target": "一般"}, {"source": "02", "target": "噪音"},
              {"source": "03", "target": "游離輻射"}],
}
DEFAULT_CONFIG = {
    **DEFAULT_SETTINGS, "config_version": CONFIG_VERSION, "last_sheet": "",
    "templates": {}, "active_template": "", "task_config": [],
}


def get_app_dir() -> Path:
    base = Path(os.environ.get("APPDATA", Path.home() / ".config"))
    return base / "ExcelTransformTool"


def get_config_path() -> Path:
    return get_app_dir() / "config.json"


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def write_json(path, payload):
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = None
    try:
        with NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent,
                                suffix=".tmp", delete=False) as stream:
            temp = Path(stream.name)
            json.dump(payload, stream, ensure_ascii=False, indent=2)
        temp.replace(path)
    finally:
        if temp:
            temp.unlink(missing_ok=True)


def validate_settings(data, *, validate_input=True):
    if not isinstance(data, dict):
        raise ValueError("轉換設定必須是物件")
    settings = {key: deepcopy(data.get(key, default)) for key, default in DEFAULT_SETTINGS.items()}
    if settings["write_mode"] not in (INSERT_RIGHT, REPLACE_SOURCE):
        raise ValueError("結果寫入方式無效")
    if settings["write_mode"] == REPLACE_SOURCE and "create_header" not in data:
        settings["create_header"] = False
    for key in ("start_cell", "input_delimiter", "output_delimiter", "result_header", "append_text"):
        if not isinstance(settings[key], str):
            raise ValueError("欄位、分隔符、欄標題及附加字串必須為文字")
    for key in ("input_enabled", "output_enabled", "remove_duplicates", "create_header", "append_enabled"):
        if type(settings[key]) is not bool:
            raise ValueError("勾選設定必須為布林值")
    if settings["unknown_behavior"] not in ("keep", "ignore"):
        raise ValueError("未知代碼處理方式無效")
    if validate_input:
        settings["start_cell"] = settings["start_cell"].strip().upper()
        parse_start_cell(settings["start_cell"])
        for direction, name in (("input", "輸入"), ("output", "輸出")):
            if settings[direction + "_enabled"] and not settings[direction + "_delimiter"]:
                raise ValueError(f"啟用的{name}分隔符不可空白")
        if settings["create_header"]:
            validate_excel_text(settings["result_header"])
        if settings["append_enabled"]:
            if not settings["append_text"]:
                raise ValueError("統一附加字串不可空白")
            validate_excel_text(settings["append_text"])
    settings["rules"] = validate_rules(settings["rules"])
    return settings


def validate_name(name, label="名稱"):
    if not isinstance(name, str) or not name.strip():
        raise ValueError(f"{label}不可空白")
    return name.strip()


def template_payload(name, settings):
    return {"name": validate_name(name, "模板名稱"), "settings": validate_settings(settings)}


def validate_task_config(entries, sheets=None):
    if not isinstance(entries, list):
        raise ValueError("任務配置必須是陣列")
    result = []
    for index, entry in enumerate(entries, 1):
        try:
            if not isinstance(entry, dict):
                raise ValueError("任務必須是物件")
            name = validate_name(entry.get("name"), "任務名稱")
            validate_name(entry.get("sheet"), "工作表")
            # Excel 可用含首尾空白的工作表名稱。
            sheet = entry["sheet"]
            if sheets is not None and sheet not in sheets:
                raise ValueError(f"找不到工作表「{sheet}」")
            settings = entry.get("settings")
            if not isinstance(settings, dict) or "start_cell" not in settings:
                raise ValueError("缺少開始儲存格設定")
            settings = validate_settings(settings)
            result.append({"name": name, "sheet": sheet, "settings": settings})
        except ValueError as exc:
            raise ValueError(f"第 {index} 筆任務：{exc}") from None
    return result


def _validate_config(raw):
    if not isinstance(raw, dict):
        raise ValueError("設定根節點必須是物件")
    templates = raw.get("templates", {})
    if not isinstance(templates, dict):
        raise ValueError("模板設定必須是物件")
    checked = {}
    for name, settings in templates.items():
        payload = template_payload(name, settings)
        if payload["name"] in checked:
            raise ValueError("模板名稱重複")
        checked[payload["name"]] = payload["settings"]
    active = raw.get("active_template", "")
    last_sheet = raw.get("last_sheet", "")
    if not isinstance(active, str) or not isinstance(last_sheet, str):
        raise ValueError("上次使用的模板與工作表名稱必須是文字")
    return {
        **validate_settings(raw, validate_input=False), "config_version": CONFIG_VERSION,
        "last_sheet": last_sheet, "templates": checked,
        "active_template": active if active in checked else "",
        "task_config": validate_task_config(raw.get("task_config", [])),
    }


def save_config(config: dict, path: Path | None = None) -> Path:
    target = path or get_config_path()
    write_json(target, _validate_config(config))
    return target


def load_config(path: Path | None = None) -> tuple[dict, bool]:
    target = path or get_config_path()
    if not target.exists():
        save_config(DEFAULT_CONFIG, target)
        return deepcopy(DEFAULT_CONFIG), False
    try:
        raw = read_json(target)
        if not isinstance(raw, dict):
            raise ValueError("設定根節點必須是物件")
        version = raw.get("config_version", 1)
        if type(version) is not int or version < 1:
            raise ValueError("設定版本無效")
        if version > CONFIG_VERSION:
            raise RuntimeError("設定檔由較新版本建立，請用相容版本開啟")
        merged = _validate_config(raw)
    except (ValueError, TypeError):
        backup = target.with_name(f"config_corrupted_{datetime.now():%Y%m%d_%H%M%S_%f}.json")
        target.replace(backup)
        save_config(DEFAULT_CONFIG, target)
        return deepcopy(DEFAULT_CONFIG), True
    if version < CONFIG_VERSION:
        if version == 1 and merged["output_delimiter"] == "" and "output_enabled" not in raw:
            # 舊版以空的輸出分隔符表示直接串接。
            merged["output_enabled"] = False
        backup = target.with_name(f"config_v{version}_backup_{datetime.now():%Y%m%d_%H%M%S_%f}.json")
        shutil.copy2(target, backup)
        save_config(merged, target)
    return merged, False
