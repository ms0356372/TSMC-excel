"""啟動及打包後共用的自我檢查。"""
from __future__ import annotations

import os
import sys
from contextlib import closing
import tempfile
import traceback
from pathlib import Path

from openpyxl import Workbook, load_workbook
from config_manager import get_app_dir, load_config
from excel_com import ExcelApplication
from excel_processor import transform_cell
from file_drop import verify_file_drop
from logger import self_check_logging
from version import APP_VERSION


def _run_checks(checks, callback=None):
    with self_check_logging() as log:
        results: list[dict[str, str]] = []

        def check(name, action):
            try:
                status, message = action()
            except Exception as exc:
                status, message = "FAIL", str(exc); log.error("%s failed\n%s", name, traceback.format_exc())
            item = {"name": name, "status": status, "message": message}; results.append(item)
            log.info("[%s] %s: %s", status, name, message)
            if callback: callback(item, len(results))
        for name, action in checks:
            check(name, action)
        return results


def run_startup_check(callback=None):
    """檢查主畫面所需項目，將已讀取的設定交給 GUI。"""
    config = None

    def read_config():
        nonlocal config
        config, repaired = load_config()
        return ("WARNING", "設定損壞，已備份並重建") if repaired else ("PASS", "正常")

    results = _run_checks((
        ("程式版本", lambda: ("PASS", f"v{APP_VERSION}")),
        ("必要模組", lambda: ("PASS", "Tkinter／ttk、openpyxl 已載入")),
        ("設定資料夾", _check_directory),
        ("設定檔", read_config),
        ("設定寫入權限", lambda: _check_write(get_app_dir())),
    ), callback)
    return results, config


def run_self_check(callback=None, *, check_drag_drop=False) -> list[dict[str, str]]:
    """逐項診斷，提供獨立打包及手動驗證。"""
    checks = [
        ("程式版本", lambda: ("PASS", f"v{APP_VERSION}")),
        ("設定資料夾", _check_directory),
        ("設定檔", _check_config),
        ("Excel 模組", lambda: ("PASS", "openpyxl 正常")),
        ("Microsoft Excel COM", _check_excel_com),
        ("核心轉換", _check_transform),
        ("寫入權限", _check_write),
        ("暫存 Excel、中文與前導零", _check_excel),
        ("未知代碼與重複值", _check_edges),
    ]
    if check_drag_drop or sys.platform in ("win32", "darwin") or os.environ.get("DISPLAY"):
        checks.append(("Excel 拖放", lambda: ("PASS", f"已註冊 TkDND {verify_file_drop()} 檔案拖放")))
    else:
        checks.append(("Excel 拖放", lambda: ("WARNING", "此環境沒有桌面顯示可供檢查拖放。")))
    return _run_checks(checks, callback)


def _check_directory():
    get_app_dir().mkdir(parents=True, exist_ok=True); return "PASS", str(get_app_dir())


def _check_config():
    _, repaired = load_config(); return ("WARNING", "設定損壞，已備份並重建") if repaired else ("PASS", "正常")


def _check_excel_com():
    if sys.platform != "win32":
        return "WARNING", "此平台可使用預覽及轉換，正式輸出需要 Windows 桌面版 Microsoft Excel。"
    with ExcelApplication() as excel:
        version = excel.app.Version
    return "PASS", f"Microsoft Excel {version} 可啟動"


def _check_transform():
    rules = {"99": "一般", "02": "噪音", "03": "游離輻射"}
    assert transform_cell("03;99;02", rules, ";", ";", list(rules)) == "一般;噪音;游離輻射"
    return "PASS", "排序正確"


def _check_write(directory=None):
    with tempfile.NamedTemporaryFile(prefix="excel_tool_", dir=directory) as stream:
        stream.write(b"ok")
    return "PASS", "資料夾可寫入"


def _check_excel():
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / "中文測試.xlsx"
        book = Workbook()
        try:
            book.active.append(("中文測試", "02"))
            book.save(path)
        finally:
            book.close()
        with path.open("rb") as stream, closing(load_workbook(stream, read_only=True)) as loaded:
            with closing(loaded.active.iter_rows(min_row=1, max_row=1, values_only=True)) as rows:
                assert next(rows) == ("中文測試", "02")
    return "PASS", "建立、儲存、讀取正常"


def _check_edges():
    rules = {"99": "一般", "02": "噪音"}
    assert transform_cell("99;88;99;02", rules, ";", ";", list(rules)) == "一般;噪音;88"
    assert transform_cell("99;88", rules, ";", ";", list(rules), False) == "一般"
    assert transform_cell(
        "99;88", rules, ";", ";", list(rules), False, append_enabled=True, append_text="MHQ"
    ) == "一般;MHQ"
    return "PASS", "處理正確"


def write_result_file(path: Path, results: list[dict[str, str]]) -> None:
    """供 windowed EXE 將結果可靠交回 BAT。"""
    passed = not any(x["status"] == "FAIL" for x in results)
    lines = ["PASS" if passed else "FAIL"] + [f'[{x["status"]}] {x["name"]}: {x["message"]}' for x in results]
    path.parent.mkdir(parents=True, exist_ok=True); path.write_text("\n".join(lines), encoding="utf-8")
