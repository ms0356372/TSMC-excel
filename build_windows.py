"""Windows EXE 自動建置器。

BAT 僅負責尋找 Python 與保留視窗；實際流程放在 Python，避免 cmd 對中文路徑、
括號及 ERRORLEVEL 的解析差異造成雙擊後無訊息結束。
"""
from __future__ import annotations

import argparse
import json
import platform
import sysconfig
from contextlib import contextmanager
from importlib import metadata
from time import perf_counter
import os
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime
from pathlib import Path

from version import APP_NAME, APP_VERSION

ROOT = Path(__file__).resolve().parent
LOG_PATH = ROOT / "build_log.txt"
EXE_PATH = ROOT / "dist" / f"{APP_NAME}.exe"
RELEASE_PATH = ROOT / "release" / f"{APP_NAME}_v{APP_VERSION}.exe"
SPEC_PATH = ROOT / f"{APP_NAME}.spec"
PACKAGER_OPTIONS = ("--onefile", "--windowed", "--noconfirm", "--name", APP_NAME,
                    "--hidden-import", "pythoncom", "--hidden-import", "pywintypes",
                    "--hidden-import", "win32com.client", "main.py")


class BuildFailure(RuntimeError):
    """代表某個建置階段未通過。"""


def show(message: str = "") -> None:
    """同時顯示並立即寫入建置紀錄。"""
    print(message, flush=True)
    with LOG_PATH.open("a", encoding="utf-8") as log:
        log.write(message + "\n")


def run(command: list[str], stage: str, *, env=None) -> None:
    """即時轉送子程序輸出，失敗時中止後續建置。"""
    show(f"COMMAND: {subprocess.list2cmdline(command)}")
    with LOG_PATH.open("a", encoding="utf-8") as log, subprocess.Popen(
        command,
        cwd=ROOT,
        env={**os.environ, "PYTHONIOENCODING": "utf-8", **(env or {})},
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
    ) as process:
        assert process.stdout is not None
        for line in process.stdout:
            print(line, end="", flush=True)
            log.write(line)
        code = process.wait()
    if code:
        raise BuildFailure(f"{stage} 失敗（exit code {code}）")


def remove_old_outputs() -> None:
    """清除 PyInstaller 暫存產物，保留已驗證的 release。"""
    for folder in (ROOT / "build", ROOT / "dist"):
        if folder.exists():
            shutil.rmtree(folder)
    if SPEC_PATH.exists():
        SPEC_PATH.unlink()


def verify_executable() -> None:
    """同時確認 windowed EXE 回傳的結束碼及本次專屬結果檔。"""
    with tempfile.TemporaryDirectory(prefix="excel_tool_build_") as folder:
        result_path = Path(folder) / "self-test.txt"
        try:
            process = subprocess.run(
                [str(EXE_PATH), "--self-test", "--check-drag-drop", "--result-file", str(result_path)],
                cwd=ROOT, timeout=90,
            )
        except subprocess.TimeoutExpired as exc:
            raise BuildFailure("EXE Self Test 執行逾時") from exc
        content = result_path.read_text(encoding="utf-8-sig") if result_path.is_file() else ""
        if content:
            show(content.rstrip())
        if process.returncode or not content.splitlines() or content.splitlines()[0].strip() != "PASS":
            raise BuildFailure(f"EXE Self Test 未通過（exit code {process.returncode}）")


def publish_executable():
    RELEASE_PATH.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=RELEASE_PATH.parent, suffix=".tmp", delete=False) as stream:
        temporary = Path(stream.name)
    try:
        shutil.copy2(EXE_PATH, temporary)
        temporary.replace(RELEASE_PATH)
    finally:
        temporary.unlink(missing_ok=True)


def report_large_executable():
    show("[警告] EXE 超過 50 MB。單檔封裝包含 Python、Tcl/Tk 及相依檔案。")
    try:
        from PyInstaller.archive.readers import CArchiveReader

        entries = CArchiveReader(str(RELEASE_PATH)).toc
        largest = sorted(entries.items(), key=lambda item: item[1][1], reverse=True)[:5]
        for name, (_, compressed, *_rest) in largest:
            show(f"  {name}：{compressed / 1024 / 1024:.1f} MB（壓縮後）")
    except Exception as exc:
        show(f"無法讀取封裝清單：{exc}")


def installed_requirements(path):
    """檢查目前平台需要的套件與其相依版本，回報不符合條件的項目。"""
    try:
        from packaging.requirements import Requirement
    except ImportError:
        from pip._vendor.packaging.requirements import Requirement

    pending = [(Requirement(line), "") for raw in path.read_text(encoding="utf-8").splitlines()
               if (line := raw.split("#", 1)[0].strip())]
    versions, unmet, visited = {}, set(), set()
    while pending:
        requirement, extra = pending.pop()
        if requirement.marker and not requirement.marker.evaluate({"extra": extra}):
            continue
        key = (str(requirement), extra)
        if key in visited:
            continue
        visited.add(key)
        try:
            dist = metadata.distribution(requirement.name)
        except metadata.PackageNotFoundError:
            unmet.add(str(requirement))
            continue
        if dist.version not in requirement.specifier:
            unmet.add(str(requirement))
            continue
        versions[dist.metadata["Name"].lower()] = dist.version
        for item in dist.requires or ():
            pending.extend((Requirement(item), name) for name in ("", *sorted(requirement.extras)))
    return versions, sorted(unmet)


def ensure_dependencies():
    requirements = ROOT / "requirements.txt"
    versions, unmet = installed_requirements(requirements)
    if unmet:
        show("需要安裝或更新 " + "、".join(unmet))
        run([sys.executable, "-m", "pip", "install", "-r", str(requirements)], "套件安裝")
        versions, unmet = installed_requirements(requirements)
        if unmet:
            raise BuildFailure("相依套件版本仍不符合需求 " + "、".join(unmet))
    else:
        show("已安裝套件符合需求，略過 pip install")
    show("套件版本 " + "、".join(f"{name}={version}" for name, version in sorted(versions.items())))
    return versions


@contextmanager
def timed_stage(title):
    show(title)
    start = perf_counter()
    try:
        yield
    finally:
        show(f"{title}　耗時 {perf_counter() - start:.2f} 秒")


def prepare_packager(versions, *, full):
    build_dir = ROOT / "build"
    signature_file = build_dir / "environment.json"
    signature = json.dumps({
        "executable": str(Path(sys.executable).resolve()),
        "prefix": sys.prefix, "python": sys.version,
        "abi": sysconfig.get_config_var("SOABI"), "platform": platform.platform(),
        "versions": versions, "options": PACKAGER_OPTIONS,
        "requirements": (ROOT / "requirements.txt").read_text(encoding="utf-8"),
    }, sort_keys=True)
    if full:
        remove_old_outputs()
    elif not signature_file.is_file() or signature_file.read_text(encoding="utf-8") != signature:
        show("建置環境或打包設定已變更，清除本專案快取")
        remove_old_outputs()
    else:
        EXE_PATH.unlink(missing_ok=True)
    build_dir.mkdir(parents=True, exist_ok=True)
    signature_file.write_text(signature, encoding="utf-8")
    return {"PYINSTALLER_CONFIG_DIR": str(build_dir / "pyinstaller-cache")}


def build(check_only: bool = False, *, full=False) -> None:
    """兩種模式均測試、打包及驗證，最後才發布 EXE。"""
    LOG_PATH.write_text(
        f"Build started: {datetime.now():%Y-%m-%d %H:%M:%S}\n"
        f"Working directory: {ROOT}\n",
        encoding="utf-8",
    )
    start = perf_counter()
    try:
        _build(check_only, full=full)
    finally:
        show(f"總建置耗時 {perf_counter() - start:.2f} 秒")


def _build(check_only, *, full):
    python = sys.executable
    show("完整打包" if full else "快速打包")
    with timed_stage("[1/7] 檢查 Python 與相依套件"):
        show(sys.version.replace(os.linesep, " "))
        versions = ensure_dependencies()
        imports = "import tkinter, openpyxl, PyInstaller, tkinterdnd2"
        if os.name == "nt":
            imports += ", pythoncom, pywintypes, win32com.client"
        run([python, "-c", imports], "套件匯入")
    with timed_stage("[2/7] 執行自動測試"):
        run([python, "-m", "unittest", "discover", "-v"], "自動測試")
    with timed_stage("[3/7] 執行 Python Self Test"):
        run([python, "main.py", "--self-test"], "Python Self Test")
    if check_only:
        show("CHECK ONLY: PASS")
        return
    if os.name != "nt":
        raise BuildFailure("PyInstaller Windows EXE 必須在 Windows 執行")
    with timed_stage("[4/7] 準備本專案建置快取"):
        environment = prepare_packager(versions, full=full)
    with timed_stage("[5/7] 建立 EXE"):
        clean = ["--clean"] if full else []
        run([python, "-m", "PyInstaller", *clean, *PACKAGER_OPTIONS], "PyInstaller", env=environment)
        if not EXE_PATH.is_file() or EXE_PATH.stat().st_size == 0:
            raise BuildFailure(f"找不到有效 EXE：{EXE_PATH}")
        show(f"[成功] {EXE_PATH}")
    with timed_stage("[6/7] 執行 EXE Self Test"):
        verify_executable()
    with timed_stage("[7/7] 發布驗證結果"):
        publish_executable()
    size_mb = RELEASE_PATH.stat().st_size / 1024 / 1024
    show("=" * 40)
    show("BUILD SUCCESS")
    show(f"版本：v{APP_VERSION}")
    show(f"正式 EXE：{RELEASE_PATH}")
    show(f"EXE 大小：{size_mb:.1f} MB")
    if size_mb > 50:
        report_large_executable()


def choose_build_mode() -> str:
    print("[1] 快速打包（預設）\n[2] 完整打包\n[0] 離開")
    while True:
        try:
            choice = input("請選擇 [1]：").strip() or "1"
        except EOFError:
            return "0"
        if choice in ("0", "1", "2"):
            return choice
        print("請輸入 1、2 或 0。")


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--check-only", action="store_true", help="只跑打包前檢查")
    parser.add_argument("--full", action="store_true", help="清除本專案快取後完整打包")
    parser.add_argument("--interactive", action="store_true", help="顯示互動選單（未指定其他模式時）")
    args = parser.parse_args()
    try:
        full = args.full
        if args.interactive and not (args.full or args.check_only):
            choice = choose_build_mode()
            if choice == "0":
                return 0
            full = choice == "2"
        build(args.check_only, full=full)
        return 0
    except Exception as exc:
        show(f"[失敗] {exc}")
        show(f"詳細資訊：{LOG_PATH}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
