"""打包檢查與發佈流程的跨平台測試。"""
import io
import logging
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import build_windows
from logger import get_logger
from main import main
from self_check import run_self_check, run_startup_check


class BuildWorkflow(unittest.TestCase):
    def test_batch_launcher_is_ascii_crlf_and_calls_interactive_entry(self):
        contents = (build_windows.ROOT / "build_exe.bat").read_bytes()
        source = contents.decode("ascii")
        self.assertTrue(source.endswith("\r\n"))
        self.assertNotRegex(source.replace("\r\n", ""), r"[\r\n]")
        self.assertIn("build_windows.py --interactive", source)

    @unittest.skipUnless(os.name == "nt", "需要 Windows CMD")
    def test_batch_launcher_changes_directory_and_returns_python_exit_code(self):
        with tempfile.TemporaryDirectory(prefix="build launcher ") as folder:
            parent = Path(folder)
            project = parent / "project"
            project.mkdir()
            shutil.copyfile(build_windows.ROOT / "build_exe.bat", project / "build_exe.bat")
            (project / "build_windows.py").write_text(
                "import os, sys\n"
                "from pathlib import Path\n"
                "assert sys.argv[1:] == ['--interactive']\n"
                "assert Path.cwd() == Path(__file__).resolve().parent\n"
                "Path('called.txt').touch()\n"
                "sys.exit(int(os.environ['TSMC_TEST_BUILD_EXIT']))\n",
                encoding="ascii",
            )
            for code in (0, 7):
                with self.subTest(code=code):
                    called = project / "called.txt"
                    called.unlink(missing_ok=True)
                    process = subprocess.run(
                        [os.environ["COMSPEC"], "/d", "/c", r"project\build_exe.bat"],
                        cwd=parent, input=b"\r\n", capture_output=True, timeout=20,
                        env={**os.environ, "TSMC_TEST_BUILD_EXIT": str(code)},
                    )
                    self.assertEqual(process.returncode, code, process.stdout + process.stderr)
                    self.assertTrue(called.is_file())

    def test_interactive_build_menu_dispatches_selected_mode(self):
        for entries, full in (([""], False), (["1"], False), (["?", "2"], True),
                              (["0"], None), ([EOFError()], None)):
            with self.subTest(entries=entries), patch.object(sys, "argv", ["build_windows.py", "--interactive"]), \
                    patch("builtins.input", side_effect=entries), patch.object(sys, "stdout", io.StringIO()) as output, \
                    patch.object(build_windows, "build") as build:
                self.assertEqual(build_windows.main(), 0)
                self.assertIn("快速打包（預設）", output.getvalue())
                self.assertIn("完整打包", output.getvalue())
                self.assertIn("離開", output.getvalue())
                if full is None:
                    build.assert_not_called()
                else:
                    build.assert_called_once_with(False, full=full)

    def test_python_cli_flags_keep_noninteractive_builds(self):
        for flags, check_only, full in (([], False, False), (["--full"], False, True),
                                        (["--check-only"], True, False),
                                        (["--full", "--check-only"], True, True),
                                        (["--interactive", "--check-only"], True, False)):
            with self.subTest(flags=flags), patch.object(sys, "argv", ["build_windows.py", *flags]), \
                    patch("builtins.input", side_effect=AssertionError("Unexpected menu")), \
                    patch.object(build_windows, "build") as build:
                self.assertEqual(build_windows.main(), 0)
                build.assert_called_once_with(check_only, full=full)

    def test_windowed_python_self_test_writes_result_without_stdout(self):
        with tempfile.TemporaryDirectory() as folder, patch.dict("os.environ", {"APPDATA": folder}):
            result = Path(folder) / "result.txt"
            with patch.object(sys, "stdout", None), patch.object(
                sys, "argv", ["main.py", "--self-test", "--result-file", str(result)]
            ):
                self.assertEqual(main(), 0)
            self.assertEqual(result.read_text(encoding="utf-8").splitlines()[0], "PASS")
            self.assert_and_remove_self_test_log(folder, "[PASS]")

    def assert_and_remove_self_test_log(self, folder, expected):
        logger = logging.getLogger("ExcelTransformTool")
        self.assertFalse(logger.handlers)
        log, = (Path(folder) / "ExcelTransformTool" / "logs").glob("*.log")
        self.assertIn(expected, log.read_text(encoding="utf-8"))
        log.unlink()

    def test_windowed_self_test_closes_log_after_failed_check(self):
        with tempfile.TemporaryDirectory() as folder, patch.dict("os.environ", {"APPDATA": folder}):
            result = Path(folder) / "result.txt"
            with patch("self_check._check_write", side_effect=PermissionError("測試寫入失敗")), \
                    patch.object(sys, "stdout", None), patch.object(
                        sys, "argv", ["main.py", "--self-test", "--result-file", str(result)]
                    ):
                self.assertEqual(main(), 1)
            self.assertEqual(result.read_text(encoding="utf-8").splitlines()[0], "FAIL")
            self.assert_and_remove_self_test_log(folder, "測試寫入失敗")

    def test_self_test_closes_log_after_callback_exception(self):
        with tempfile.TemporaryDirectory() as folder, patch.dict("os.environ", {"APPDATA": folder}):
            opened = []

            def callback(_item, _count):
                opened.extend(get_logger().handlers)
                raise RuntimeError("進度回呼失敗")

            with self.assertRaisesRegex(RuntimeError, "進度回呼失敗"):
                run_self_check(callback)
            handler, = opened
            self.assertIsNone(handler.stream)
            self.assert_and_remove_self_test_log(folder, "[PASS]")

    def test_repeated_self_tests_release_each_log_and_temporary_directory(self):
        for _ in range(3):
            with tempfile.TemporaryDirectory() as folder, patch.dict("os.environ", {"APPDATA": folder}):
                results = run_self_check()
                self.assertFalse(any(item["status"] == "FAIL" for item in results))
                self.assert_and_remove_self_test_log(folder, "[PASS]")
            self.assertFalse(Path(folder).exists())

    def test_self_test_keeps_existing_application_log_active(self):
        with tempfile.TemporaryDirectory() as folder, patch.dict("os.environ", {"APPDATA": folder}):
            logger = get_logger()
            handler, = logger.handlers
            try:
                logger.info("應用程式啟動")
                run_self_check()
                self.assertEqual(logger.handlers, [handler])
                logger.info("應用程式繼續記錄")
                log = Path(handler.baseFilename).read_text(encoding="utf-8")
                self.assertIn("應用程式啟動", log)
                self.assertIn("[PASS]", log)
                self.assertIn("應用程式繼續記錄", log)
            finally:
                logger.removeHandler(handler)
                handler.close()

    def test_quick_start_loads_config_once_without_full_checks(self):
        with tempfile.TemporaryDirectory() as folder, patch.dict("os.environ", {"APPDATA": folder}), \
                patch("self_check.ExcelApplication", side_effect=AssertionError("COM 不應啟動")), \
                patch("self_check._check_excel", side_effect=AssertionError("不應建立測試活頁簿")), \
                patch("self_check._check_transform", side_effect=AssertionError("不應執行轉換")), \
                patch("self_check.load_config", return_value=({"name": "已載入設定"}, False)) as load:
            results, config = run_startup_check()
            self.assertEqual(config, {"name": "已載入設定"})
            self.assertTrue(all(item["status"] == "PASS" for item in results))
            load.assert_called_once_with()

    def test_compatible_installed_dependencies_skip_pip(self):
        with patch.object(build_windows, "show"), patch.object(build_windows, "run") as run, \
                patch.object(build_windows, "installed_requirements", return_value=({"pyinstaller": "6.22"}, [])):
            self.assertEqual(build_windows.ensure_dependencies(), {"pyinstaller": "6.22"})
            run.assert_not_called()
        with patch.object(build_windows, "show"), patch.object(build_windows, "run") as run, \
                patch.object(build_windows, "installed_requirements", side_effect=[
                    ({"openpyxl": "3.1"}, ["pyinstaller>=6"]), ({"pyinstaller": "6.22"}, []),
                ]):
            build_windows.ensure_dependencies()
            self.assertEqual(run.call_args.args[0][1:5], ["-m", "pip", "install", "-r"])

    def test_packager_keeps_current_cache_and_discards_incompatible_or_full_cache(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            candidate, spec = root / "dist/app.exe", root / "app.spec"
            (root / "requirements.txt").write_text("pyinstaller>=6", encoding="utf-8")
            with patch.multiple(build_windows, ROOT=root, EXE_PATH=candidate, SPEC_PATH=spec), \
                    patch.object(build_windows, "show"):
                first = build_windows.prepare_packager({"pyinstaller": "6.1"}, full=False)
                cache = Path(first["PYINSTALLER_CONFIG_DIR"])
                cache.mkdir()
                (cache / "reuse").touch()
                spec.touch()
                candidate.parent.mkdir()
                candidate.write_bytes(b"old")
                build_windows.prepare_packager({"pyinstaller": "6.1"}, full=False)
                self.assertTrue((cache / "reuse").is_file() and spec.is_file())
                self.assertFalse(candidate.exists())
                build_windows.prepare_packager({"pyinstaller": "6.2"}, full=False)
                self.assertFalse(cache.exists())
                cache.mkdir()
                build_windows.prepare_packager({"pyinstaller": "6.2"}, full=True)
                self.assertFalse(cache.exists())

    def test_both_build_modes_test_fresh_candidate_before_publish(self):
        for full in (False, True):
            with self.subTest(full=full), tempfile.TemporaryDirectory() as folder:
                candidate = Path(folder) / "app.exe"
                candidate.write_bytes(b"old")
                stages = []

                def prepare(_versions, *, full):
                    stages.append("prepare")
                    candidate.unlink()
                    return {"PYINSTALLER_CONFIG_DIR": folder}

                def run(command, stage, **_options):
                    stages.append(stage)
                    if stage == "PyInstaller":
                        self.assertEqual("--clean" in command, full)
                        self.assertFalse(candidate.exists())
                        candidate.write_bytes(b"new")

                with patch.multiple(build_windows, EXE_PATH=candidate, RELEASE_PATH=candidate,
                                    os=SimpleNamespace(name="nt", linesep="\n")), \
                        patch.object(build_windows, "show"), patch.object(build_windows, "run", run), \
                        patch.object(build_windows, "ensure_dependencies", return_value={}), \
                        patch.object(build_windows, "prepare_packager", prepare), \
                        patch.object(build_windows, "verify_executable", side_effect=lambda: stages.append("verify")), \
                        patch.object(build_windows, "publish_executable", side_effect=lambda: stages.append("publish")):
                    build_windows._build(False, full=full)
                self.assertEqual(stages, ["套件匯入", "自動測試", "Python Self Test", "prepare",
                                          "PyInstaller", "verify", "publish"])

    def test_build_streams_chinese_child_stdout_and_stderr_as_utf8(self):
        with tempfile.TemporaryDirectory() as folder, patch.dict("os.environ", {"PYTHONIOENCODING": "cp950"}):
            log = Path(folder) / "build_log.txt"
            console = io.StringIO()
            with patch.object(build_windows, "LOG_PATH", log), patch.object(sys, "stdout", console):
                with self.assertRaisesRegex(build_windows.BuildFailure, "exit code 1"):
                    build_windows.run([
                        sys.executable, "-c",
                        "print('建置檢查', flush=True); raise PermissionError('檔案正由另一個程序使用')",
                    ], "測試建置")
            for output in (console.getvalue(), log.read_text(encoding="utf-8")):
                self.assertIn("建置檢查\n", output)
                self.assertIn("PermissionError: 檔案正由另一個程序使用", output)

    def test_exe_verification_requires_result_file_and_exit_code(self):
        for code, content, passed in ((0, "PASS", True), (1, "PASS", False),
                                      (0, "FAIL", False), (0, "", False)):
            with self.subTest(code=code, content=content):
                def process(command, **_options):
                    if content:
                        Path(command[-1]).write_text(content, encoding="utf-8")
                    return SimpleNamespace(returncode=code)

                with patch.object(build_windows.subprocess, "run", side_effect=process), \
                        patch.object(build_windows, "show"):
                    if passed:
                        build_windows.verify_executable()
                    else:
                        with self.assertRaises(build_windows.BuildFailure):
                            build_windows.verify_executable()

    def test_cleanup_and_failed_publish_preserve_previous_release(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            release = root / "release" / "正式版本.exe"
            candidate = root / "dist" / "候選版本.exe"
            spec = root / "build.spec"
            release.parent.mkdir()
            candidate.parent.mkdir()
            release.write_bytes(b"previous")
            candidate.write_bytes(b"candidate")
            spec.touch()
            with patch.multiple(build_windows, ROOT=root, RELEASE_PATH=release,
                                EXE_PATH=candidate, SPEC_PATH=spec):
                build_windows.remove_old_outputs()
                self.assertFalse(candidate.exists())
                self.assertFalse(spec.exists())
                self.assertEqual(release.read_bytes(), b"previous")
                candidate.parent.mkdir()
                candidate.write_bytes(b"candidate")
                with patch.object(build_windows.shutil, "copy2", side_effect=OSError("copy failed")):
                    with self.assertRaises(OSError):
                        build_windows.publish_executable()
                self.assertEqual(release.read_bytes(), b"previous")
                self.assertEqual(list(release.parent.iterdir()), [release])
                build_windows.publish_executable()
                self.assertEqual(release.read_bytes(), b"candidate")
