"""打包檢查與發佈流程的跨平台測試。"""
import io
import logging
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import build_windows
from logger import get_logger
from main import main
from self_check import run_self_check


class BuildWorkflow(unittest.TestCase):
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
