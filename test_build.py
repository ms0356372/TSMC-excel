"""打包檢查與發佈流程的跨平台測試。"""
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import build_windows
from main import main


class BuildWorkflow(unittest.TestCase):
    def test_windowed_python_self_test_writes_result_without_stdout(self):
        with tempfile.TemporaryDirectory() as folder, patch.dict("os.environ", {"APPDATA": folder}):
            result = Path(folder) / "result.txt"
            with patch.object(sys, "stdout", None), patch.object(
                sys, "argv", ["main.py", "--self-test", "--result-file", str(result)]
            ):
                self.assertEqual(main(), 0)
            self.assertEqual(result.read_text(encoding="utf-8").splitlines()[0], "PASS")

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
