"""結構化統計、附加字串及 V1.1.2 設定相容性。"""
import json
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from config_manager import CONFIG_VERSION, DEFAULT_SETTINGS, load_config, save_config, validate_settings
from conversion_tasks import DONE, STALE, TaskSession, workbook_digest
from excel_processor import scan_excel, transform_cell
from test_excel_com_support import simulated_excel

RULES = [
    {"source": "99", "target": "一般,噪音"},
    {"source": "02", "target": "一般,噪音"},
    {"source": "03", "target": "MHQ"},
    {"source": "04", "target": "粉塵"},
]


class AppendConversion(unittest.TestCase):
    def convert(self, value, *, rules=None, separator=";", output_enabled=True, **options):
        rules = {"99": "一般", "02": "噪音", "MHQ": "不可再次轉換"} if rules is None else rules
        return transform_cell(value, rules, ";", separator, list(rules),
                              output_enabled=output_enabled, **options)

    def test_separator_matrix_and_literal_suffix(self):
        for separator, enabled, suffix, expected in (
            (";", True, "MHQ", "一般;噪音;MHQ"),
            (",", True, "MHQ", "一般,噪音,MHQ"),
            (";", False, ";MHQ", "一般噪音;MHQ"),
            (";", False, "MHQ", "一般噪音MHQ"),
            (";", False, "  ;MHQ ", "一般噪音  ;MHQ "),
        ):
            with self.subTest(separator=separator, enabled=enabled, suffix=suffix):
                self.assertEqual(self.convert(
                    "02;99;99", separator=separator, output_enabled=enabled,
                    append_enabled=True, append_text=suffix,
                ), expected)
        self.assertEqual(self.convert("02;99;99", append_text="MHQ"), self.convert("02;99;99"))
        with self.assertRaisesRegex(ValueError, "附加字串"):
            self.convert("99", append_enabled=True)

    def test_blank_kept_unknown_and_append_only(self):
        append = {"append_enabled": True, "append_text": "MHQ"}
        for blank in (None, "", "  "):
            self.assertEqual(self.convert(blank, **append), "")
        self.assertEqual(self.convert("88", keep_unknown=False, **append), "MHQ")
        self.assertEqual(self.convert("88", **append), "88;MHQ")
        self.assertEqual(self.convert("ABC", rules={}, keep_unknown=False, **append), "ABC;MHQ")
        self.assertEqual(self.convert("  88;;88  ", rules={}, keep_unknown=False, **append), "  88;;88  ;MHQ")
        self.assertEqual(self.convert("88;88", rules={}), "88")
        self.assertEqual(self.convert("88;88", rules={}, keep_unknown=False), "")


class StatisticsWorkflow(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)
        self.path = self.folder / "來源.xlsx"
        workbook = Workbook()
        for row, raw in enumerate(("99;;88;88;99;02", "99;;88;88;99;02", "102", "03;66;88", None, "88"), 2):
            workbook.active.cell(row, 1, raw)
        workbook.save(self.path)
        workbook.close()

    def test_counts_use_structured_items_and_actual_cell_totals(self):
        for input_enabled in (False, True):
            for output_enabled in (False, True):
                for dedupe in (False, True):
                    with self.subTest(input=input_enabled, output=output_enabled, dedupe=dedupe):
                        scan = scan_excel(
                            self.path, "Sheet", "A2", RULES, ";", ",", "ignore", dedupe,
                            input_enabled=input_enabled, output_enabled=output_enabled,
                            append_enabled=True, append_text="MHQ",
                        )
                        statistics = scan.statistics
                        self.assertEqual((scan.total, scan.blank, len(scan.entries)), (6, 1, 4))
                        self.assertEqual(scan.entries[0].conversion.ignored, ("88", "88"))
                        self.assertEqual(scan.entries[0].rows, [2, 3])
                        self.assertEqual(
                            [(item.text, item.occurrences, item.cells) for item in statistics.ignored],
                            [("88", 6, 4), ("102" if input_enabled else "1", 1, 1), ("66", 1, 1)],
                        )
                        self.assertEqual(statistics.ignored_cells, 5)
                        self.assertEqual(statistics.appended, 5)
                        shared, mhq, absent = statistics.values
                        self.assertEqual(shared.codes, ("99", "02"))
                        self.assertEqual(shared.text, "一般,噪音")
                        self.assertEqual(shared.occurrences, (4 if dedupe else 6) + (not input_enabled))
                        self.assertEqual(shared.cells, 2 if input_enabled else 3)
                        self.assertEqual(shared.cells / (scan.total - scan.blank), 0.4 if input_enabled else 0.6)
                        self.assertEqual((mhq.text, mhq.occurrences, mhq.cells), ("MHQ", 1, 1))
                        self.assertEqual((absent.text, absent.occurrences, absent.cells), ("粉塵", 0, 0))
                        if dedupe:
                            self.assertTrue(any(step.disposition == "重複，已移除"
                                                for step in scan.entries[0].conversion.steps))
                        self.assertEqual(scan.entries[-1].conversion.before_append, "")
                        self.assertEqual(scan.entries[-1].conversion.result, "MHQ")

    def test_task_statistics_and_output_are_independent_and_updated(self):
        session = TaskSession()
        session.open(self.path, workbook_digest(self.path))
        common = {**DEFAULT_SETTINGS, "start_cell": "A2", "rules": RULES,
                  "append_enabled": True, "append_text": "MHQ"}
        first = session.add({"sheet": "Sheet", "name": "忽略", "settings": {**common, "unknown_behavior": "ignore"}})
        second = session.add({"sheet": "Sheet", "name": "保留", "settings": {
            **common, "unknown_behavior": "keep", "append_text": "另一項",
        }})
        for task in (first, second):
            task.result = session.scan(task.sheet, task.settings)
            task.status = DONE
        self.assertEqual(first.result.statistics.ignored_cells, 5)
        self.assertFalse(second.result.statistics.ignored)
        self.assertEqual(second.result.statistics.values[0].occurrences, 4)
        self.assertEqual((first.result.statistics.appended, second.result.statistics.appended), (5, 5))

        changed = first.configuration()
        changed["settings"]["append_text"] = "Z"
        session.replace_config(first, changed)
        self.assertEqual(first.status, STALE)
        self.assertIsNone(first.result)
        self.assertEqual(second.settings["append_text"], "另一項")
        first.result = session.scan(first.sheet, first.settings)
        first.status = DONE
        self.assertEqual(first.result.entries[0].conversion.result, "一般,噪音;一般,噪音;Z")
        destination = self.folder / "輸出.xlsx"
        with simulated_excel():
            session.export(destination)
        book = load_workbook(destination)
        try:
            self.assertEqual(book.active.max_column, 3)
            self.assertEqual(book.active["A2"].value, "99;;88;88;99;02")
            self.assertEqual(book.active["B2"].value, first.result.entries[0].conversion.result)
            self.assertEqual(book.active["C2"].value, "一般,噪音;一般,噪音;88;另一項")
            self.assertIsNone(book.active["B6"].value)
            self.assertIsNone(book.active["C6"].value)
            self.assertEqual(book.active["B7"].value, "Z")
        finally:
            book.close()

    def test_append_only_has_no_ignored_or_rule_counts(self):
        scan = scan_excel(self.path, "Sheet", "A2", [], ";", ";", "ignore",
                          append_enabled=True, append_text="  MHQ")
        self.assertEqual(scan.entries[0].conversion.result, "99;;88;88;99;02;  MHQ")
        self.assertEqual(scan.entries[0].status, "正常")
        self.assertFalse(scan.statistics.values)
        self.assertFalse(scan.statistics.ignored)
        self.assertEqual(scan.statistics.appended, 5)


class AppendConfiguration(unittest.TestCase):
    def test_v2_backup_defaults_and_persisted_independent_settings(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "settings.json"
            common = {key: value for key, value in DEFAULT_SETTINGS.items() if not key.startswith("append_")}
            common.update(start_cell="J4", rules=RULES, output_enabled=False)
            legacy = {**common, "config_version": 2, "templates": {"常用": dict(common)},
                      "active_template": "常用", "task_config": [
                          {"name": "任務", "sheet": "Sheet", "settings": dict(common)},
                      ]}
            original = json.dumps(legacy, ensure_ascii=False)
            path.write_text(original, encoding="utf-8")
            updated, repaired = load_config(path)
            self.assertFalse(repaired)
            self.assertEqual(updated["config_version"], CONFIG_VERSION)
            backup, = Path(folder).glob("config_v2_backup_*.json")
            self.assertEqual(backup.read_text(encoding="utf-8"), original)
            for config in (updated, updated["templates"]["常用"], updated["task_config"][0]["settings"]):
                self.assertFalse(config["append_enabled"])
                self.assertEqual(config["append_text"], "")
                self.assertEqual(config["rules"], RULES)
                self.assertEqual(config["start_cell"], "J4")
                self.assertFalse(config["output_enabled"])
            updated.update(append_enabled=False, append_text="停用須記住")
            updated["templates"]["常用"].update(append_enabled=True, append_text=" 模板;")
            updated["task_config"][0]["settings"].update(append_enabled=True, append_text="任務")
            save_config(updated, path)
            self.assertEqual(load_config(path)[0], updated)
        with self.assertRaisesRegex(ValueError, "統一附加字串"):
            validate_settings({"append_enabled": True, "append_text": ""})
