"""V1.1.0 轉換、掃描、模板遷移及多欄輸出驗收。"""
import json
import os
import tempfile
import time
import unittest
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from config_manager import DEFAULT_SETTINGS, INSERT_RIGHT, REPLACE_SOURCE, load_config, save_config, template_payload
from conversion_tasks import DONE, PENDING, STALE, TaskSession, workbook_digest
from excel_processor import get_sheet_names, scan_excel, transform_cell
from test_excel_com_support import simulated_excel

RULES = {"99": "一般", "02": "噪音", "03": "游離輻射"}


def settings(**changes):
    return {**DEFAULT_SETTINGS, "output_delimiter": ",", **changes}


class ConversionAcceptance(unittest.TestCase):
    def convert(self, raw, *, rules=None, **options):
        rules = RULES if rules is None else rules
        return transform_cell(raw, rules, ";", ",", list(rules), **options)

    def test_four_delimiter_combinations(self):
        for inputs in (True, False):
            for outputs in (True, False):
                with self.subTest(inputs=inputs, outputs=outputs):
                    self.assertEqual(
                        self.convert("99;03;02;99", input_enabled=inputs, output_enabled=outputs),
                        ("一般,噪音,游離輻射" if outputs else "一般噪音游離輻射"),
                    )

    def test_search_examples(self):
        cases = {
            "99030299": "一般,噪音,游離輻射", "99;88;02": "一般,噪音,88",
            "102": "噪音,1", "02": "噪音", "2": "2",
            "99；03，，02;99": "一般,噪音,游離輻射",
            "99;[88]!?;02": "一般,噪音,[88]!?", ",99;": "一般,,,;",
            "99;甲,乙;02": "一般,噪音,甲,乙",
            "99;88;77;02": "一般,噪音,88,77",
            "99;88;02;77;03": "一般,噪音,游離輻射,88,77",
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(self.convert(raw, input_enabled=False), expected)
        self.assertEqual(self.convert("102"), "102")
        self.assertEqual(self.convert("102", rules={**RULES, "102": "特殊檢查"}, input_enabled=False), "特殊檢查")
        self.assertEqual(self.convert("102", input_enabled=False, keep_unknown=False), "噪音")
        self.assertEqual(self.convert("ABA", rules={"AB": "甲", "BA": "乙"}, input_enabled=False), "甲,A")

    def test_original_tokens_and_literal_rules(self):
        self.assertEqual(self.convert("99;99;02"), "一般,噪音")
        self.assertEqual(self.convert("99;99;02", remove_duplicates=False), "一般,一般,噪音")
        self.assertEqual(self.convert("A.*B", rules={"A.*": "B", "B": "C"}, input_enabled=False), "B,C")
        self.assertEqual(self.convert("A", rules={"A": "B", "B": "C"}), "B")
        self.assertEqual(self.convert("A", rules={"A": "一般,噪音"}, output_enabled=False), "一般,噪音")
        self.assertEqual(self.convert("A;B", rules={"A": "同", "B": "同"}), "同,同")
        for value in (None, "", " "):
            self.assertEqual(self.convert(value, input_enabled=False), "")
        with self.assertRaises(ValueError):
            transform_cell("02", RULES, "", ",", list(RULES))
        with self.assertRaises(ValueError):
            transform_cell("02", RULES, ";", "", list(RULES), output_enabled=True)


class WorkbookWorkflow(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)
        self.source = self.folder / "輸入.xlsx"
        self.destination = self.folder / "輸出.xlsx"

    def open_session(self, path=None):
        path = path or self.source
        session = TaskSession()
        session.open(path, workbook_digest(path))
        return session

    @staticmethod
    def add_task(session, sheet, start, header, **changes):
        return session.add({"name": header, "sheet": sheet,
                            "settings": settings(start_cell=start, result_header=header, **changes)})

    @staticmethod
    def complete_tasks(session, *tasks):
        for task in tasks:
            task.result = session.scan(task.sheet, task.settings)
            task.status = DONE

    def test_full_preview_typed_groups_and_trace(self):
        book = Workbook()
        book.active.title = "資料"
        sheet = book.active
        rows = ("99;02", "02;99", None, "99;02", "02", 2, "2", "102", "99;03;02;99", "99;88")
        for row, value in enumerate(rows, 4):
            sheet.cell(row, 5, value)
        sheet["E10020"] = "02"
        sheet["G10021"] = "欄外資料"
        book.save(self.source)
        session = self.open_session()
        task = self.add_task(session, "資料", "E4", "轉換", input_enabled=False,
                             unknown_behavior="ignore")
        progress = []
        start = time.monotonic()
        scan = session.scan(task.sheet, task.settings, lambda done, total: progress.append((done, total)))
        self.assertLess(time.monotonic() - start, 10)
        self.assertEqual(scan.total, 10018)
        self.assertEqual(scan.blank, 10008)
        self.assertEqual(len(scan.entries), 8)
        self.assertEqual(progress[-1], (10018, 10018))
        self.assertGreater(len(progress), 2)
        first, second, zero, number, text, overlap, duplicate, warning = scan.entries
        self.assertEqual((first.raw, first.rows, second.raw, second.rows), ("99;02", [4, 7], "02;99", [5]))
        self.assertEqual(first.conversion.result, second.conversion.result)
        self.assertEqual((zero.raw, zero.rows), ("02", [8, 10020]))
        self.assertIsInstance(number.raw, int)
        self.assertIsInstance(text.raw, str)
        self.assertEqual(number.status, "無符合規則")
        self.assertEqual(overlap.status, "含未知字串")
        self.assertEqual(overlap.conversion.result, "噪音")
        self.assertEqual(overlap.conversion.unknown, ("1",))
        self.assertEqual(overlap.conversion.steps[0].disposition, "已忽略")
        self.assertEqual(duplicate.conversion.steps[-1].disposition, "重複，已移除")
        self.assertEqual([step.source for step in duplicate.conversion.ordered], ["99", "02", "03"])
        self.assertEqual(warning.conversion.unknown, ("88",))
        self.assertEqual((scan.count("正常"), scan.count("含未知字串"), scan.count("無符合規則")), (6, 2, 2))

        self.complete_tasks(session, task)
        with simulated_excel():
            session.export(self.destination)
        out = load_workbook(self.destination)
        try:
            self.assertEqual(out.active["F7"].value, first.conversion.result)
            self.assertEqual(out.active["F11"].value, overlap.conversion.result)
            self.assertEqual(out.active["F10020"].value, "噪音")
            self.assertIsNone(out.active["F6"].value)
        finally:
            out.close()

        changed = task.configuration()
        changed["settings"]["rules"][0]["target"] = "已更新"
        session.replace_config(task, changed)
        self.assertEqual(task.status, STALE)
        self.assertIsNone(task.result)
        self.assertEqual(session.scan(task.sheet, task.settings).entries[0].conversion.result, "已更新,噪音")
        with self.assertRaisesRegex(ValueError, "所有任務"):
            session.export(self.destination)

    def test_dense_preview_of_more_than_ten_thousand_records(self):
        book = Workbook(write_only=True)
        sheet = book.create_sheet("大量資料")
        for row in range(12000):
            sheet.append(("99;02" if row % 2 else "02;99",))
        book.save(self.source)
        start = time.monotonic()
        scan = scan_excel(self.source, "大量資料", "A1", **{
            key: value for key, value in settings().items()
            if key not in ("start_cell", "result_header", "create_header", "write_mode")
        })
        self.assertLess(time.monotonic() - start, 10)
        self.assertEqual((scan.total, scan.blank, len(scan.entries)), (12000, 0, 2))
        self.assertEqual([len(entry.rows) for entry in scan.entries], [6000, 6000])
        self.assertEqual(scan.entries[1].rows[-1], 12000)

    def test_preview_scan_is_reused_and_source_changes_invalidate(self):
        book = Workbook()
        sheet = book.active
        sheet["A2"] = "99"
        book.create_sheet("第二頁")["A2"] = "03"
        book.save(self.source)
        session = self.open_session()
        options = settings(start_cell="A2")
        first = session.scan(sheet.title, options)
        self.assertIs(first, session.scan(sheet.title, {**options, "write_mode": REPLACE_SOURCE}))
        self.assertIsNot(first, session.scan("第二頁", options))
        self.assertIsNot(first, session.scan(sheet.title, {**options, "append_enabled": True, "append_text": "X"}))
        sheet["A2"] = "02"
        book.save(self.source)
        book.close()
        with self.assertRaisesRegex(ValueError, "原始 Excel 已變更"):
            session.scan(sheet.title, options)
        session.open(self.source, workbook_digest(self.source))
        self.assertEqual(session.scan(sheet.title, options).entries[0].raw, "02")

    def test_right_to_left_same_column_other_sheet_and_styles(self):
        book = Workbook()
        sheet = book.active
        sheet.title = "第一張"
        sheet["E4"], sheet["J4"], sheet["K4"] = "99", "02", "留在原檔"
        sheet["E6"] = "03"
        sheet["J4"].font = Font(bold=True)
        sheet.column_dimensions["J"].width = 27
        sheet.column_dimensions["K"].width = 31
        book.create_sheet("第二張")["B2"] = "03"
        book.save(self.source)
        digest = workbook_digest(self.source)
        session = self.open_session()
        later = self.add_task(session, "第一張", "J4", "J 轉換")
        first = self.add_task(session, "第一張", "E4", "E 一")
        equal = self.add_task(session, "第一張", "E4", "E 二", rules=[{"source": "99", "target": "=原樣文字"}])
        another = self.add_task(session, "第二張", "B2", "B 轉換", create_header=False)
        self.complete_tasks(session, later, first, equal, another)
        with simulated_excel():
            session.export(self.destination)
        out = load_workbook(self.destination)
        try:
            sheet = out["第一張"]
            self.assertEqual([sheet[cell].value for cell in ("E4", "F4", "G4", "L4", "M4", "N4")],
                             ["99", "一般", "=原樣文字", "02", "噪音", "留在原檔"])
            self.assertEqual(sheet["G4"].data_type, "s")
            self.assertEqual([sheet[cell].value for cell in ("F3", "G3", "M3")], ["E 一", "E 二", "J 轉換"])
            self.assertTrue(sheet["M4"].font.bold)
            self.assertEqual([sheet.column_dimensions[key].width for key in ("L", "M", "N")], [27, 27, 31])
            self.assertEqual(sheet["F6"].value, "游離輻射")
            self.assertIsNone(sheet["F5"].value)
            self.assertEqual(out["第二張"]["C2"].value, "游離輻射")
            self.assertIsNone(out["第二張"]["C1"].value)
        finally:
            out.close()
        self.assertEqual(workbook_digest(self.source), digest)

    def test_task_copy_switch_config_load_and_source_change(self):
        book = Workbook()
        book.active["A2"] = "99"
        book.save(self.source)
        session = self.open_session()
        config = {"name": "任務", "sheet": book.active.title, "settings": settings(start_cell="A2")}
        task = session.add(config)
        config["settings"]["rules"] = []
        self.assertTrue(task.settings["rules"])
        self.complete_tasks(session, task)
        self.assertTrue(session.has_unexported)
        with self.assertRaisesRegex(ValueError, "工作表"):
            session.load([task.configuration()], ["不同工作表"])
        broken = task.configuration()
        broken["settings"]["start_cell"] = "XFE1"
        with self.assertRaisesRegex(ValueError, "開始儲存格"):
            session.load([broken], get_sheet_names(self.source))
        session.load([task.configuration()], get_sheet_names(self.source))
        self.assertEqual(session.tasks[0].status, PENDING)
        self.assertFalse(session.has_unexported)
        self.complete_tasks(session, *session.tasks)
        book.active["A2"] = "02"
        book.save(self.source)
        with self.assertRaisesRegex(ValueError, "已變更"):
            session.export(self.destination)
        book.save(self.destination)
        session.open(self.destination, workbook_digest(self.destination))
        self.assertFalse(session.tasks)

    def test_excel_error_and_oversized_result_block_output(self):
        book = Workbook()
        book.active["A2"] = "#DIV/0!"
        book.active["A3"] = "A"
        book.save(self.source)
        session = self.open_session()
        task = self.add_task(session, "Sheet", "A2", "測試", rules=[{"source": "A", "target": "x" * 32768}])
        self.complete_tasks(session, task)
        self.assertEqual(task.result.count("轉換失敗"), 2)
        with self.assertRaisesRegex(ValueError, "失敗資料"):
            session.export(self.destination)
        self.assertFalse(self.destination.exists())

    def test_original_cannot_be_overwritten_even_via_hardlink(self):
        book = Workbook()
        book.active["A2"] = "99"
        book.save(self.source)
        session = self.open_session()
        task = self.add_task(session, "Sheet", "A2", "轉換")
        self.complete_tasks(session, task)
        os.link(self.source, self.destination)
        for destination in (self.source, self.destination):
            with self.assertRaisesRegex(ValueError, "覆蓋"):
                session.export(destination)

    def test_xlsm_preserves_vba_package_bytes(self):
        from openpyxl.packaging.manifest import Manifest, Override
        from openpyxl.packaging.relationship import Relationship, RelationshipList
        from openpyxl.xml.functions import fromstring, tostring

        book = Workbook()
        book.active["A2"] = "99"
        book.save(self.source)
        source = self.folder / "含巨集.xlsm"
        destination = self.folder / "輸出.xlsm"
        # 以識別位元組檢查封裝保留，不執行 VBA。
        vba = b"test vba package"
        with ZipFile(self.source) as original, ZipFile(source, "w") as modified:
            for part in original.namelist():
                data = original.read(part)
                if part == "[Content_Types].xml":
                    manifest = Manifest.from_tree(fromstring(data))
                    workbook = manifest.find("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
                    workbook.ContentType = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
                    manifest.Override.append(Override(
                        PartName="/xl/vbaProject.bin", ContentType="application/vnd.ms-office.vbaProject"))
                    data = tostring(manifest.to_tree())
                if part == "xl/_rels/workbook.xml.rels":
                    relationships = RelationshipList.from_tree(fromstring(data))
                    relationships.append(Relationship(
                        Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject",
                        Target="vbaProject.bin"))
                    data = tostring(relationships.to_tree())
                modified.writestr(part, data)
            modified.writestr("xl/vbaProject.bin", vba)
        session = self.open_session(source)
        task = self.add_task(session, "Sheet", "A2", "轉換")
        self.complete_tasks(session, task)
        with simulated_excel() as calls:
            session.export(destination)
        self.assertEqual(next(event[2]["FileFormat"] for event in calls if event[0] == "save"), 52)
        with ZipFile(destination) as result:
            self.assertEqual(result.read("xl/vbaProject.bin"), vba)


class ConfigurationWorkflow(unittest.TestCase):
    def test_legacy_migration_and_template_round_trip(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "config.json"
            original = {
                "config_version": 1, "start_cell": "J4", "input_delimiter": "；",
                "output_delimiter": "|", "rules": [{"source": "02", "target": "保留"}],
                "last_sheet": "舊工作表", "unknown_behavior": "ignore",
            }
            path.write_text(json.dumps(original, ensure_ascii=False), encoding="utf-8")
            config, repaired = load_config(path)
            self.assertFalse(repaired)
            self.assertEqual(config["write_mode"], INSERT_RIGHT)
            self.assertTrue(config["input_enabled"] and config["output_enabled"])
            for key, value in original.items():
                if key != "config_version":
                    self.assertEqual(config[key], value)
            backups = list(Path(folder).glob("config_v1_backup_*"))
            self.assertEqual(len(backups), 1)
            self.assertEqual(json.loads(backups[0].read_text(encoding="utf-8")), original)
            first = template_payload("範本", settings(input_enabled=False))
            second = template_payload("替代", settings(output_enabled=False, start_cell="AA10",
                                                       write_mode=REPLACE_SOURCE, create_header=False))
            config["templates"] = {first["name"]: first["settings"], second["name"]: second["settings"]}
            config["active_template"] = second["name"]
            save_config(config, path)
            restored, _ = load_config(path)
            self.assertEqual(restored, config)
            self.assertFalse(restored["templates"]["替代"]["output_enabled"])
            self.assertEqual(restored["templates"]["替代"]["write_mode"], REPLACE_SOURCE)
            self.assertEqual(len(list(Path(folder).glob("config_v1_backup_*"))), 1)

    def test_legacy_empty_output_delimiter_preserves_direct_concatenation(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "config.json"
            path.write_text('{"config_version": 1, "output_delimiter": ""}', encoding="utf-8")
            config, _ = load_config(path)
            self.assertTrue(config["input_enabled"])
            self.assertFalse(config["output_enabled"])
            self.assertEqual(config["output_delimiter"], "")
            self.assertEqual(load_config(path)[0], config)

    def test_corruption_and_newer_versions(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "config.json"
            path.write_text("{invalid", encoding="utf-8")
            restored, repaired = load_config(path)
            self.assertTrue(repaired)
            self.assertEqual(restored["rules"], DEFAULT_SETTINGS["rules"])
            self.assertEqual(len(list(Path(folder).glob("config_corrupted_*"))), 1)
            path.write_text('{"config_version": 999}', encoding="utf-8")
            with self.assertRaisesRegex(RuntimeError, "較新版本"):
                load_config(path)
            self.assertIn("999", path.read_text(encoding="utf-8"))
