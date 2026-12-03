"""COM 輸出編排、發布保護及 Windows Excel 實機驗收。"""
import base64
import ctypes
import io
import os
import shutil
import struct
import sys
import tempfile
import time
import unittest
from contextlib import closing
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table

from excel_com import (BATCH_ROWS, INSERT_RIGHT, REPLACE_SOURCE, ExcelApplication, ExcelUnavailable,
                       build_plan, formula_warnings)
from excel_processor import export_excel, has_vba, scan_excel, validate_excel_text
from test_excel_com_support import SimulatedComError, simulated_excel

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PRINTER_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"
SHEET_XML = "xl/worksheets/sheet1.xml"


class ExportFixture:
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)
        self.source = self.folder / "客戶 清單.xlsx"
        self.output = self.folder / "轉換 成品.xlsx"

    def jobs(self, *columns, sheet="資料", target="02"):
        return [(scan_excel(self.source, sheet, column + "2", [{"source": "99", "target": target}],
                            ";", ";"), f"結果 {i}", True) for i, column in enumerate(columns, 1)]

    def create_book(self):
        book = Workbook()
        book.active.title = "資料"
        book.active["A2"] = "99"
        book.active["D2"] = "99"
        return book

    def simple_source(self):
        book = self.create_book()
        book.save(self.source)
        book.close()

    def mixed_output_fixture(self):
        book = self.create_book()
        sheet = book.active
        sheet["A1"], sheet["A4"], sheet["C3"], sheet["E3"] = "原標題", "88", "保留", 5
        sheet["A2"].number_format = "000"
        sheet["A2"].font = Font(bold=True)
        sheet["A3"].number_format = "0.00"
        book.create_sheet("參照")["A2"] = "99"
        book.save(self.source)
        book.close()
        replace_a = scan_excel(self.source, "資料", "A2", [{"source": "99", "target": "02"}],
                               ";", ";", "ignore")
        insert_a = self.jobs("A", target="另一個結果")[0]
        replace_d = self.jobs("D", target="003")[0]
        replace_other = self.jobs("A", sheet="參照", target="=1+1")[0]
        jobs = [(*insert_a, INSERT_RIGHT), (replace_a, "不寫入", False, REPLACE_SOURCE),
                (*replace_d, REPLACE_SOURCE), (*replace_other, REPLACE_SOURCE)]
        return jobs

    def assert_mixed_output(self):
        with self.output.open("rb") as stream, closing(load_workbook(stream)) as book:
            sheet = book["資料"]
            self.assertEqual([sheet[ref].value for ref in ("A1", "A2", "A3", "A4", "B2", "B4", "D3", "E2", "F3")],
                             ["原標題", "02", None, None, "另一個結果", "88", "保留", "003", 5])
            self.assertEqual(sheet["A2"].data_type, "s")
            self.assertEqual(sheet["A2"].number_format, "000")
            self.assertTrue(sheet["A2"].font.bold)
            self.assertEqual(sheet["A3"].number_format, "0.00")
            self.assertEqual(sheet["E1"].value, "結果 1")
            self.assertEqual(book["參照"]["A2"].value, "=1+1")
            self.assertEqual(book["參照"]["A2"].data_type, "s")

    def amend(self, changes):
        staged = self.folder / "修改元件.xlsx"
        with ZipFile(self.source) as original, ZipFile(staged, "w") as output:
            remaining = dict(changes)
            for entry in original.infolist():
                data = original.read(entry)
                if entry.filename in remaining:
                    data = remaining.pop(entry.filename)(data)
                output.writestr(entry, data)
            for part, producer in remaining.items():
                output.writestr(part, producer(None))
        staged.replace(self.source)

    def add_print_features(self):
        rpart = "xl/worksheets/_rels/sheet1.xml.rels"
        printer = "xl/printerSettings/printerSettings1.bin"

        def add_phonetic(data):
            root = ET.fromstring(data)
            phonetic = ET.Element(f"{{{MAIN}}}phoneticPr", fontId="0", type="noConversion", alignment="left")
            before = {"conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
                      "pageMargins", "pageSetup", "headerFooter", "drawing", "legacyDrawing", "tableParts"}
            index = next((i for i, child in enumerate(root) if child.tag.split("}")[-1] in before), len(root))
            root.insert(index, phonetic)
            root.find(f"{{{MAIN}}}pageSetup").set(f"{{{OFFICE}}}id", "rIdPrinter")
            return ET.tostring(root)

        def add_relationship(data):
            namespace = "http://schemas.openxmlformats.org/package/2006/relationships"
            root = ET.fromstring(data) if data else ET.Element(f"{{{namespace}}}Relationships")
            ET.SubElement(root, f"{{{namespace}}}Relationship", Id="rIdPrinter",
                          Type=f"{OFFICE}/printerSettings", Target=f"/{printer}")
            return ET.tostring(root)

        def add_content_type(data):
            root = ET.fromstring(data)
            namespace = root.tag.split("}")[0] + "}"
            ET.SubElement(root, f"{namespace}Override", PartName=f"/{printer}", ContentType=PRINTER_TYPE)
            return ET.tostring(root)

        # DEVMODEW 固定欄位。驅動程式屬性在實機由 Excel 決定是否重新產生。
        driver = bytearray(220)
        name = "Microsoft Print to PDF".encode("utf-16-le")
        driver[:len(name)] = name
        struct.pack_into("<HHHHIhh", driver, 64, 0x0401, 0x0100, len(driver), 0, 3, 2, 9)
        self.amend({SHEET_XML: add_phonetic, rpart: add_relationship,
                    "[Content_Types].xml": add_content_type, printer: lambda _: bytes(driver)})
        return printer

    def complex_source(self):
        book = self.create_book()
        sheet = book.active
        sheet["B2"] = "連結"
        sheet["B2"].hyperlink = "https://example.org/"
        sheet["B2"].comment = Comment("原有說明", "原作者")
        sheet["B2"].font = Font(bold=True)
        sheet["D2"].font = Font(bold=True)
        sheet.column_dimensions["D"].width = 27
        sheet["F2"] = "=COUNTA(B2,D2)"
        sheet["J2"], sheet["K2"] = "名稱", "數量"
        sheet["J3"], sheet["K3"] = "分類", 6
        sheet.add_table(Table(displayName="DataTable", ref="J2:K3"))
        sheet.merge_cells("G2:H2")
        sheet["G2"] = "合併"
        sheet.auto_filter.ref = "A1:D3"
        sheet.conditional_formatting.add("B2:B3", FormulaRule(formula=['B2<>""'], font=Font(bold=True)))
        validation = DataValidation(type="whole", operator="greaterThan", formula1="0")
        validation.add("K3")
        sheet.add_data_validation(validation)
        sheet.print_area = "A1:K8"
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.page_setup.orientation = "landscape"
        sheet.page_margins.left = 0.42
        cross = book.create_sheet("參照")
        cross["A1"] = "='資料'!$D$2"
        cross["A2"] = "99"
        chart = BarChart()
        chart.add_data(Reference(sheet, min_col=11, min_row=2, max_row=3), titles_from_data=True)
        sheet.add_chart(chart, "M5")
        book.save(self.source)
        book.close()
        self.add_picture()
        return self.add_print_features()

    def add_picture(self):
        drawing = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        graphics = "http://schemas.openxmlformats.org/drawingml/2006/main"
        png = base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgSLgAAAGUATE+xdLsAAAAAElFTkSuQmCC")
        picture = f"""
        <xdr:oneCellAnchor xmlns:xdr="{drawing}" xmlns:a="{graphics}" xmlns:r="{OFFICE}">
          <xdr:from><xdr:col>15</xdr:col><xdr:colOff>0</xdr:colOff>
            <xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
          <xdr:ext cx="9525" cy="9525"/>
          <xdr:pic>
            <xdr:nvPicPr><xdr:cNvPr id="2" name="測試圖片"/><xdr:cNvPicPr/></xdr:nvPicPr>
            <xdr:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
            <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
          </xdr:pic><xdr:clientData/>
        </xdr:oneCellAnchor>
        """

        def append(data, element):
            root = ET.fromstring(data)
            root.append(ET.fromstring(element))
            return ET.tostring(root)

        self.amend({
            "xl/drawings/drawing1.xml": lambda data: append(data, picture),
            "xl/drawings/_rels/drawing1.xml.rels": lambda data: append(data,
                f'<Relationship xmlns="http://schemas.openxmlformats.org/package/2006/relationships" '
                f'Id="rId2" Type="{OFFICE}/image" Target="../media/image1.png"/>'),
            "[Content_Types].xml": lambda data: append(data,
                '<Default xmlns="http://schemas.openxmlformats.org/package/2006/content-types" '
                'Extension="png" ContentType="image/png"/>'),
            "xl/media/image1.png": lambda _: png,
        })


class SimulatedOutput(ExportFixture, unittest.TestCase):
    def test_reverse_insert_order_same_column_tasks_and_safe_open(self):
        book = self.create_book()
        book.create_sheet("參照")["A2"] = "99"
        book.save(self.source)
        book.close()
        jobs = self.jobs("D", "A", "A", target="'02") + self.jobs("A", sheet="參照", target='=HYPERLINK("x")')
        original = self.source.read_bytes()
        with simulated_excel() as calls:
            export_excel(self.source, self.output, jobs)
        self.assertEqual(calls[:2], [("init", 2), ("dispatch", "Excel.Application")])
        self.assertEqual(calls[2][2]["UpdateLinks"], 0)
        self.assertTrue(calls[2][2]["ReadOnly"])
        self.assertEqual(calls[2][3:], (False, False, 3, False))
        self.assertEqual([event[1:] for event in calls if event[0] == "insert"],
                         [("資料", "E:E", -4161, 0), ("資料", "B:C", -4161, 0), ("參照", "B:B", -4161, 0)])
        saved = next(event for event in calls if event[0] == "save")
        self.assertEqual(saved[2]["FileFormat"], 51)
        self.assertEqual(calls[-3:], [("close", {"SaveChanges": False}), ("quit",), ("uninit",)])
        self.assertEqual(self.source.read_bytes(), original)
        self.assertFalse(saved[1].exists())
        book = load_workbook(self.output)
        try:
            self.assertEqual([book["資料"][cell].value for cell in ("A2", "B2", "C2", "F2", "G2")],
                             ["99", "'02", "'02", "99", "'02"])
            self.assertEqual(book["參照"]["B2"].value, '=HYPERLINK("x")')
            self.assertEqual(book["參照"]["B2"].data_type, "s")
        finally:
            book.close()

    def test_standard_ooxml_features_reach_excel_without_old_safety_filter(self):
        printer = self.complex_source()
        with simulated_excel() as calls:
            export_excel(self.source, self.output, self.jobs("A"))
        opened = Path(next(event[1] for event in calls if event[0] == "open"))
        with ZipFile(opened) as source:
            self.assertIn(printer, source.namelist())
            element = ET.fromstring(source.read(SHEET_XML)).find(f"{{{MAIN}}}phoneticPr")
            self.assertEqual(element.attrib, {"fontId": "0", "type": "noConversion", "alignment": "left"})

    def test_mixed_insert_and_replace_preserve_style_and_original_coordinates(self):
        jobs = self.mixed_output_fixture()
        prior = self.source.read_bytes()
        with simulated_excel() as calls:
            export_excel(self.source, self.output, jobs)
        self.assert_mixed_output()
        self.assertEqual(self.source.read_bytes(), prior)
        self.assertEqual(sum(item[0] == "dispatch" for item in calls), 1)
        first_insert = next(index for index, event in enumerate(calls) if event[0] == "insert")
        self.assertTrue(any(event[:2] == ("write", "參照") for event in calls[:first_insert]))
        self.assertFalse(any(event[2] == "A2:A4" for event in calls if event[0] == "write"))

    def test_conflicting_replacements_stop_before_com(self):
        jobs = self.mixed_output_fixture()
        with simulated_excel() as calls, self.assertRaisesRegex(ValueError, "資料.*A2.*衝突"):
            export_excel(self.source, self.output, [jobs[1], jobs[1]])
        self.assertFalse(calls)
        self.assertFalse(self.output.exists())

    def test_warnings_find_replaced_formula_and_affected_a1_ranges(self):
        book = self.create_book()
        sheet = book.active
        sheet["A3"], sheet["E2"], sheet["F2"] = "=1+1", "=LEN(A2)", "=COUNTA(A1:D2)"
        book.create_sheet("參照")["B1"] = "='資料'!$A$2"
        book.save(self.source)
        book.close()
        first, = self.jobs("A")
        second, = self.jobs("D")
        plan = build_plan([(*first, REPLACE_SOURCE), second], validate_excel_text)
        self.assertEqual(formula_warnings(self.source, plan),
                         (["資料!A3"], ["資料!E2", "資料!F2", "參照!B1"]))

    def test_invalid_preview_count_and_duplicate_rows_fail_before_com(self):
        self.simple_source()
        jobs = self.jobs("A")
        jobs[0][0].entries[0].rows.append(2)
        with simulated_excel() as calls, self.assertRaisesRegex(ValueError, "列號無效或重複"):
            export_excel(self.source, self.output, jobs)
        self.assertFalse(calls)
        self.assertFalse(self.output.exists())

    def test_save_open_close_and_quit_errors_preserve_previous_output_and_release(self):
        self.simple_source()
        self.output.write_bytes(b"prior")
        jobs = self.jobs("A")
        for phase in ("dispatch", "open", "save", "close", "quit"):
            with self.subTest(phase=phase):
                with simulated_excel(fail_at=phase) as calls:
                    with self.assertRaises((SimulatedComError, ExcelUnavailable)):
                        export_excel(self.source, self.output, jobs)
                self.assertEqual(calls[-1], ("uninit",))
                if phase != "dispatch":
                    self.assertEqual(calls[-2], ("quit",))
                if phase in ("close", "save", "quit"):
                    self.assertEqual(calls[-3], ("close", {"SaveChanges": False}))
                self.assertEqual(self.output.read_bytes(), b"prior")
                self.assertFalse(list(self.folder.glob("~TSMC-*")))

    def test_verify_saved_data_and_concurrent_destination_are_checked_before_publish(self):
        self.simple_source()
        jobs = self.jobs("A")
        self.output.write_bytes(b"prior")

        def corrupt(target):
            with target.open("rb") as stream:
                book = load_workbook(stream)
            with closing(book):
                book.active["B2"] = 2
                book.save(target)

        def concurrent(_target):
            self.output.write_bytes(b"changed")

        open_file, unlink = io.open, Path.unlink
        readers = []

        def track_readers(path, *args, **kwargs):
            stream = open_file(path, *args, **kwargs)
            if isinstance(path, (str, Path)) and Path(path).name.startswith("~TSMC-"):
                readers.append(stream)
            return stream

        def unlink_if_closed(path, *, missing_ok=False):
            if path.name.startswith("~TSMC-") and any(not stream.closed for stream in readers):
                raise PermissionError("暫存檔的讀取控制代碼尚未釋放")
            unlink(path, missing_ok=missing_ok)

        for action, error, expected in ((corrupt, "B2.*與轉換預覽不符", b"prior"),
                                        (concurrent, "輸出檔案在處理期間已有變更", b"changed")):
            readers.clear()
            with self.subTest(error=error), simulated_excel(after_save=action), \
                    patch("io.open", track_readers), patch.object(Path, "unlink", unlink_if_closed):
                with self.assertRaisesRegex(ValueError, error):
                    export_excel(self.source, self.output, jobs)
                self.assertEqual(self.output.read_bytes(), expected)
                self.assertTrue(readers)
                self.assertTrue(all(stream.closed for stream in readers))
                self.assertFalse(list(self.folder.glob("~TSMC-*")))

    def test_staged_cleanup_error_preserves_original_error(self):
        self.simple_source()
        jobs = self.jobs("A")
        self.output.write_bytes(b"prior")
        cleanup_error = PermissionError("模擬暫存成品仍被占用")
        with simulated_excel(fail_at="save"), patch.object(Path, "unlink", side_effect=cleanup_error):
            with self.assertRaisesRegex(SimulatedComError, "模擬 save 失敗") as raised:
                export_excel(self.source, self.output, jobs)
        self.assertIn(str(cleanup_error), raised.exception.__notes__[0])
        self.assertEqual(self.output.read_bytes(), b"prior")
        staged, = self.folder.glob("~TSMC-*")
        staged.unlink()

    def test_ten_thousand_results_are_written_in_batches(self):
        book = Workbook(write_only=True)
        sheet = book.create_sheet("資料")
        sheet.append(("標題",))
        for index in range(10000):
            sheet.append(("99",) if index != 6000 else (None, "保持空白"))
        book.save(self.source)
        book.close()
        with simulated_excel() as calls:
            export_excel(self.source, self.output, self.jobs("A"))
        widths = [event[-1] for event in calls if event[0] == "write"]
        self.assertEqual(widths, [BATCH_ROWS, BATCH_ROWS, 10001 - 2 * BATCH_ROWS])

    def test_excel_4_macros_are_rejected_before_open(self):
        self.simple_source()

        def macro_sheet(data):
            manifest = ET.fromstring(data)
            ET.SubElement(manifest, "Override", ContentType="application/vnd.ms-excel.macrosheet+xml")
            return ET.tostring(manifest)

        jobs = self.jobs("A")
        self.amend({"[Content_Types].xml": macro_sheet})
        with simulated_excel() as calls, self.assertRaisesRegex(ValueError, "Excel 4.0"):
            export_excel(self.source, self.output, jobs)
        self.assertFalse(calls)


@unittest.skipUnless(sys.platform == "win32", "需要 Windows 及 Microsoft Excel 實機")
class NativeExcelOutput(ExportFixture, unittest.TestCase):
    def test_native_mixed_replace_and_insert_with_formats(self):
        jobs = self.mixed_output_fixture()
        original = self.source.read_bytes()
        export_excel(self.source, self.output, jobs)
        self.assertEqual(self.source.read_bytes(), original)
        self.assert_mixed_output()

    def test_native_insert_and_save_preserve_features_and_cross_sheet_references(self):
        self.complex_source()
        self.assert_native_result()

    def assert_native_result(self):
        original = self.source.read_bytes()
        jobs = self.jobs("D", "A", "A", target="02") + self.jobs("A", sheet="參照", target="=1+1")
        export_excel(self.source, self.output, jobs)
        self.assertEqual(self.source.read_bytes(), original)
        with self.output.open("rb") as stream, closing(load_workbook(stream)) as book:
            sheet = book["資料"]
            self.assertEqual([sheet[cell].value for cell in ("B2", "C2", "D2", "F2", "G2")],
                             ["02", "02", "連結", "99", "02"])
            self.assertEqual(book["參照"]["A1"].value.replace("'", ""), "=資料!$F$2")
            self.assertEqual(book["參照"]["B2"].data_type, "s")
            self.assertEqual(book["參照"]["B2"].value, "=1+1")
            self.assertEqual(sheet["I2"].value, "=COUNTA(D2,F2)")
            self.assertTrue(sheet["G2"].font.bold)
            self.assertAlmostEqual(sheet.column_dimensions["F"].width, 27, delta=1)
            self.assertEqual(sheet["D2"].hyperlink.target, "https://example.org/")
            self.assertEqual(sheet["D2"].comment.text, "原有說明")
            self.assertEqual(str(sheet.merged_cells), "J2:K2")
            self.assertEqual(sheet.auto_filter.ref, "A1:F3")
            self.assertEqual(sheet.tables["DataTable"].ref, "M2:N3")
            self.assertEqual(len(sheet._charts), 1)
            self.assertEqual(sheet._charts[0].series[0].val.numRef.f.replace("'", ""), "資料!$N$3")
            self.assertEqual(len(sheet.conditional_formatting["D2:D3"]), 1)
            self.assertEqual(str(sheet.data_validations.dataValidation[0].sqref), "N3")
            self.assertEqual(sheet.print_area, "'資料'!$A$1:$N$8")
            self.assertEqual(sheet.page_setup.paperSize, int(sheet.PAPERSIZE_A4))
            self.assertEqual(sheet.page_setup.orientation, "landscape")
            self.assertAlmostEqual(sheet.page_margins.left, 0.42)
        # xlNormalLoad：實機重新開啟成品，讓 Excel 檢查原生格式。
        with ExcelApplication() as excel:
            excel.open(self.output)
            self.assertGreaterEqual(excel.book.Worksheets.Item("資料").Shapes.Count, 2)

    def test_native_xlsm_and_ten_thousand_results(self):
        book = Workbook(write_only=True)
        sheet = book.create_sheet("資料")
        sheet.append(("標題",))
        for _ in range(10000):
            sheet.append(("99",))
        book.save(self.source)
        book.close()
        macro_book = self.source.with_suffix(".xlsm")
        with ExcelApplication() as excel:
            excel.open(self.source)
            excel.save_as(macro_book, 52)
        self.source = macro_book
        self.output = self.output.with_suffix(".xlsm")
        jobs = self.jobs("A", target="'=02")
        before = time.monotonic()
        export_excel(self.source, self.output, jobs)
        self.assertLess(time.monotonic() - before, 90)
        with ExcelApplication() as excel:
            excel.open(self.output)
            self.assertEqual(excel.book.Worksheets.Item("資料").Range("B10001").Value2, "'=02")

    def test_native_success_and_failure_close_only_their_excel_processes(self):
        from ctypes import wintypes

        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel.OpenProcess.argtypes = (wintypes.DWORD, wintypes.BOOL, wintypes.DWORD)
        kernel.OpenProcess.restype = wintypes.HANDLE
        kernel.WaitForSingleObject.argtypes = (wintypes.HANDLE, wintypes.DWORD)
        kernel.WaitForSingleObject.restype = wintypes.DWORD
        kernel.CloseHandle.argtypes = (wintypes.HANDLE,)
        handles = []

        class TrackedApplication(ExcelApplication):
            def __enter__(self):
                import win32process

                session = super().__enter__()
                try:
                    pid = win32process.GetWindowThreadProcessId(session.app.Hwnd)[1]
                    handle = kernel.OpenProcess(0x00100000, False, pid)  # SYNCHRONIZE
                    if not handle:
                        raise ctypes.WinError(ctypes.get_last_error())
                    handles.append((pid, handle))
                except BaseException as exc:
                    self.__exit__(type(exc), exc, exc.__traceback__)
                    raise
                return session

        self.simple_source()
        jobs = self.jobs("A")
        try:
            with TrackedApplication() as existing, patch("excel_com.ExcelApplication", TrackedApplication):
                existing.open(self.source)
                export_excel(self.source, self.output, jobs)
                before = self.output.read_bytes()
                with patch.object(TrackedApplication, "save_as", side_effect=OSError("寫入中斷")):
                    with self.assertRaisesRegex(OSError, "寫入中斷"):
                        export_excel(self.source, self.output, jobs)
                self.assertEqual(self.output.read_bytes(), before)
                self.assertEqual(len(handles), 3)
                for pid, handle in handles[1:]:
                    self.assertNotEqual(pid, handles[0][0])
                    self.assertEqual(kernel.WaitForSingleObject(handle, 15000), 0)
                self.assertEqual(existing.app.Workbooks.Count, 1)
        finally:
            for _, handle in handles:
                kernel.CloseHandle(handle)

    @unittest.skipUnless(os.environ.get("TSMC_EXCEL_VBA_FIXTURE"), "需要具備真實 VBA 的測試活頁簿")
    def test_native_preserves_vba_in_real_fixture(self):
        self.source = self.source.with_suffix(".xlsm")
        self.output = self.output.with_suffix(".xlsm")
        shutil.copyfile(os.environ["TSMC_EXCEL_VBA_FIXTURE"], self.source)
        self.assertTrue(has_vba(self.source))
        with self.source.open("rb") as stream, closing(load_workbook(stream, read_only=True)) as book:
            name = book.worksheets[0].title
        export_excel(self.source, self.output, self.jobs("A", sheet=name))
        self.assertTrue(has_vba(self.output))
        with ExcelApplication() as excel:
            excel.open(self.output)
            self.assertTrue(excel.book.HasVBProject)
