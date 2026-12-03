"""以合成 OOXML 活頁簿驗證可保留的元件、相依關係及替代輸出。"""
import base64
import posixpath
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.styles import Font
from openpyxl.worksheet.table import Table

from excel_output import CHART, DRAWING, EXCEL_VML, MAIN, OFFICE, PACKAGE, InsertionBlocked, UnsafeWorkbook
from excel_processor import export_excel, scan_excel

PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgSLgAAAGUATE+xdLsAAAAAElFTkSuQmCC")
DRAWINGML = "http://schemas.openxmlformats.org/drawingml/2006/main"
CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
SHEET_RELS = "xl/worksheets/_rels/sheet1.xml.rels"
DRAWING_PART = "xl/drawings/drawing1.xml"
DRAWING_RELS = "xl/drawings/_rels/drawing1.xml.rels"
IMAGE_PART = "xl/media/image1.png"


class OoxmlOutput(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)
        self.source = self.folder / "相容性.xlsx"
        self.output = self.folder / "結果.xlsx"

    def new_book(self):
        book = Workbook()
        sheet = book.active
        sheet.title = "資料工作表"
        sheet["A2"] = "99"
        sheet["D2"] = "02"
        sheet["B2"].font = Font(bold=True)
        sheet["B2"] = "原始格式"
        return book, sheet

    def jobs(self, *columns, sheet_name="資料工作表"):
        return [
            (scan_excel(self.source, sheet_name, column + "2",
                        [{"source": "99", "target": "一般"}, {"source": "02", "target": "噪音"}],
                        ";", ";"), f"結果 {index}", True)
            for index, column in enumerate(columns, 1)
        ]

    def amend(self, updates):
        temporary = self.folder / "原始封裝.xlsx"
        with ZipFile(self.source) as old, ZipFile(temporary, "w") as new:
            for part in old.namelist():
                data = old.read(part)
                if part in updates:
                    data = updates.pop(part)(data)
                new.writestr(part, data)
            for part, update in updates.items():
                new.writestr(part, update(None))
        temporary.replace(self.source)

    def preserved_parts(self, changed):
        with ZipFile(self.source) as original, ZipFile(self.output) as output:
            self.assertIsNone(output.testzip())
            self.assertEqual(set(original.namelist()), set(output.namelist()))
            for name in set(original.namelist()) - set(changed):
                self.assertEqual(original.read(name), output.read(name), name)
            root = ET.fromstring(output.read(SHEET_RELS))
            for rel in root:
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target")
                part = target.lstrip("/") if target.startswith("/") else posixpath.normpath(
                    posixpath.join("xl/worksheets", target))
                self.assertIn(part, output.namelist())

    def test_insert_moves_hyperlink_notes_vml_and_styles(self):
        book, sheet = self.new_book()
        sheet["D2"].hyperlink = "https://example.org/中文?value=02"
        sheet["D2"].comment = Comment("原有註解", "作者")
        sheet["E3"] = "原始"
        sheet["E3"].comment = Comment("另一則", "作者")
        sheet.column_dimensions["D"].width = 35
        book.create_sheet("其他").cell(1, 1, "原樣保留")
        book.save(self.source)
        book.close()
        with ZipFile(self.source) as source:
            self.assertIn(SHEET_RELS, source.namelist())
            vml = next(part for part in source.namelist() if part.endswith(".vml"))
            comments = next(part for part in source.namelist() if "comment" in part and part.endswith(".xml"))

        def with_anchor(data):
            root = ET.fromstring(data)
            notes = root.findall(f".//{{{EXCEL_VML}}}ClientData")
            ET.SubElement(notes[0], f"{{{EXCEL_VML}}}Anchor").text = "3, 7, 1, 0, 5, 8, 4, 0"
            return ET.tostring(root)

        self.amend({vml: with_anchor})
        original = self.source.read_bytes()
        export_excel(self.source, self.output, self.jobs("D", "A", "A"))
        self.assertEqual(self.source.read_bytes(), original)
        self.preserved_parts({"xl/worksheets/sheet1.xml", comments, vml})
        result = load_workbook(self.output)
        try:
            sheet = result["資料工作表"]
            self.assertEqual([sheet.cell(2, col).value for col in range(1, 8)],
                             ["99", "一般", "一般", "原始格式", None, "02", "噪音"])
            self.assertTrue(sheet["D2"].font.bold)
            self.assertEqual(sheet.column_dimensions["F"].width, 35)
            self.assertEqual(sheet.column_dimensions["G"].width, 35)
            self.assertEqual(sheet["F2"].hyperlink.target, "https://example.org/中文?value=02")
            self.assertEqual(sheet["F2"].hyperlink.ref, "F2")
            self.assertEqual(sheet["F2"].comment.text, "原有註解")
            self.assertEqual(sheet["H3"].comment.text, "另一則")
            self.assertIsNone(sheet["G2"].comment)
        finally:
            result.close()
        with ZipFile(self.output) as result:
            root = ET.fromstring(result.read(vml))
            notes = root.findall(f".//{{{EXCEL_VML}}}ClientData")
            self.assertEqual([note.findtext(f"{{{EXCEL_VML}}}Column") for note in notes], ["5", "7"])
            self.assertEqual(notes[0].findtext(f"{{{EXCEL_VML}}}Anchor"), "5, 7, 1, 0, 8, 8, 4, 0")

    def complex_fixture(self):
        book, sheet = self.new_book()
        sheet["D1"], sheet["E1"], sheet["E2"] = "代碼", "數量", 3
        sheet.add_table(Table(displayName="Table1", ref="D1:E2"))
        sheet["F2"] = "=SUM(E2:E3)+T2"
        sheet.merge_cells("G2:H2")
        sheet["G2"] = "合併"
        sheet.auto_filter.ref = "A1:C3"
        chart = BarChart()
        chart.add_data(Reference(sheet, min_col=5, min_row=1, max_row=2), titles_from_data=True)
        chart.anchor = TwoCellAnchor(_from=AnchorMarker(col=8, row=4), to=AnchorMarker(col=15, row=12))
        sheet.add_chart(chart)
        book.save(self.source)
        book.close()

        def add_png_type(data):
            root = ET.fromstring(data)
            ET.SubElement(root, f"{{{CONTENT_TYPES}}}Default", Extension="png", ContentType="image/png")
            return ET.tostring(root)

        def add_png_relationship(data):
            root = ET.fromstring(data)
            ET.SubElement(root, f"{{{PACKAGE}}}Relationship",
                          Id="rId2", Type=OFFICE + "/image", Target="../media/image1.png")
            return ET.tostring(root)

        picture = f"""
        <xdr:twoCellAnchor xmlns:xdr="{DRAWING}" xmlns:a="{DRAWINGML}" xmlns:r="{OFFICE}">
          <xdr:from><xdr:col>14</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
          <xdr:to><xdr:col>17</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
          <xdr:pic>
            <xdr:nvPicPr><xdr:cNvPr id="2" name="測試圖片"/><xdr:cNvPicPr/></xdr:nvPicPr>
            <xdr:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
            <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
          </xdr:pic><xdr:clientData/>
        </xdr:twoCellAnchor>
        """

        def add_png_drawing(data):
            root = ET.fromstring(data)
            root.append(ET.fromstring(picture))
            return ET.tostring(root)

        self.amend({"[Content_Types].xml": add_png_type, DRAWING_PART: add_png_drawing,
                    DRAWING_RELS: add_png_relationship, IMAGE_PART: lambda _: PNG})

    def test_append_preserves_formula_merge_filter_table_picture_and_chart(self):
        self.complex_fixture()
        jobs = self.jobs("D", "A")
        original = self.source.read_bytes()
        with self.assertRaisesRegex(InsertionBlocked, "資料工作表.*公式.*F2"):
            export_excel(self.source, self.output, jobs)
        self.assertFalse(self.output.exists())
        export_excel(self.source, self.output, jobs, append=True)
        self.assertEqual(self.source.read_bytes(), original)
        self.preserved_parts({"xl/worksheets/sheet1.xml"})
        result = load_workbook(self.output)
        try:
            sheet = result["資料工作表"]
            self.assertEqual(sheet["U2"].value, "噪音")
            self.assertEqual(sheet["V2"].value, "一般")
            self.assertIsNone(sheet["T2"].value)
            self.assertEqual(sheet["F2"].value, "=SUM(E2:E3)+T2")
            self.assertEqual(str(sheet.merged_cells), "G2:H2")
            self.assertEqual(sheet.auto_filter.ref, "A1:C3")
            self.assertEqual(sheet.tables["Table1"].ref, "D1:E2")
            self.assertEqual(len(sheet._charts), 1)
        finally:
            result.close()
        with ZipFile(self.output) as archive:
            root = ET.fromstring(archive.read(DRAWING_PART))
            self.assertEqual(len(root.findall(f".//{{{CHART}}}chart")), 1)
            self.assertEqual(len(root.findall(f".//{{{DRAWING}}}pic")), 1)
            self.assertEqual(archive.read(IMAGE_PART), PNG)

    def test_issues_include_sheet_type_and_range(self):
        for kind, ref, feature in (
            ("合併儲存格", "C3:D3", lambda sheet: sheet.merge_cells("C3:D3")),
            ("篩選", "A1:C3", lambda sheet: setattr(sheet.auto_filter, "ref", "A1:C3")),
            ("公式", "C3", lambda sheet: sheet.cell(3, 3, "=A2")),
            ("圖表", "C3:F7", self.add_chart),
        ):
            with self.subTest(kind=kind):
                book, sheet = self.new_book()
                feature(sheet)
                book.save(self.source)
                book.close()
                with self.assertRaises(InsertionBlocked) as caught:
                    export_excel(self.source, self.output, self.jobs("A"))
                for field in (sheet.title, kind, ref, "插欄"):
                    self.assertIn(field, str(caught.exception))

    @staticmethod
    def add_chart(sheet):
        chart = BarChart()
        chart.anchor = TwoCellAnchor(_from=AnchorMarker(col=2, row=2), to=AnchorMarker(col=5, row=6))
        sheet.add_chart(chart)

    def test_unknown_relationship_and_whole_row_formula_fail_safely(self):
        book, sheet = self.new_book()
        sheet["B2"].hyperlink = "https://example.org"
        sheet["F2"] = "=COUNTA(2:2)"
        book.save(self.source)
        book.close()
        jobs = self.jobs("A")
        self.output.write_bytes(b"prior")
        with self.assertRaises(UnsafeWorkbook) as caught:
            export_excel(self.source, self.output, jobs)
        self.assertNotIsInstance(caught.exception, InsertionBlocked)
        self.assertIn("公式", str(caught.exception))
        self.assertIn("沒有足夠", str(caught.exception))
        self.assertEqual(self.output.read_bytes(), b"prior")

        def add_unknown(data):
            root = ET.fromstring(data)
            ET.SubElement(root, f"{{{PACKAGE}}}Relationship",
                          Id="rId63", Type=OFFICE + "/oleObject", Target="../embeddings/oleObject1.bin")
            return ET.tostring(root)

        self.amend({SHEET_RELS: add_unknown, "xl/embeddings/oleObject1.bin": lambda _: b"unsupported"})
        for append in (False, True):
            with self.assertRaisesRegex(UnsafeWorkbook, "資料工作表.*嵌入物件.*整張工作表"):
                export_excel(self.source, self.output, jobs, append=append)
            self.assertEqual(self.output.read_bytes(), b"prior")

    def test_application_can_insert_to_right_of_independent_structure(self):
        book, sheet = self.new_book()
        sheet.merge_cells("A6:B6")
        book.create_sheet("其餘").merge_cells("A1:J2")
        book.save(self.source)
        book.close()
        export_excel(self.source, self.output, self.jobs("D"))
        result = load_workbook(self.output)
        try:
            self.assertEqual(result["資料工作表"]["E2"].value, "噪音")
            self.assertEqual(str(result["資料工作表"].merged_cells), "A6:B6")
            self.assertEqual(str(result["其餘"].merged_cells), "A1:J2")
        finally:
            result.close()

    def test_relative_hyperlink_and_external_link_scope(self):
        book, sheet = self.new_book()
        sheet["D2"].hyperlink = "其他檔案.xlsx"
        book.save(self.source)
        book.close()
        subfolder = self.folder / "不同資料夾"
        with self.assertRaisesRegex(UnsafeWorkbook, "資料工作表.*相對路徑超連結.*D2"):
            export_excel(self.source, subfolder / "結果.xlsx", self.jobs("A"), append=True)
        self.assertFalse(subfolder.exists())
        export_excel(self.source, self.output, self.jobs("A"))
        self.preserved_parts({"xl/worksheets/sheet1.xml"})
        result = load_workbook(self.output)
        try:
            self.assertEqual(result.active["E2"].hyperlink.target, "其他檔案.xlsx")
        finally:
            result.close()

    def test_unbounded_drawing_reports_why_neither_mode_is_safe(self):
        book, sheet = self.new_book()
        sheet.add_chart(BarChart(), "F3")
        book.save(self.source)
        book.close()
        with self.assertRaises(UnsafeWorkbook) as caught:
            export_excel(self.source, self.output, self.jobs("A"))
        self.assertNotIsInstance(caught.exception, InsertionBlocked)
        self.assertIn("圖表", str(caught.exception))
        self.assertIn("F3", str(caught.exception))
        self.assertIn("右側儲存格", str(caught.exception))
        self.assertFalse(self.output.exists())
