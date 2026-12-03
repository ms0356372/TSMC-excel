"""以合成 OOXML 活頁簿驗證可保留的元件、相依關係及替代輸出。"""
import base64
import posixpath
import struct
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table

from excel_output import CHART, DRAWING, EXCEL_VML, MAIN, OFFICE, PACKAGE, PRINTER_TYPE, UnsafeWorkbook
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
        sheet.auto_filter.add_filter_column(1, ["原始格式"])
        sheet.print_area = "A1:M20"
        sheet.print_title_cols = "D:E"
        sheet.print_title_rows = "1:2"
        sheet.conditional_formatting.add("D4:E6", FormulaRule(formula=['$D4<>""'], font=Font(bold=True)))
        validation = DataValidation(type="list", formula1="$A$2:$A$4")
        validation.add("E4:E6")
        sheet.add_data_validation(validation)
        book.create_sheet("另一頁")["A1"] = "='資料工作表'!$D$2"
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

    def test_insertion_preserves_and_updates_worksheet_dependencies(self):
        self.complex_fixture()
        original = self.source.read_bytes()
        export_excel(self.source, self.output, self.jobs("D", "A"))
        self.assertEqual(self.source.read_bytes(), original)
        self.preserved_parts({"xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml", "xl/workbook.xml",
                              "xl/tables/table1.xml", DRAWING_PART, "xl/charts/chart1.xml"})
        result = load_workbook(self.output)
        try:
            sheet = result["資料工作表"]
            self.assertEqual(sheet["B2"].value, "一般")
            self.assertEqual(sheet["F2"].value, "噪音")
            self.assertEqual(sheet["H2"].value, "=SUM(G2:G3)+V2")
            self.assertEqual(str(sheet.merged_cells), "I2:J2")
            self.assertEqual(sheet.auto_filter.ref, "A1:D3")
            self.assertEqual(sheet.auto_filter.filterColumn[0].colId, 2)
            self.assertEqual(sheet.tables["Table1"].ref, "E1:G2")
            self.assertEqual([column.name for column in sheet.tables["Table1"].tableColumns],
                             ["代碼", "結果 1", "數量"])
            self.assertEqual(sheet.tables["Table1"].autoFilter.ref, "E1:G2")
            self.assertEqual(sheet.print_area, "'資料工作表'!$A$1:$O$20")
            self.assertEqual((sheet.print_title_cols, sheet.print_title_rows), ("$E:$G", "$1:$2"))
            rule, = sheet.conditional_formatting["E4:G6"]
            self.assertEqual(rule.formula, ['$E4<>""'])
            rule, = sheet.data_validations.dataValidation
            self.assertEqual(str(rule.sqref), "G4:G6")
            self.assertEqual(rule.formula1, "$A$2:$A$4")
            self.assertEqual(result["另一頁"]["A1"].value, "='資料工作表'!$E$2")
            self.assertEqual(len(sheet._charts), 1)
        finally:
            result.close()
        with ZipFile(self.output) as archive:
            root = ET.fromstring(archive.read(DRAWING_PART))
            anchors = root.findall(f"./{{{DRAWING}}}twoCellAnchor")
            self.assertEqual([node.findtext(f"./{{{DRAWING}}}from/{{{DRAWING}}}col") for node in anchors],
                             ["10", "16"])
            chart = ET.fromstring(archive.read("xl/charts/chart1.xml"))
            self.assertIn("'資料工作表'!$G$2", [item.text for item in chart.iter(f"{{{CHART}}}f")])
            self.assertEqual(archive.read(IMAGE_PART), PNG)

    def test_split_merge_and_unknown_relationship_fail_safely(self):
        book, sheet = self.new_book()
        sheet["B2"].hyperlink = "https://example.org"
        sheet.merge_cells("A3:C3")
        book.save(self.source)
        book.close()
        jobs = self.jobs("A")
        self.output.write_bytes(b"prior")
        with self.assertRaisesRegex(UnsafeWorkbook, "資料工作表.*合併儲存格.*A3:C3"):
            export_excel(self.source, self.output, jobs)
        self.assertEqual(self.output.read_bytes(), b"prior")

        def add_unknown(data):
            root = ET.fromstring(data)
            ET.SubElement(root, f"{{{PACKAGE}}}Relationship",
                          Id="rId63", Type=OFFICE + "/oleObject", Target="../embeddings/oleObject1.bin")
            return ET.tostring(root)

        self.amend({SHEET_RELS: add_unknown, "xl/embeddings/oleObject1.bin": lambda _: b"unsupported"})
        with self.assertRaisesRegex(UnsafeWorkbook, "資料工作表.*嵌入物件.*整張工作表"):
            export_excel(self.source, self.output, jobs)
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
            export_excel(self.source, subfolder / "結果.xlsx", self.jobs("A"))
        self.assertFalse(subfolder.exists())
        export_excel(self.source, self.output, self.jobs("A"))
        self.preserved_parts({"xl/worksheets/sheet1.xml"})
        result = load_workbook(self.output)
        try:
            self.assertEqual(result.active["E2"].hyperlink.target, "其他檔案.xlsx")
        finally:
            result.close()

    def test_one_cell_chart_anchor_moves_without_changing_dimensions(self):
        book, sheet = self.new_book()
        sheet.add_chart(BarChart(), "F3")
        book.save(self.source)
        book.close()
        export_excel(self.source, self.output, self.jobs("A"))
        with ZipFile(self.source) as original, ZipFile(self.output) as result:
            old = ET.fromstring(original.read(DRAWING_PART))[0]
            new = ET.fromstring(result.read(DRAWING_PART))[0]
            self.assertEqual(new.findtext(f"./{{{DRAWING}}}from/{{{DRAWING}}}col"), "6")
            self.assertEqual(old.find(f"{{{DRAWING}}}ext").attrib, new.find(f"{{{DRAWING}}}ext").attrib)

    def fixture_with_printer(self, *, damage=None):
        book, sheet = self.new_book()
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.page_setup.id = "rId8"
        sheet.page_margins.left = 0.42
        sheet.page_margins.right = 0.51
        sheet.print_options.horizontalCentered = True
        sheet.print_area = ["B1:D8", "F1:G5"]
        sheet.print_title_cols = "B:D"
        sheet.print_title_rows = "1:2"
        sheet.oddHeader.center.text = "報表"
        book.save(self.source)
        book.close()
        # DEVMODEW 固定欄位，印表機資料是原樣保留的二進位元件。
        driver = bytearray(220)
        device_name = "測試印表機".encode("utf-16le")
        driver[:len(device_name)] = device_name
        struct.pack_into("<HHHHIhh", driver, 64, 0x0401, 0x0100, len(driver), 0, 3, 2, 9)
        part = "xl/printConfig/device-a.bin"

        def manifest(data):
            root = ET.fromstring(data)
            ET.SubElement(root, f"{{{CONTENT_TYPES}}}Override", PartName="/" + part,
                          ContentType="application/octet-stream" if damage == "mime" else PRINTER_TYPE)
            return ET.tostring(root)

        def relations(_):
            root = ET.Element(f"{{{PACKAGE}}}Relationships")
            ET.SubElement(root, f"{{{PACKAGE}}}Relationship",
                          Id="rId9" if damage == "id" else "rId8",
                          Type=OFFICE + ("/vmlDrawing" if damage == "type" else "/printerSettings"),
                          Target="../printConfig/device-a.bin")
            return ET.tostring(root)

        updates = {"[Content_Types].xml": manifest, SHEET_RELS: relations}
        if damage != "target":
            updates[part] = lambda _: bytes(driver)
        self.amend(updates)
        return part, bytes(driver)

    def test_printer_settings_remain_byte_identical_and_print_ranges_shift(self):
        part, driver = self.fixture_with_printer()
        jobs = self.jobs("A", "D")
        source_bytes = self.source.read_bytes()
        export_excel(self.source, self.output, jobs)
        self.assertEqual(self.source.read_bytes(), source_bytes)
        self.preserved_parts({"xl/worksheets/sheet1.xml", "xl/workbook.xml"})
        with ZipFile(self.output) as archive:
            self.assertEqual(archive.read(part), driver)
            sheet = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
            self.assertEqual(sheet.find(f"{{{MAIN}}}pageSetup").get(f"{{{OFFICE}}}id"), "rId8")
        result = load_workbook(self.output)
        try:
            sheet = result.active
            self.assertEqual(sheet.page_setup.paperSize, int(sheet.PAPERSIZE_A4))
            self.assertEqual(sheet.page_setup.orientation, "landscape")
            self.assertEqual((sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight), (1, 0))
            self.assertEqual((sheet.page_margins.left, sheet.page_margins.right), (0.42, 0.51))
            self.assertTrue(sheet.print_options.horizontalCentered)
            self.assertEqual(sheet.oddHeader.center.text, "報表")
            self.assertEqual(sheet.print_title_cols, "$C:$E")
            self.assertEqual(sheet.print_title_rows, "$1:$2")
            self.assertEqual(sheet.print_area, "'資料工作表'!$C$1:$E$8,'資料工作表'!$H$1:$I$5")
        finally:
            result.close()

    def test_broken_printer_relationships_are_reported_without_writing_output(self):
        for damage in ("id", "type", "target", "mime"):
            with self.subTest(damage=damage):
                self.fixture_with_printer(damage=damage)
                self.output.write_bytes(b"prior")
                with self.assertRaisesRegex(UnsafeWorkbook, "資料工作表.*印表機設定.*整張工作表"):
                    export_excel(self.source, self.output, self.jobs("A"))
                self.assertEqual(self.output.read_bytes(), b"prior")

    def test_passive_custom_xml_and_default_printer_content_type(self):
        part, _ = self.fixture_with_printer()
        custom = "customXml/unlisted.xml"
        custom_xml = b'<settings xmlns="urn:example:transport"><source>A2</source></settings>'

        def root_relationships(data):
            root = ET.fromstring(data)
            ET.SubElement(root, f"{{{PACKAGE}}}Relationship", Id="rIdCustom",
                          Type=OFFICE + "/customXml", Target=custom)
            return ET.tostring(root)

        def manifest(data):
            root = ET.fromstring(data)
            override = next(node for node in root if node.get("PartName") == "/" + part)
            root.remove(override)
            ET.SubElement(root, f"{{{CONTENT_TYPES}}}Default", Extension="bin", ContentType=PRINTER_TYPE)
            return ET.tostring(root)

        self.amend({"[Content_Types].xml": manifest, "_rels/.rels": root_relationships, custom: lambda _: custom_xml})
        export_excel(self.source, self.output, self.jobs("A"))
        self.preserved_parts({"xl/worksheets/sheet1.xml", "xl/workbook.xml"})
        with ZipFile(self.output) as output:
            self.assertEqual(output.read(custom), custom_xml)

    def test_shared_formula_and_calc_chain_follow_inserted_column(self):
        book, sheet = self.new_book()
        sheet["B2"] = "23"
        sheet["B3"] = "42"
        sheet["C2"], sheet["C3"] = "=B2*2", "=B3*2"
        book.save(self.source)
        book.close()

        def elide_copied_formula(data):
            root = ET.fromstring(data)
            for row in (2, 3):
                formula = root.find(f".//{{{MAIN}}}c[@r='C{row}']/{{{MAIN}}}f")
                formula.set("t", "shared")
                formula.set("si", "0")
                if row == 2:
                    formula.set("ref", "C2:C3")
                else:
                    formula.text = None
            return ET.tostring(root)

        def relations(data):
            root = ET.fromstring(data)
            ET.SubElement(root, f"{{{PACKAGE}}}Relationship", Id="rIdChain",
                          Type=OFFICE + "/calcChain", Target="calcChain.xml")
            return ET.tostring(root)

        def manifest(data):
            root = ET.fromstring(data)
            ET.SubElement(root, f"{{{CONTENT_TYPES}}}Override", PartName="/xl/calcChain.xml",
                          ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml")
            return ET.tostring(root)

        chain = f'<calcChain xmlns="{MAIN}"><c r="C2" i="1"/><c r="C3"/></calcChain>'.encode()
        self.amend({"xl/worksheets/sheet1.xml": elide_copied_formula,
                    "xl/_rels/workbook.xml.rels": relations,
                    "[Content_Types].xml": manifest, "xl/calcChain.xml": lambda _: chain})
        export_excel(self.source, self.output, self.jobs("A"))
        result = load_workbook(self.output)
        try:
            self.assertEqual(result.active["D2"].value, "=C2*2")
            self.assertEqual(result.active["D3"].value, "=C3*2")
        finally:
            result.close()
        with ZipFile(self.output) as output:
            self.assertEqual([item.get("r") for item in ET.fromstring(output.read("xl/calcChain.xml"))],
                             ["D2", "D3"])

    def test_duplicate_cell_coordinates_stop_export_and_preserve_destination(self):
        book, _ = self.new_book()
        book.save(self.source)
        book.close()
        jobs = self.jobs("A")

        def duplicate_cell(data):
            root = ET.fromstring(data)
            row = root.find(f".//{{{MAIN}}}row[@r='2']")
            ET.SubElement(row, f"{{{MAIN}}}c", r="D2", t="inlineStr")
            return ET.tostring(root)

        self.amend({"xl/worksheets/sheet1.xml": duplicate_cell})
        self.output.write_bytes(b"previous")
        with self.assertRaisesRegex(UnsafeWorkbook, "資料工作表.*儲存格欄號無效或重複"):
            export_excel(self.source, self.output, jobs)
        self.assertEqual(self.output.read_bytes(), b"previous")
