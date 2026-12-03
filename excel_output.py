"""檢查 OOXML 相依關係，且只改寫需要更新的 Excel 元件。"""
from __future__ import annotations

import posixpath
import re
from bisect import bisect_right
from collections import defaultdict
from dataclasses import dataclass, field
from functools import cached_property
from urllib.parse import unquote, urlsplit
from xml.dom import Node, minidom
from xml.etree import ElementTree as ET
from xml.parsers.expat import ExpatError

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
VML = "urn:schemas-microsoft-com:vml"
EXCEL_VML = "urn:schemas-microsoft-com:office:excel"
MAX_COLUMN = 16384
MAX_ROW = 1048576
BASE_PARTS = {
    "[Content_Types].xml", "_rels/.rels", "docProps/app.xml", "docProps/core.xml", "docProps/custom.xml",
}
WORKBOOK_RELATIONS = {
    "worksheet", "styles", "theme", "sharedStrings", "calcChain",
}
SHEET_RELATIONS = {
    "hyperlink": "超連結", "comments": "註解", "vmlDrawing": "傳統繪圖／註解框",
    "table": "Excel 組件／表格", "drawing": "圖片或圖表",
}
UNSUPPORTED_SHEET = {
    "conditionalFormatting": "條件式格式", "dataValidations": "資料驗證", "customSheetViews": "自訂工作表檢視",
    "extLst": "進階工作表擴充", "controls": "表單控制項", "oleObjects": "嵌入物件",
    "pivotTableParts": "樞紐分析表", "scenarios": "分析藍本", "protectedRanges": "受保護範圍",
    "sheetProtection": "工作表保護", "cellWatches": "監看儲存格", "smartTags": "智慧標籤",
}
SAFE_SHEET = {
    "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr",
    "autoFilter", "sortState", "mergeCells", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
    "headerFooter", "rowBreaks", "colBreaks", "drawing", "legacyDrawing", "tableParts", "ignoredErrors",
}
RELATION_LABELS = {
    **SHEET_RELATIONS, "chart": "圖表", "image": "圖片", "pivotTable": "樞紐分析表",
    "externalLink": "外部活頁簿連結", "oleObject": "嵌入物件", "control": "表單控制項",
    "ctrlProp": "表單控制項", "printerSettings": "印表機設定", "threadedComment": "對話式註解",
    "legacyDrawingHF": "頁首頁尾繪圖", "chartsheet": "圖表工作表", "person": "註解作者資料",
}
VBA_RELATION = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
SIMPLE_FUNCTIONS = {
    "SUM", "SUMIF", "SUMIFS", "AVERAGE", "AVERAGEIF", "AVERAGEIFS",
    "MIN", "MAX", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS",
    "ABS", "AND", "OR", "NOT", "IF", "IFERROR", "ROUND", "ROUNDUP", "ROUNDDOWN",
    "LEFT", "RIGHT", "MID", "LEN", "LOWER", "UPPER", "TRIM", "CONCATENATE",
    "VLOOKUP", "HLOOKUP", "INDEX", "MATCH", "SUBTOTAL", "DATE", "YEAR", "MONTH", "DAY",
}


class UnsafeWorkbook(ValueError):
    """原始元件的保留或相依關係無法確認。"""


class InsertionBlocked(UnsafeWorkbook):
    """已確認至少可改用最右側方案的插欄限制。"""


@dataclass(frozen=True)
class Feature:
    sheet: str
    kind: str
    region: str

    def error(self, reason):
        return UnsafeWorkbook(f"工作表「{self.sheet}」｜{self.kind}｜範圍 {self.region}：{reason}")

    def at_relation(self, kind):
        return Feature(self.sheet, RELATION_LABELS.get(kind, kind or "未知關聯"), self.region)


@dataclass(frozen=True)
class Relation:
    id: str
    type: str
    target: str
    mode: str

    @property
    def kind(self):
        return self.type.rsplit("/", 1)[-1]


def node_children(node, name=None, namespace=MAIN):
    return [item for item in node.childNodes if item.nodeType == Node.ELEMENT_NODE
            and (name is None or (item.localName == name and item.namespaceURI == namespace))]


def first(node, name, namespace=MAIN):
    return next(iter(node_children(node, name, namespace)), None)


def xml_text(node):
    return "".join(child.data for child in node.childNodes
                   if child.nodeType in (Node.TEXT_NODE, Node.CDATA_SECTION_NODE))


def set_xml_text(node, value):
    for child in list(node.childNodes):
        node.removeChild(child)
    node.appendChild(node.ownerDocument.createTextNode(str(value)))


def make_element(parent, name):
    qualified = f"{parent.prefix}:{name}" if parent.prefix else name
    return parent.ownerDocument.createElementNS(MAIN, qualified)


def bounds(ref):
    start, top, end, bottom = range_boundaries(ref)
    start, top, end, bottom = start or 1, top or 1, end or MAX_COLUMN, bottom or MAX_ROW
    if not (1 <= start <= end <= MAX_COLUMN and 1 <= top <= bottom <= MAX_ROW):
        raise ValueError(ref)
    return start, top, end, bottom


def coordinate(column, row):
    return f"{get_column_letter(column)}{row}"


def relationship_path(owner):
    folder, filename = posixpath.split(owner)
    return posixpath.join(folder, "_rels", filename + ".rels")


class WorkbookPackage:
    def __init__(self, archive, source, destination):
        self.archive = archive
        names = [name for name in archive.namelist() if not name.endswith("/")]
        self.members = set(names)
        if len(names) != len(self.members):
            raise UnsafeWorkbook("活頁簿層級｜重複 OOXML 元件｜範圍 整份活頁簿：無法確認唯一元件。")
        self.source, self.destination = source, destination
        self.allowed = set(BASE_PARTS)
        self.sheets = {}
        self.by_name = {}
        self.insert_issues = []
        self.append_issues = []
        self.reference_columns = defaultdict(int)
        self._inspect()

    def xml(self, part, feature, *, dom=False):
        try:
            raw = self.archive.read(part)
            # OOXML 不需要 DTD；拒絕無法安全重寫的實體宣告。
            if b"<!DOCTYPE" in raw.replace(b"\x00", b"").upper():
                raise ValueError("含 DTD")
            return minidom.parseString(raw) if dom else ET.fromstring(raw)
        except (KeyError, ValueError, ET.ParseError, ExpatError) as exc:
            raise feature.error("關聯指向的 XML 遺失或結構無效。") from exc

    def relationships(self, owner, feature, *, root=False):
        part = "_rels/.rels" if root else relationship_path(owner)
        if part not in self.members:
            return {}
        self.allowed.add(part)
        xml = self.xml(part, feature)
        if xml.tag != f"{{{PACKAGE}}}Relationships":
            raise feature.error("關聯檔案的 XML 結構無效。")
        result = {}
        for node in xml:
            relation = Relation(node.get("Id", ""), node.get("Type", ""), node.get("Target", ""),
                                node.get("TargetMode", "Internal"))
            if (node.tag != f"{{{PACKAGE}}}Relationship" or not all((relation.id, relation.type, relation.target))
                    or relation.id in result or relation.mode not in ("Internal", "External")):
                raise feature.error("元件關聯的類型、目標或識別碼無效。")
            result[relation.id] = relation
        return result

    def target(self, owner, relation, feature):
        if relation.mode != "Internal":
            raise feature.error("此元件要求內部關聯，但目標指向外部。")
        target = urlsplit(relation.target)
        if target.scheme or target.netloc or target.query or target.fragment:
            raise feature.error("內部元件的目標格式無法確認。")
        name = unquote(target.path)
        part = posixpath.normpath(name.lstrip("/") if name.startswith("/")
                                  else posixpath.join(posixpath.dirname(owner), name))
        if part not in self.members or part.startswith("../") or "\\" in part:
            raise feature.error("內部關聯目標不存在或路徑無效。")
        self.allowed.add(part)
        return part

    def _inspect(self):
        all_sheets = Feature("全部", "活頁簿結構", "整份活頁簿")
        manifest = self.xml("[Content_Types].xml", all_sheets)
        if manifest.tag != f"{{{CONTENT_TYPES}}}Types":
            raise all_sheets.error("元件類型清單的 XML 結構無效。")
        self.content_types = {unquote(item.get("PartName", "")).lstrip("/"): item.get("ContentType", "")
                              for item in manifest.findall(f"{{{CONTENT_TYPES}}}Override")}
        self.default_types = {item.get("Extension", "").lower(): item.get("ContentType", "")
                              for item in manifest.findall(f"{{{CONTENT_TYPES}}}Default")}
        root_relations = self.relationships("", all_sheets, root=True)
        workbooks = [rel for rel in root_relations.values() if rel.type == OFFICE + "/officeDocument"]
        if len(workbooks) != 1:
            raise all_sheets.error("找不到唯一的活頁簿關聯。")
        workbook = self.target("", workbooks[0], all_sheets)
        for relation in root_relations.values():
            if relation != workbooks[0]:
                target = self.target("", relation, all_sheets.at_relation(relation.kind))
                if target not in BASE_PARTS:
                    raise all_sheets.at_relation(relation.kind).error("無法確認此活頁簿層級元件可完整保留。")
        root = self.xml(workbook, all_sheets)
        if root.tag != f"{{{MAIN}}}workbook":
            raise all_sheets.error("活頁簿 XML 格式不受支援。")
        relations = self.relationships(workbook, all_sheets)
        for relation in relations.values():
            feature = all_sheets.at_relation(relation.kind)
            if relation.kind in WORKBOOK_RELATIONS and relation.type == OFFICE + "/" + relation.kind:
                self.target(workbook, relation, feature)
            elif relation.type == VBA_RELATION:
                if self.source.suffix.lower() != ".xlsm":
                    raise feature.error("含巨集的來源須使用 .xlsm。")
                self.target(workbook, relation, feature)
            else:
                raise feature.error("無法確認活頁簿層級的關聯及欄位相依性。")
        for node in root.findall(f"./{{{MAIN}}}sheets/{{{MAIN}}}sheet"):
            name = node.get("name", "")
            feature = Feature(name, "工作表", "整張工作表")
            relation = relations.get(node.get(f"{{{OFFICE}}}id"))
            if relation is None or relation.type != OFFICE + "/worksheet":
                raise feature.error("找不到有效的工作表關聯。")
            part = self.target(workbook, relation, feature)
            if name.casefold() in self.by_name or any(other.part == part for other in self.sheets.values()):
                raise feature.error("重複的工作表名稱或目標。")
            self.sheets[name] = Worksheet(self, name, part)
            self.by_name[name.casefold()] = name
        if not self.sheets:
            raise all_sheets.error("活頁簿沒有可輸出的工作表。")

        extensions = root.find(f"{{{MAIN}}}extLst")
        if extensions is not None:
            calculation_features = "{http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures}calcFeatures"
            if any(not list(extension) or any(item.tag != calculation_features for item in extension)
                   for extension in extensions):
                raise all_sheets.error("含進階活頁簿擴充，無法確認其中的欄位相依性。")
        for item in root.findall(f"./{{{MAIN}}}definedNames/{{{MAIN}}}definedName"):
            scope = "全部"
            if item.get("localSheetId", "").isdigit():
                index = int(item.get("localSheetId"))
                if index < len(self.sheets):
                    scope = list(self.sheets)[index]
            formula = item.text or ""
            name = item.get("name", "")
            if name == "_xlnm._FilterDatabase" and self._matches_filter(scope, formula):
                # 工作表的 autoFilter 會檢查同一個範圍。
                continue
            kind = "篩選範圍" if name == "_xlnm._FilterDatabase" else "定義名稱"
            feature = Feature(scope, f"{kind}「{name}」", formula or "活頁簿")
            self.insert_issues.append(feature.error("插欄可能改變名稱的參照。"))
            if formula:
                self.inspect_formula(formula, feature, "" if scope == "全部" else scope)
        for sheet in self.sheets.values():
            sheet.inspect()
        extra = self.members - self.allowed
        if extra:
            part = min(extra)
            raise all_sheets.error(f"含未識別或未建立關聯的元件（{posixpath.basename(part)}），"
                                   "無法確認原有結構的完整性。")

    def _matches_filter(self, scope, formula):
        if scope not in self.sheets or "!" not in formula:
            return False
        sheet, ref = formula.rsplit("!", 1)
        auto_filter = first(self.sheets[scope].root, "autoFilter")
        return (auto_filter is not None and sheet.strip("'").replace("''", "'") == scope
                and ref.replace("$", "") == auto_filter.getAttribute("ref"))

    def inspect_formula(self, formula, feature, default_sheet):
        """在最右側模式預留靜態參照欄位，遇到無法解析的參照則阻止。"""
        try:
            tokens = Tokenizer("=" + formula.removeprefix("=")).items
            for token in tokens:
                if token.type == "FUNC" and token.subtype == "OPEN":
                    if token.value[:-1].upper() not in SIMPLE_FUNCTIONS:
                        raise ValueError("可能有動態或未識別的函式")
                if token.type != "OPERAND" or token.subtype != "RANGE":
                    continue
                value = token.value
                if "!" in value:
                    sheet, ref = value.rsplit("!", 1)
                    sheet = sheet.removeprefix("'").removesuffix("'").replace("''", "'")
                    name = self.by_name.get(sheet.casefold())
                else:
                    name, ref = default_sheet, value
                if not name or not ref:
                    raise ValueError("未識別的工作表或範圍")
                _, _, end, _ = bounds(ref)
                self.reference_columns[name] = max(self.reference_columns[name], end)
        except (ValueError, IndexError, TokenizerError):
            self.append_issues.append(feature.error("無法確認公式、名稱或圖表參照是否會讀到新增的資料。"))

    def plans(self, jobs, append):
        per_sheet = defaultdict(list)
        for job in jobs:
            scan, _, _ = job
            if scan.sheet_name not in self.sheets:
                raise ValueError(f"找不到工作表「{scan.sheet_name}」")
            per_sheet[scan.sheet_name].append(job)

        def build(use_right_edge):
            if use_right_edge and self.append_issues:
                raise self.append_issues[0]
            return {
                name: self.sheets[name].plan(items, use_right_edge, self.reference_columns[name])
                for name, items in per_sheet.items()
            }

        if append:
            return build(True)
        try:
            if self.insert_issues:
                raise self.insert_issues[0]
            return build(False)
        except UnsafeWorkbook as insertion:
            try:
                build(True)
            except UnsafeWorkbook as right:
                # 欄位上限時，保留占用該空間的相依元件資訊。
                raise UnsafeWorkbook(f"{insertion}\n\n無法改用工作表最右側：{right}") from None
            raise InsertionBlocked(str(insertion)) from None

    def rewrite(self, plans, validate_text):
        changes = {}
        for name, plan in plans.items():
            changes.update(self.sheets[name].rewrite(plan, validate_text))
        return changes


@dataclass
class ColumnPlan:
    jobs: list
    insertions: tuple[int, ...] = ()
    destinations: list[int] = field(default_factory=list)

    def shift(self, column):
        return column + bisect_right(self.insertions, column)


class Worksheet:
    def __init__(self, package, name, part):
        self.package, self.name, self.part = package, name, part
        self.feature = Feature(name, "工作表", "整張工作表")
        self.document = package.xml(part, self.feature, dom=True)
        self.root = self.document.documentElement
        if self.root.namespaceURI != MAIN or self.root.localName != "worksheet":
            raise self.feature.error("工作表 XML 格式不受支援。")
        self.data = first(self.root, "sheetData")
        if self.data is None:
            raise self.feature.error("無法找到儲存格資料區。")
        self.columns = first(self.root, "cols")
        self.hyperlinks = first(self.root, "hyperlinks")
        self.comment_parts = {}
        self.vml_parts = {}
        self.insert_issues = []
        self.append_issues = []
        self.base_right = 0

    def limit(self, kind, ref, reason, *, right=None, workbook_level=False):
        feature = Feature(self.name, kind, ref or "整張工作表")
        error = feature.error(reason)
        if workbook_level:
            self.package.insert_issues.append(error)
        else:
            self.insert_issues.append((right, error))
        return feature

    def reserve(self, ref, feature):
        try:
            _, _, end, _ = bounds(ref)
            self.base_right = max(self.base_right, end)
            return end
        except ValueError:
            raise feature.error("範圍的儲存格座標無效。") from None

    @cached_property
    def rows(self):
        rows = {}
        last_row = 0
        for node in node_children(self.data, "row"):
            try:
                row = int(node.getAttribute("r") or last_row + 1)
            except ValueError:
                raise self.feature.error("儲存格資料列號無效。") from None
            if not last_row < row <= MAX_ROW:
                raise self.feature.error("儲存格資料列號無效或重複。")
            cells = {}
            last_column = 0
            for cell in node_children(node, "c"):
                ref = cell.getAttribute("r")
                column = last_column + 1
                if ref:
                    try:
                        column, cell_row, end, bottom = bounds(ref)
                    except ValueError:
                        raise Feature(self.name, "儲存格", ref).error("座標格式無效。") from None
                    if cell_row != row or end != column or bottom != row:
                        raise Feature(self.name, "儲存格", ref).error("座標與所在資料列不一致。")
                if not last_column < column <= MAX_COLUMN:
                    raise self.feature.error("儲存格欄號無效或重複。")
                cells[column] = cell
                last_column = column
            rows[row] = (node, cells)
            last_row = row
        return rows

    def inspect(self):
        for row, (_, cells) in self.rows.items():
            self.base_right = max(self.base_right, max(cells, default=0))
            for column, cell in cells.items():
                formula = first(cell, "f")
                if formula is None:
                    continue
                ref = formula.getAttribute("ref") or coordinate(column, row)
                feature = self.limit("公式", ref, "插欄可能改變此公式或其他工作表的欄位參照。",
                                     workbook_level=True)
                self.reserve(ref, feature)
                if formula.getAttribute("t") not in ("", "normal"):
                    self.package.append_issues.append(feature.error("此為共用、陣列或資料表公式，無法確認擴展範圍。"))
                else:
                    self.package.inspect_formula(xml_text(formula), feature, self.name)

        self._inspect_relations()
        for element in node_children(self.root):
            name = element.localName
            if name in UNSUPPORTED_SHEET or element.namespaceURI != MAIN or name not in SAFE_SHEET:
                region = element.getAttribute("sqref") or element.getAttribute("ref") or "整張工作表"
                feature = Feature(self.name, UNSUPPORTED_SHEET.get(name, name), region)
                raise feature.error("無法確認此元件的欄位相依性，已停止輸出。")
            if name == "mergeCells":
                for merge in node_children(element, "mergeCell"):
                    ref = merge.getAttribute("ref")
                    feature = Feature(self.name, "合併儲存格", ref)
                    end = self.reserve(ref, feature)
                    self.limit(feature.kind, ref, "插欄可能拆開或移動合併範圍。", right=end)
            elif name in ("autoFilter", "sortState"):
                ref = element.getAttribute("ref")
                if ref:
                    feature = Feature(self.name, "篩選／排序", ref)
                    end = self.reserve(ref, feature)
                    self.limit(feature.kind, ref, "插欄可能改變篩選欄位或排序範圍。", right=end)
            elif name == "sheetViews":
                for view in node_children(element, "sheetView"):
                    pane = first(view, "pane")
                    ref = view.getAttribute("topLeftCell") or (pane.getAttribute("topLeftCell") if pane else "")
                    if pane is not None or ref:
                        self.limit("工作表窗格", ref, "插欄可能改變凍結或分割位置。")
            elif name in ("rowBreaks", "colBreaks", "ignoredErrors"):
                region = "整張工作表"
                self.limit(name if name == "ignoredErrors" else "分頁線", region, "無法安全更新插欄後的位置。")
                if name == "colBreaks":
                    self.base_right = max(self.base_right, *[int(child.getAttribute("id"))
                                                           for child in node_children(element, "brk")], 0)

        if self.columns:
            prior = 0
            for column in node_children(self.columns, "col"):
                start, stop = column.getAttribute("min"), column.getAttribute("max")
                if not (start.isdigit() and stop.isdigit() and prior < int(start) <= int(stop) <= MAX_COLUMN):
                    raise Feature(self.name, "欄位格式", f"欄 {start}:{stop}").error("欄位格式範圍無效或重疊。")
                prior = int(stop)
                self.base_right = max(self.base_right, prior)
        dimension = first(self.root, "dimension")
        if dimension is not None and dimension.getAttribute("ref"):
            self.reserve(dimension.getAttribute("ref"), self.feature)

    def _inspect_relations(self):
        package = self.package
        relations = package.relationships(self.part, self.feature)
        expected = {"hyperlink": "hyperlink", "drawing": "drawing",
                    "legacyDrawing": "vmlDrawing", "tablePart": "table"}
        for element in self.root.getElementsByTagNameNS(MAIN, "*"):
            rel_id = element.getAttributeNS(OFFICE, "id")
            if rel_id and (rel_id not in relations or expected.get(element.localName) != relations[rel_id].kind):
                region = element.getAttribute("ref") or "整張工作表"
                relation = expected.get(element.localName, element.localName)
                raise Feature(self.name, RELATION_LABELS.get(relation, relation), region).error(
                    "工作表引用的關聯識別碼不存在或類型不符。")
        for relation in relations.values():
            feature = self.feature.at_relation(relation.kind)
            if relation.kind not in SHEET_RELATIONS or relation.type != OFFICE + "/" + relation.kind:
                raise feature.error("無法確認此元件可安全保留。")
            if relation.kind == "hyperlink":
                if relation.mode != "External":
                    raise feature.error("超連結關聯的目標模式無法確認。")
                links = [link for link in node_children(self.hyperlinks, "hyperlink")
                         if link.getAttributeNS(OFFICE, "id") == relation.id] if self.hyperlinks else []
                if not links:
                    raise feature.error("找不到此超連結關聯對應的儲存格。")
                for link in links:
                    ref = link.getAttribute("ref")
                    if relation.target.startswith("#"):
                        internal = self.limit("活頁簿內超連結", ref, "插欄可能改變超連結的目的座標。",
                                              workbook_level=True)
                        package.inspect_formula(relation.target[1:], internal, self.name)
                    elif (not urlsplit(relation.target).scheme and not relation.target.startswith(("/", "\\"))
                          and package.source.resolve().parent != package.destination.resolve().parent):
                        raise Feature(self.name, "相對路徑超連結", ref).error(
                            "另存到其他資料夾會改變連結目標。請將結果存到來源檔案所在的資料夾。")
                continue
            part = package.target(self.part, relation, feature)
            if relation.kind == "table":
                self._inspect_table(part, feature)
            elif relation.kind == "drawing":
                self._inspect_drawing(part, feature)
            elif relation.kind == "comments":
                self._inspect_comments(part, feature)
            else:
                self._inspect_vml(part, feature)

        if self.hyperlinks:
            for link in node_children(self.hyperlinks, "hyperlink"):
                ref = link.getAttribute("ref")
                feature = Feature(self.name, "超連結", ref)
                self.reserve(ref, feature)
                if not link.getAttributeNS(OFFICE, "id"):
                    if not link.getAttribute("location"):
                        raise feature.error("找不到超連結目標。")
                    internal = self.limit("活頁簿內超連結", ref, "插欄可能改變超連結的目的座標。",
                                          workbook_level=True)
                    package.inspect_formula(link.getAttribute("location"), internal, self.name)

        comments = [note.getAttribute("ref").upper() for _, notes in self.comment_parts.values() for note in notes]
        shapes = [
            coordinate(int(xml_text(first(shape, "Column", EXCEL_VML))) + 1,
                       int(xml_text(first(shape, "Row", EXCEL_VML))) + 1)
            for _, shapes in self.vml_parts.values() for shape in shapes
        ]
        if sorted(comments) != sorted(shapes) or len(comments) != len(set(comments)):
            region = next(iter(set(comments).symmetric_difference(shapes)), "整張工作表")
            raise Feature(self.name, "註解／註解框", region).error("註解與 VML 註解框的座標未能一一對應。")

    def _inspect_table(self, part, feature):
        root = self.package.xml(part, feature)
        ref = root.get("ref", "")
        if root.tag != f"{{{MAIN}}}table" or not ref:
            raise feature.error("Excel 表格 XML 結構無效。")
        kind = f"{feature.kind}「{root.get('displayName', '')}」"
        feature = Feature(self.name, kind, ref)
        end = self.reserve(ref, feature)
        self.limit(kind, ref, "插欄可能改變表格範圍與結構化參照。", right=end)
        for formula in root.findall(f".//{{{MAIN}}}calculatedColumnFormula") + root.findall(f".//{{{MAIN}}}totalsRowFormula"):
            self.limit(kind, ref, "無法安全更新表格公式的參照。", workbook_level=True)
            self.package.inspect_formula(formula.text or "", feature, self.name)

    def _inspect_drawing(self, part, feature):
        package = self.package
        root = package.xml(part, feature)
        relations = package.relationships(part, feature)
        used = set()
        if root.tag != f"{{{DRAWING}}}wsDr":
            raise feature.error("繪圖 XML 結構無效。")
        for anchor in root:
            start = self._drawing_marker(anchor, "from")
            end = self._drawing_marker(anchor, "to")
            # 只有明確的雙儲存格錨點能確認右界。
            region = f"{start}:{end}" if start and end else (start or "整張工作表")
            bounded = anchor.tag == f"{{{DRAWING}}}twoCellAnchor" and start and end
            content = [node for node in anchor if node.tag.split("}")[-1] not in
                       ("from", "to", "pos", "ext", "clientData")]
            if len(content) != 1:
                raise Feature(self.name, "繪圖物件", region).error("無法辨識繪圖錨點中的元件。")
            item, = content
            is_picture = item.tag == f"{{{DRAWING}}}pic"
            kind = "圖片" if is_picture else "圖表"
            feature = Feature(self.name, kind, region)
            if not bounded:
                self.append_issues.append(feature.error("錨點未提供可確認的右側儲存格，無法選擇安全的最右側位置。"))
                self.limit(kind, region, "無法確認插欄是否會改變圖片或圖表的錨點。")
            else:
                self.limit(kind, region, "插欄會改變圖片或圖表的錨點。", right=self.reserve(end, feature))
            if is_picture:
                links = [node for node in item.iter()
                         if node.get(f"{{{OFFICE}}}embed") or node.get(f"{{{OFFICE}}}link")]
                ids = [node.get(f"{{{OFFICE}}}embed") for node in links]
                expected = "image"
            elif item.tag == f"{{{DRAWING}}}graphicFrame":
                ids = [node.get(f"{{{OFFICE}}}id") for node in item.iter(f"{{{CHART}}}chart")]
                expected = "chart"
            else:
                raise feature.error("此繪圖含無法安全處理的形狀或控制項。")
            if len(ids) != 1 or ids[0] not in relations or relations[ids[0]].type != OFFICE + "/" + expected:
                raise feature.error("無法確認繪圖的內部圖片或圖表關聯。")
            target = package.target(part, relations[ids[0]], feature)
            used.add(ids[0])
            if expected == "image":
                extension = posixpath.splitext(target)[1].lstrip(".").lower()
                media_type = package.content_types.get(target, package.default_types.get(extension, ""))
                if not media_type.startswith("image/"):
                    raise feature.error("圖片關聯目標未宣告有效的圖片內容類型。")
            else:
                chart = package.xml(target, feature)
                if chart.tag != f"{{{CHART}}}chartSpace":
                    raise feature.error("圖表 XML 結構無效。")
                if package.relationships(target, feature):
                    raise feature.error("圖表含額外關聯，無法確認完整保留。")
                for formula in chart.iter(f"{{{CHART}}}f"):
                    self.limit(kind, region, "無法安全更新圖表的資料來源參照。", workbook_level=True)
                    package.inspect_formula(formula.text or "", feature, self.name)
        if used != set(relations):
            raise feature.error("繪圖含未辨識的額外關聯。")

    @staticmethod
    def _drawing_marker(anchor, name):
        marker = anchor.find(f"{{{DRAWING}}}{name}")
        if marker is None:
            return ""
        try:
            column = 1 + int(marker.findtext(f"{{{DRAWING}}}col"))
            row = 1 + int(marker.findtext(f"{{{DRAWING}}}row"))
            return coordinate(column, row) if 1 <= column <= MAX_COLUMN and 1 <= row <= MAX_ROW else ""
        except (TypeError, ValueError):
            return ""

    def _inspect_comments(self, part, feature):
        document = self.package.xml(part, feature, dom=True)
        root = document.documentElement
        if root.namespaceURI != MAIN or root.localName != "comments":
            raise feature.error("註解 XML 結構無效。")
        notes = list(root.getElementsByTagNameNS(MAIN, "comment"))
        for note in notes:
            ref = note.getAttribute("ref")
            self.reserve(ref, Feature(self.name, "註解", ref))
        self.comment_parts[part] = document, notes

    def _inspect_vml(self, part, feature):
        document = self.package.xml(part, feature, dom=True)
        root = document.documentElement
        notes = list(root.getElementsByTagNameNS(EXCEL_VML, "ClientData"))
        shapes = list(root.getElementsByTagNameNS(VML, "shape"))
        if (not notes or len(shapes) != len(notes)
                or any(len(shape.getElementsByTagNameNS(EXCEL_VML, "ClientData")) != 1 for shape in shapes)
                or self.package.relationships(part, feature)):
            raise feature.error("VML 包含無法確認的形狀、表單控制項或外部相依元件。")
        for data in notes:
            kind = data.getAttribute("ObjectType")
            if kind != "Note":
                raise feature.error(f"VML 物件為「{kind or '未知'}」，並非可移動的傳統註解框。")
            try:
                row = 1 + int(xml_text(first(data, "Row", EXCEL_VML)))
                column = 1 + int(xml_text(first(data, "Column", EXCEL_VML)))
                if not 1 <= row <= MAX_ROW or not 1 <= column <= MAX_COLUMN:
                    raise ValueError
                anchor = first(data, "Anchor", EXCEL_VML)
                coords = [int(item.strip()) for item in xml_text(anchor).split(",")] if anchor else []
                if anchor and (len(coords) != 8 or not 0 <= coords[0] <= coords[4] < MAX_COLUMN):
                    raise ValueError
            except (AttributeError, ValueError):
                raise feature.error("註解框的欄列座標或錨點無效。") from None
            self.base_right = max(self.base_right, column, coords[4] + 1 if coords else 0)
        self.vml_parts[part] = document, notes

    def plan(self, jobs, append, reference_right):
        if append:
            if self.append_issues:
                raise self.append_issues[0]
            right = max(self.base_right, reference_right, *(job[0].column for job in jobs))
            if right + len(jobs) > MAX_COLUMN:
                raise Feature(self.name, "既有欄位或相依參照", f"A:{get_column_letter(right)}").error(
                    "保留原有範圍後，最右側沒有足夠的 Excel 欄位。")
            return ColumnPlan(jobs, destinations=list(range(right + 1, right + len(jobs) + 1)))

        plan = ColumnPlan(jobs, tuple(sorted(job[0].column + 1 for job in jobs)))
        for end, error in self.insert_issues:
            if end is None or end >= plan.insertions[0]:
                raise error
        right = max(self.base_right, *(job[0].column for job in jobs))
        if plan.shift(right) > MAX_COLUMN or right + len(jobs) > MAX_COLUMN:
            raise Feature(self.name, "欄位容量", f"A:{get_column_letter(right)}").error("插入後超出 Excel 欄位上限。")
        offsets = defaultdict(int)
        for scan, _, _ in jobs:
            offsets[scan.column] += 1
            plan.destinations.append(plan.shift(scan.column) + offsets[scan.column])
        if self.hyperlinks:
            for link in node_children(self.hyperlinks, "hyperlink"):
                ref = link.getAttribute("ref")
                start, _, end, _ = bounds(ref)
                if plan.shift(start) - start != plan.shift(end) - end:
                    raise Feature(self.name, "超連結", ref).error("插欄會拆開跨欄的超連結範圍。")
        return plan

    @staticmethod
    def _shift_range(ref, plan):
        start, top, end, bottom = bounds(ref)
        first_cell = coordinate(plan.shift(start), top)
        return first_cell if start == end and top == bottom else first_cell + ":" + coordinate(plan.shift(end), bottom)

    def rewrite(self, plan, validate_text):
        rows = self.rows
        original_cols = []
        if self.columns:
            for node in node_children(self.columns, "col"):
                original_cols.append((int(node.getAttribute("min")), int(node.getAttribute("max")), node))
        rightmost = 0
        top_used, first_used, last_used = MAX_ROW, MAX_COLUMN, 0
        result_cells = defaultdict(dict)
        for (scan, header, make_header), dest in zip(plan.jobs, plan.destinations):
            if make_header and scan.start_row > 1:
                validate_text(header)
                if header:
                    result_cells[scan.start_row - 1][dest] = (scan.column, header)
            for entry in scan.entries:
                if entry.conversion.result:
                    for row in entry.rows:
                        result_cells[row][dest] = (scan.column, entry.conversion.result)
            for row, (_, cells) in rows.items():
                original = cells.get(scan.column)
                if original is not None and original.hasAttribute("s"):
                    result_cells[row].setdefault(dest, (scan.column, ""))

        for row in sorted(set(rows) | set(result_cells)):
            row_node, originals = rows.get(row, (None, {}))
            if row_node is None:
                row_node = make_element(self.data, "row")
                row_node.setAttribute("r", str(row))
            else:
                self.data.removeChild(row_node)
            self.data.appendChild(row_node)
            if not row_node.hasAttribute("r"):
                row_node.setAttribute("r", str(row))
            if (plan.insertions or row in result_cells) and row_node.hasAttribute("spans"):
                row_node.removeAttribute("spans")
            cells = {}
            for column, cell in originals.items():
                new_column = plan.shift(column)
                if plan.insertions or not cell.hasAttribute("r"):
                    cell.setAttribute("r", coordinate(new_column, row))
                cells[new_column] = cell
                row_node.removeChild(cell)
            # 既有列屬性與擴充內容保留；依欄序將儲存格放在列的非儲存格元素前。
            suffix = next(iter(node_children(row_node)), None)
            for dest, (source, text) in result_cells.get(row, {}).items():
                cell = make_element(row_node, "c")
                cell.setAttribute("r", coordinate(dest, row))
                original = originals.get(source)
                if original is not None and original.hasAttribute("s"):
                    cell.setAttribute("s", original.getAttribute("s"))
                if text:
                    cell.setAttribute("t", "inlineStr")
                    inline = make_element(cell, "is")
                    body = make_element(inline, "t")
                    body.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve")
                    # XML 解析會正規化 CR；用字元參照保留原始換行內容。
                    body.appendChild(self.document.createTextNode(text))
                    inline.appendChild(body)
                    cell.appendChild(inline)
                cells[dest] = cell
            for _, cell in sorted(cells.items()):
                row_node.insertBefore(cell, suffix)
            if cells:
                first_used = min(first_used, min(cells))
                rightmost = max(rightmost, max(cells))
                top_used = min(top_used, row)
                last_used = row

        dimension = first(self.root, "dimension")
        if dimension is not None and dimension.hasAttribute("ref"):
            left, top, end, bottom = bounds(dimension.getAttribute("ref"))
            first_used, rightmost = min(first_used, plan.shift(left)), max(rightmost, plan.shift(end))
            top_used, last_used = min(top_used, top), max(last_used, bottom)
        if dimension is not None and rightmost:
            left_top = coordinate(first_used, top_used)
            right_bottom = coordinate(rightmost, last_used)
            dimension.setAttribute("ref", left_top if left_top == right_bottom else f"{left_top}:{right_bottom}")

        if original_cols:
            mapped = {}
            for start, stop, node in original_cols:
                self.columns.removeChild(node)
                first_column, last_column = plan.shift(start), plan.shift(stop)
                node.setAttribute("min", str(first_column))
                node.setAttribute("max", str(last_column))
                mapped[first_column] = node
            for (scan, _, _), dest in zip(plan.jobs, plan.destinations):
                defined = next((item for item in original_cols if item[0] <= scan.column <= item[1]), None)
                if defined:
                    start, stop, node = defined
                    if not plan.shift(start) <= dest <= plan.shift(stop):
                        duplicate = node.cloneNode(deep=True)
                        duplicate.setAttribute("min", str(dest))
                        duplicate.setAttribute("max", str(dest))
                        mapped[dest] = duplicate
            for _, node in sorted(mapped.items()):
                self.columns.appendChild(node)

        changes = {}
        if plan.insertions:
            if self.hyperlinks:
                for link in node_children(self.hyperlinks, "hyperlink"):
                    link.setAttribute("ref", self._shift_range(link.getAttribute("ref"), plan))
            for view in node_children(first(self.root, "sheetViews"), "sheetView") if first(self.root, "sheetViews") else []:
                for selection in node_children(view, "selection"):
                    if selection.hasAttribute("activeCell"):
                        selection.setAttribute("activeCell", self._shift_range(selection.getAttribute("activeCell"), plan))
                    if selection.hasAttribute("sqref"):
                        selection.setAttribute("sqref", " ".join(self._shift_range(ref, plan)
                                                                 for ref in selection.getAttribute("sqref").split()))
            for part, (document, notes) in self.comment_parts.items():
                for note in notes:
                    note.setAttribute("ref", self._shift_range(note.getAttribute("ref"), plan))
                changes[part] = serialize(document)
            for part, (document, notes) in self.vml_parts.items():
                for data in notes:
                    column = first(data, "Column", EXCEL_VML)
                    set_xml_text(column, plan.shift(int(xml_text(column)) + 1) - 1)
                    anchor = first(data, "Anchor", EXCEL_VML)
                    if anchor:
                        values = xml_text(anchor).split(",")
                        for offset in (0, 4):
                            values[offset] = str(plan.shift(int(values[offset]) + 1) - 1)
                        set_xml_text(anchor, ", ".join(part.strip() for part in values))
                changes[part] = serialize(document)
        changes[self.part] = serialize(self.document)
        return changes


def serialize(document):
    return document.toxml(encoding="UTF-8").replace(b"\r", b"&#13;")
