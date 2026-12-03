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
from openpyxl.formula.translate import Translator, TranslatorError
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
    "table": "Excel 組件／表格", "drawing": "圖片或圖表", "printerSettings": "印表機設定",
}
UNSUPPORTED_SHEET = {
    "customSheetViews": "自訂工作表檢視",
    "extLst": "進階工作表擴充", "controls": "表單控制項", "oleObjects": "嵌入物件",
    "pivotTableParts": "樞紐分析表", "scenarios": "分析藍本", "protectedRanges": "受保護範圍",
    "sheetProtection": "工作表保護", "cellWatches": "監看儲存格", "smartTags": "智慧標籤",
}
SAFE_SHEET = {
    "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr",
    "autoFilter", "sortState", "mergeCells", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
    "headerFooter", "rowBreaks", "colBreaks", "drawing", "legacyDrawing", "tableParts", "ignoredErrors",
    "conditionalFormatting", "dataValidations", "legacyDrawingHF",
}
RELATION_LABELS = {
    **SHEET_RELATIONS, "chart": "圖表", "image": "圖片", "pivotTable": "樞紐分析表",
    "externalLink": "外部活頁簿連結", "oleObject": "嵌入物件", "control": "表單控制項",
    "ctrlProp": "表單控制項", "printerSettings": "印表機設定", "threadedComment": "對話式註解",
    "legacyDrawingHF": "頁首頁尾繪圖", "chartsheet": "圖表工作表", "person": "註解作者資料",
}
VBA_RELATION = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
PRINTER_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"
DOCUMENT_TYPE_PREFIX = "application/vnd.openxmlformats-package."
CELL_REF = re.compile(r"(\$?)([A-Z]{1,3})(\$?[1-9][0-9]*)?", re.IGNORECASE)
ROW_RANGE = re.compile(r"\$?[1-9][0-9]*:\$?[1-9][0-9]*")
DEFINED_IDENTIFIER = re.compile(r"[^\W\d][\w.]*|[\\][\w.]+", re.UNICODE)
STRUCTURED_REF = re.compile(r"(?:[^\W\d][\w.]*)?\[.+\]", re.DOTALL)


class UnsafeWorkbook(ValueError):
    """原始元件的保留或相依關係無法確認。"""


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


def passive_part(kind, mime):
    """可按內容類型驗證的附屬資料不依賴固定封裝路徑。"""
    return (
        mime.startswith(("image/", DOCUMENT_TYPE_PREFIX + "core-properties"))
        or mime == PRINTER_TYPE
        or mime in (
            "application/vnd.openxmlformats-officedocument.extended-properties+xml",
            "application/vnd.openxmlformats-officedocument.custom-properties+xml",
            "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
            "application/vnd.ms-office.chartstyle+xml",
            "application/vnd.ms-office.chartcolorstyle+xml",
            "application/vnd.ms-excel.person+xml",
        )
        or (kind in ("customXml", "customUI", "ui", "extensibility") and mime in ("application/xml", "text/xml"))
    )


def shift_range(ref, plan, feature):
    try:
        start, top, end, bottom = bounds(ref)
        if plan.shift(end) > MAX_COLUMN:
            raise ValueError
        a, b = coordinate(plan.shift(start), top), coordinate(plan.shift(end), bottom)
        return a if a == b else f"{a}:{b}"
    except ValueError:
        raise feature.error("儲存格參照無效或插欄後超出 Excel 欄位上限。") from None


def check_relative_reference(column, reference_plan, context):
    origin_plan, ranges = context
    origin = ranges[0][0]
    offset = column - origin
    expected = reference_plan.shift(column) - origin_plan.shift(origin)
    boundaries = set(origin_plan.insertions)
    boundaries.update(point - offset for point in reference_plan.insertions)
    for left, _, right, _ in ranges:
        columns = {left, right}
        columns.update(point for point in boundaries if left <= point <= right)
        columns.update(point - 1 for point in boundaries if left <= point - 1 <= right)
        if any(reference_plan.shift(cell + offset) - origin_plan.shift(cell) != expected for cell in columns):
            raise ValueError("跨插入位置的相對公式無法用同一條規則保留")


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
        self.formulas = []
        self.related_documents = {}
        self.sheet_ids = {}
        self.calc_chain = None
        self.has_cell_formulas = False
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

    def media_type(self, part):
        extension = posixpath.splitext(part)[1].lstrip(".").lower()
        return self.content_types.get(part, self.default_types.get(extension, ""))

    def preserve(self, owner, relations, feature, used=None, compatible=None):
        """驗證不需要欄位位移的關聯樹，輸出時原樣複製各元件。"""
        used = set() if used is None else used
        for relation in relations.values():
            detail = feature.at_relation(relation.kind)
            if relation.mode == "External":
                self.check_external(relation.target, detail)
                continue
            part = self.target(owner, relation, detail)
            if part in used:
                continue
            used.add(part)
            if compatible and not compatible(relation.kind, self.media_type(part)):
                raise detail.error("無法確認附屬元件與工作表座標無關。")
            self.preserve(part, self.relationships(part, detail), detail, used, compatible)

    def check_external(self, target, feature):
        if (not re.match(r"^[A-Za-z][A-Za-z0-9+.-]*:", target)
                and not target.startswith(("/", "\\"))
                and self.source.resolve().parent != self.destination.resolve().parent):
            raise feature.error("另存到其他資料夾會改變相對路徑目標。")

    @cached_property
    def relation_documents(self):
        return {}

    def _relation_document(self, owner, feature):
        part = relationship_path(owner)
        if part not in self.relation_documents:
            self.relation_documents[part] = self.xml(part, feature, dom=True)
        return self.relation_documents[part]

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
                if relation.kind in ("origin", "signature"):
                    raise all_sheets.at_relation(relation.kind).error("修改已簽章的封裝會使原有簽章失效。")
                self.preserve("", {relation.id: relation}, all_sheets, compatible=passive_part)
        self.workbook_part = workbook
        self.workbook_document = self.xml(workbook, all_sheets, dom=True)
        root = self.workbook_document.documentElement
        if root.namespaceURI != MAIN or root.localName != "workbook":
            raise all_sheets.error("活頁簿 XML 格式不受支援。")
        relations = self.relationships(workbook, all_sheets)
        for relation in relations.values():
            feature = all_sheets.at_relation(relation.kind)
            if relation.kind in WORKBOOK_RELATIONS and relation.type == OFFICE + "/" + relation.kind:
                part = self.target(workbook, relation, feature)
                if relation.kind == "calcChain":
                    self.calc_chain = part, self.xml(part, feature, dom=True)
            elif relation.kind in ("customXml", "volatileDependencies", "person", "customUI"):
                self.preserve(workbook, {relation.id: relation}, feature, compatible=passive_part)
            elif relation.kind == "externalLink" and relation.type == OFFICE + "/externalLink":
                self.preserve(workbook, {relation.id: relation}, feature,
                              compatible=lambda kind, mime: kind == "externalLink" and bool(mime))
            elif relation.type == VBA_RELATION:
                if self.source.suffix.lower() != ".xlsm":
                    raise feature.error("含巨集的來源須使用 .xlsm。")
                self.preserve(workbook, {relation.id: relation}, feature,
                              compatible=lambda kind, mime: kind in ("vbaProject", "vbaData") and bool(mime))
            else:
                raise feature.error("無法確認活頁簿層級的關聯及欄位相依性。")
        sheets_node = first(root, "sheets")
        for node in node_children(sheets_node, "sheet") if sheets_node else []:
            name = node.getAttribute("name")
            feature = Feature(name, "工作表", "整張工作表")
            relation = relations.get(node.getAttributeNS(OFFICE, "id"))
            if relation is None or relation.type != OFFICE + "/worksheet":
                raise feature.error("找不到有效的工作表關聯。")
            part = self.target(workbook, relation, feature)
            if name.casefold() in self.by_name or any(other.part == part for other in self.sheets.values()):
                raise feature.error("重複的工作表名稱或目標。")
            self.sheets[name] = Worksheet(self, name, part)
            self.by_name[name.casefold()] = name
            sheet_id = node.getAttribute("sheetId")
            if not sheet_id.isdigit() or sheet_id in self.sheet_ids:
                raise feature.error("工作表數字識別碼無效或重複。")
            self.sheet_ids[sheet_id] = name
        if not self.sheets:
            raise all_sheets.error("活頁簿沒有可輸出的工作表。")

        extensions = first(root, "extLst")
        if extensions is not None:
            known = {"calcFeatures", "workbookPr"}
            for extension in node_children(extensions):
                for item in node_children(extension):
                    if item.localName not in known:
                        raise all_sheets.error(f"無法確認活頁簿擴充「{item.localName}」的欄位相依性。")
        names = first(root, "definedNames")
        for item in node_children(names, "definedName") if names else []:
            sheet_index = item.getAttribute("localSheetId")
            if sheet_index and (not sheet_index.isdigit() or int(sheet_index) >= len(self.sheets)):
                raise all_sheets.error("定義名稱的工作表範圍無效。")
            scope = list(self.sheets)[int(sheet_index)] if sheet_index else ""
            feature = Feature(scope or "全部", f"定義名稱「{item.getAttribute('name')}」", xml_text(item))
            self.register_formula(workbook, item, scope, feature)
        for sheet in self.sheets.values():
            sheet.inspect()
        for part in sorted(self.members - self.allowed):
            if not self.relationships(part, all_sheets) and passive_part("", self.media_type(part)):
                continue
            raise all_sheets.error(f"無法判定元件「{posixpath.basename(part)}」的欄位相依性。")

    def register_formula(self, part, node, sheet, feature, *, attribute=None, areas=()):
        self.formulas.append((part, node, sheet, feature, attribute, areas))

    def translate_formula(self, formula, sheet, feature, plans, areas=()):
        if not formula:
            return formula
        try:
            tokens = Tokenizer("=" + formula.removeprefix("=")).items
            changed = False
            for token in tokens:
                if token.type == "FUNC" and token.subtype == "OPEN":
                    function = token.value[:-1].rsplit(".", 1)[-1].upper()
                    if function in ("INDIRECT", "OFFSET"):
                        raise ValueError("無法靜態確認動態參照")
                if token.type == "OPERAND" and token.subtype == "RANGE":
                    rewritten = self.translate_operand(token.value, sheet, plans, areas)
                    changed |= rewritten != token.value
                    token.value = rewritten
            if changed:
                return ("=" if formula.startswith("=") else "") + "".join(token.value for token in tokens)
            return formula
        except (ValueError, IndexError, TokenizerError) as exc:
            raise feature.error(f"無法安全更新參照：{exc}。") from None

    def translate_operand(self, value, sheet, plans, areas):
        if STRUCTURED_REF.fullmatch(value):
            return value
        implicit = "@" if value.startswith("@") else ""
        value = value.removeprefix("@")
        qualifier, bang, ref = value.rpartition("!")
        if bang:
            if "!" in qualifier:
                raise ValueError("範圍兩端重複指定工作表")
            name = qualifier.strip("'").replace("''", "'")
            if name.startswith("["):
                return implicit + value
            sheet = self.by_name.get(name.casefold())
            if sheet is None:
                raise ValueError("工作表參照不明或跨越多張工作表")
        if STRUCTURED_REF.fullmatch(ref) or ROW_RANGE.fullmatch(ref):
            return implicit + value
        parts = ref.split(":")
        matches = [CELL_REF.fullmatch(part) for part in parts]
        if len(parts) > 2 or not all(matches) or (len(parts) == 1 and not matches[0][3]):
            if DEFINED_IDENTIFIER.fullmatch(ref):
                return implicit + value
            raise ValueError("無法辨識 A1 參照")
        try:
            bounds(ref)
        except ValueError:
            if DEFINED_IDENTIFIER.fullmatch(ref):
                return implicit + value
            raise
        if not sheet:
            raise ValueError("未限定工作表的定義名稱參照")
        plan = plans[sheet]
        rewritten = []
        for match in matches:
            absolute, letters, row = match.groups()
            column = column_index_from_string(letters)
            if areas and not absolute:
                check_relative_reference(column, plan, areas)
            new_column = plan.shift(column)
            if new_column > MAX_COLUMN:
                raise ValueError("參照超出 Excel 欄位上限")
            rewritten.append(f"{absolute}{get_column_letter(new_column)}{row or ''}")
        return implicit + qualifier + bang + ":".join(rewritten)

    def plans(self, jobs):
        per_sheet = defaultdict(list)
        for job in jobs:
            scan, _, _ = job
            if scan.sheet_name not in self.sheets:
                raise ValueError(f"找不到工作表「{scan.sheet_name}」")
            per_sheet[scan.sheet_name].append(job)
        return {name: sheet.plan(per_sheet[name]) for name, sheet in self.sheets.items()}

    def rewrite(self, plans, validate_text):
        changes = {}
        documents = {}
        for part, node, sheet, feature, attribute, areas in self.formulas:
            original = node.getAttribute(attribute) if attribute else xml_text(node)
            context = (plans[sheet], areas) if areas else ()
            if attribute == "Target" and original.startswith("#"):
                value = "#" + self.translate_formula(original[1:], sheet, feature, plans)
            else:
                value = self.translate_formula(original, sheet, feature, plans, context)
            if value != original:
                if attribute:
                    node.setAttribute(attribute, value)
                else:
                    set_xml_text(node, value)
                documents[part] = node.ownerDocument
        for part, document in self.related_documents.items():
            documents[part] = document
        if self.has_cell_formulas:
            root = self.workbook_document.documentElement
            calc = first(root, "calcPr")
            if calc is None:
                calc = make_element(root, "calcPr")
                following = {"oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
                             "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"}
                root.insertBefore(calc, next((node for node in node_children(root)
                                              if node.localName in following), None))
            if calc.getAttribute("fullCalcOnLoad") != "1":
                calc.setAttribute("fullCalcOnLoad", "1")
                documents[self.workbook_part] = self.workbook_document
        for part, document in documents.items():
            changes[part] = serialize(document)
        if self.calc_chain is not None:
            part, document = self.calc_chain
            chain = document.documentElement
            feature = Feature("全部", "計算鏈", "公式儲存格")
            if chain.namespaceURI != MAIN or chain.localName != "calcChain":
                raise feature.error("計算鏈 XML 結構無效。")
            changed = False
            sheet = next(iter(self.sheet_ids))
            for item in node_children(chain, "c"):
                sheet = item.getAttribute("i") or sheet
                if sheet not in self.sheet_ids:
                    raise feature.error("計算鏈引用不存在的工作表。")
                ref = item.getAttribute("r")
                new = shift_range(ref, plans[self.sheet_ids[sheet]], feature)
                if new != ref:
                    item.setAttribute("r", new)
                    changed = True
            if changed:
                changes[part] = serialize(document)
        for name, plan in plans.items():
            if plan.jobs:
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
        self.tables = {}
        self.drawings = {}
        self.base_right = 0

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
        self._inspect_cell_formulas()
        self._inspect_relations()
        for element in node_children(self.root):
            name = element.localName
            if name in UNSUPPORTED_SHEET or element.namespaceURI != MAIN or name not in SAFE_SHEET:
                region = element.getAttribute("sqref") or element.getAttribute("ref") or "整張工作表"
                feature = Feature(self.name, UNSUPPORTED_SHEET.get(name, name), region)
                raise feature.error("無法確認此元件的欄位相依性。")
            if name == "mergeCells":
                for merge in node_children(element, "mergeCell"):
                    ref = merge.getAttribute("ref")
                    self.reserve(ref, Feature(self.name, "合併儲存格", ref))
            elif name in ("conditionalFormatting", "dataValidations"):
                nodes = [element] if name == "conditionalFormatting" else node_children(element, "dataValidation")
                for node in nodes:
                    refs = node.getAttribute("sqref")
                    feature = Feature(self.name, "條件式格式" if name == "conditionalFormatting" else "資料驗證", refs)
                    try:
                        areas = tuple(bounds(ref) for ref in refs.split())
                    except ValueError:
                        raise feature.error("套用範圍無效。") from None
                    if not areas:
                        raise feature.error("缺少套用範圍。")
                    for tag in ("formula", "formula1", "formula2"):
                        for formula in node.getElementsByTagNameNS(MAIN, tag):
                            self.package.register_formula(self.part, formula, self.name, feature, areas=areas)
                    for threshold in node.getElementsByTagNameNS(MAIN, "cfvo"):
                        if threshold.getAttribute("type") == "formula":
                            self.package.register_formula(self.part, threshold, self.name, feature,
                                                          attribute="val", areas=areas)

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

    def _inspect_cell_formulas(self):
        shared, formulas = {}, []
        for row, (_, cells) in self.rows.items():
            self.base_right = max(self.base_right, max(cells, default=0))
            for column, cell in cells.items():
                formula = first(cell, "f")
                if formula is None:
                    continue
                self.package.has_cell_formulas = True
                ref = coordinate(column, row)
                feature = Feature(self.name, "公式", formula.getAttribute("ref") or ref)
                kind = formula.getAttribute("t")
                if kind not in ("", "normal", "shared"):
                    raise feature.error("陣列、資料表或溢位公式的範圍無法安全改寫。")
                if kind == "shared":
                    index = formula.getAttribute("si")
                    text = xml_text(formula)
                    if not index.isdigit():
                        raise feature.error("共用公式缺少有效的識別碼。")
                    if text:
                        if index in shared or not formula.getAttribute("ref"):
                            raise feature.error("共用公式範圍或主公式無效。")
                        try:
                            area = bounds(formula.getAttribute("ref"))
                        except ValueError:
                            raise feature.error("共用公式範圍無效。") from None
                        shared[index] = (ref, text, area)
                    formulas.append((formula, ref, feature))
                else:
                    self.package.register_formula(self.part, formula, self.name, feature)
        for formula, ref, feature in formulas:
            index = formula.getAttribute("si")
            if index not in shared:
                raise feature.error("找不到共用公式的主公式。")
            origin, text, area = shared[index]
            column, row, _, _ = bounds(ref)
            if not (area[0] <= column <= area[2] and area[1] <= row <= area[3]):
                raise feature.error("共用公式的儲存格超出主公式範圍。")
            try:
                expression = Translator("=" + text, origin=origin).translate_formula(ref)[1:]
            except (ValueError, TokenizerError, TranslatorError):
                raise feature.error("無法展開共用公式。") from None
            set_xml_text(formula, expression)
            for attr in ("t", "si", "ref"):
                if formula.hasAttribute(attr):
                    formula.removeAttribute(attr)
            self.package.register_formula(self.part, formula, self.name, feature)
            self.package.related_documents[self.part] = self.document

    def _inspect_relations(self):
        package = self.package
        relations = package.relationships(self.part, self.feature)
        expected = {"hyperlink": "hyperlink", "drawing": "drawing",
                    "legacyDrawing": "vmlDrawing", "tablePart": "table",
                    "pageSetup": "printerSettings", "legacyDrawingHF": "vmlDrawing"}
        header_drawings = set()
        required = {"drawing", "legacyDrawing", "tablePart", "legacyDrawingHF"}
        for element in self.root.getElementsByTagNameNS(MAIN, "*"):
            rel_id = element.getAttributeNS(OFFICE, "id")
            invalid_id = rel_id and (rel_id not in relations or expected.get(element.localName) != relations[rel_id].kind)
            if invalid_id or (not rel_id and element.localName in required):
                region = element.getAttribute("ref") or "整張工作表"
                relation = expected.get(element.localName, element.localName)
                raise Feature(self.name, RELATION_LABELS.get(relation, relation), region).error(
                    "工作表引用的關聯識別碼不存在或類型不符。")
            if rel_id and element.localName == "legacyDrawingHF":
                header_drawings.add(rel_id)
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
                    feature = Feature(self.name, "超連結", link.getAttribute("ref"))
                    if relation.target.startswith("#"):
                        document = package._relation_document(self.part, feature)
                        for node in node_children(document.documentElement, "Relationship", PACKAGE):
                            if node.getAttribute("Id") == relation.id:
                                package.register_formula(relationship_path(self.part), node, self.name, feature,
                                                         attribute="Target")
                    else:
                        package.check_external(relation.target, Feature(self.name, "相對路徑超連結", feature.region))
                continue
            part = package.target(self.part, relation, feature)
            if relation.kind == "printerSettings":
                if package.media_type(part) != PRINTER_TYPE or not package.archive.getinfo(part).file_size:
                    raise feature.error("印表機設定缺少有效的二進位內容類型或內容。")
                if package.relationships(part, feature):
                    raise feature.error("印表機設定含未定義的附屬關聯。")
            elif relation.kind == "table":
                self._inspect_table(part, feature)
            elif relation.kind == "drawing":
                self._inspect_drawing(part, feature)
            elif relation.kind == "comments":
                self._inspect_comments(part, feature)
            elif relation.kind == "vmlDrawing":
                if relation.id in header_drawings:
                    root = package.xml(part, feature)
                    if root.find(f".//{{{EXCEL_VML}}}ClientData") is not None:
                        raise feature.error("頁首頁尾繪圖含儲存格錨點。")
                    package.preserve(part, package.relationships(part, feature), feature, compatible=passive_part)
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
                    package.register_formula(self.part, link, self.name, feature, attribute="location")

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
        document = self.package.xml(part, feature, dom=True)
        root = document.documentElement
        ref = root.getAttribute("ref")
        if root.namespaceURI != MAIN or root.localName != "table" or not ref:
            raise feature.error("Excel 表格 XML 結構無效。")
        feature = Feature(self.name, f"表格「{root.getAttribute('displayName')}」", ref)
        self.reserve(ref, feature)
        table_columns = first(root, "tableColumns")
        columns = node_children(table_columns, "tableColumn") if table_columns else []
        start, _, end, _ = bounds(ref)
        ids = [column.getAttribute("id") for column in columns]
        names = [column.getAttribute("name").casefold() for column in columns]
        if (len(columns) != end - start + 1 or len(set(ids)) != len(ids)
                or len(set(names)) != len(names) or not all(names)
                or not all(item.isdigit() and 0 < int(item) <= 4294967295 for item in ids)):
            raise feature.error("表格欄數或欄位識別碼不一致。")
        if self.package.relationships(part, feature) or first(root, "extLst") is not None:
            raise feature.error("無法確認表格的額外元件或擴充相依性。")
        self.tables[part] = document, feature, table_columns, columns
        for tag in ("calculatedColumnFormula", "totalsRowFormula"):
            for formula in root.getElementsByTagNameNS(MAIN, tag):
                self.package.register_formula(part, formula, self.name, feature)

    def _inspect_drawing(self, part, feature):
        package = self.package
        document = package.xml(part, feature, dom=True)
        root = document.documentElement
        relations = package.relationships(part, feature)
        if root.namespaceURI != DRAWING or root.localName != "wsDr":
            raise feature.error("繪圖 XML 結構無效。")
        anchors = []
        for anchor in node_children(root):
            a = first(anchor, "from", DRAWING)
            b = first(anchor, "to", DRAWING)
            kind = anchor.localName
            if anchor.namespaceURI != DRAWING or kind not in ("oneCellAnchor", "twoCellAnchor", "absoluteAnchor"):
                raise feature.error("無法確認繪圖錨點。")
            if kind != "absoluteAnchor" and (a is None or (kind == "twoCellAnchor") != (b is not None)):
                raise feature.error("繪圖錨點缺少必要座標。")
            markers = []
            for marker in (a, b):
                if marker is None:
                    continue
                try:
                    col = first(marker, "col", DRAWING)
                    row = first(marker, "row", DRAWING)
                    region = coordinate(int(xml_text(col)) + 1, int(xml_text(row)) + 1)
                    bounds(region)
                    markers.append((col, region))
                except (ValueError, AttributeError):
                    raise feature.error("繪圖錨點的欄列座標無效。") from None
            region = ":".join(ref for _, ref in markers) or "固定頁面位置"
            edit_mode = anchor.getAttribute("editAs") or "twoCell"
            for _, ref in markers:
                self.reserve(ref, Feature(self.name, "圖片或圖表", region))
            anchors.append((markers, edit_mode, Feature(self.name, "圖片或圖表", region)))
        self.drawings[part] = document, anchors
        for relation in relations.values():
            item = feature.at_relation(relation.kind)
            if relation.kind == "hyperlink" and relation.mode == "External":
                package.check_external(relation.target, item)
                continue
            target = package.target(part, relation, item)
            if relation.type == OFFICE + "/image" and package.media_type(target).startswith("image/"):
                continue
            if relation.type != OFFICE + "/chart":
                raise item.error("無法確認繪圖附屬元件的欄位相依性。")
            chart = package.xml(target, item, dom=True)
            plot = chart.documentElement
            if plot.namespaceURI != CHART or plot.localName != "chartSpace":
                raise item.error("圖表 XML 結構無效。")
            package.preserve(target, package.relationships(target, item), item, compatible=passive_part)
            for formula in plot.getElementsByTagNameNS(CHART, "f"):
                package.register_formula(target, formula, self.name, item)
        for element in root.getElementsByTagName("*"):
            for attr in ("id", "embed", "link"):
                rel_id = element.getAttributeNS(OFFICE, attr)
                if rel_id and rel_id not in relations:
                    raise feature.error("繪圖物件引用的關聯不存在。")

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

    def plan(self, jobs):
        if not jobs:
            return ColumnPlan([])
        plan = ColumnPlan(jobs, tuple(sorted(job[0].column + 1 for job in jobs)))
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

    def _shift_range(self, ref, plan):
        return shift_range(ref, plan, Feature(self.name, "儲存格或範圍", ref))

    def _rewrite_filter(self, node, plan, feature):
        ref = node.getAttribute("ref")
        if ref:
            left, _, right, _ = bounds(ref)
            for column in node_children(node, "filterColumn"):
                offset = column.getAttribute("colId")
                if not offset.isdigit() or int(offset) > right - left:
                    raise feature.error("篩選欄位索引超出範圍。")
                column.setAttribute("colId", str(plan.shift(left + int(offset)) - plan.shift(left)))
            node.setAttribute("ref", shift_range(ref, plan, feature))
        for tag in ("sortState", "sortCondition"):
            for child in node.getElementsByTagNameNS(MAIN, tag):
                ref = child.getAttribute("ref")
                if ref:
                    child.setAttribute("ref", shift_range(ref, plan, feature))

    def _rewrite_tables(self, plan, result_cells, validate_text):
        changes = {}
        for part, (document, feature, table_columns, columns) in self.tables.items():
            root = document.documentElement
            left, top, right, _ = bounds(feature.region)
            new_left, new_right = plan.shift(left), plan.shift(right)
            if new_left == left and new_right == right:
                continue
            original = {plan.shift(col): node for col, node in enumerate(columns, left)}
            names = {node.getAttribute("name").casefold() for node in columns}
            next_id = max(int(node.getAttribute("id")) for node in columns)
            header_count = root.getAttribute("headerRowCount") or "1"
            if header_count not in ("0", "1"):
                raise feature.error("無法確認表格標題列。")
            for job, dest in zip(plan.jobs, plan.destinations):
                if not new_left < dest <= new_right:
                    continue
                scan, header, create_header = job
                intended = result_cells.get(top, {}).get(dest)
                if header_count == "1" and intended and scan.start_row <= top:
                    raise feature.error("轉換結果落在表格標題列，無法同時保留資料和標題。")
                label = intended[1] if header_count == "1" and intended else (
                    header if create_header and header else "轉換結果"
                )
                if label.casefold() in names:
                    if header_count == "1" and intended:
                        raise feature.error(f"新增結果標題「{label}」與表格欄名重複。")
                    label = self._unique_table_label(label, names)
                names.add(label.casefold())
                validate_text(label)
                if header_count == "1":
                    result_cells[top][dest] = (scan.column, label)
                next_id += 1
                if next_id > 4294967295:
                    raise feature.error("表格欄位識別碼已達上限。")
                column = make_element(table_columns, "tableColumn")
                column.setAttribute("id", str(next_id))
                column.setAttribute("name", label)
                original[dest] = column
            if len(original) != new_right - new_left + 1:
                raise feature.error("無法對齊新增欄位與表格欄位。")
            for column in columns:
                table_columns.removeChild(column)
            before = next(iter(node_children(table_columns)), None)
            for _, column in sorted(original.items()):
                table_columns.insertBefore(column, before)
            table_columns.setAttribute("count", str(len(original)))
            root.setAttribute("ref", shift_range(feature.region, plan, feature))
            for item in node_children(root, "autoFilter"):
                self._rewrite_filter(item, plan, feature)
            for item in node_children(root, "sortState"):
                self._rewrite_filter(item, plan, feature)
            changes[part] = serialize(document)
        return changes

    @staticmethod
    def _unique_table_label(label, names):
        original, index = label, 2
        while label.casefold() in names:
            label = f"{original} {index}"
            index += 1
        return label

    def _rewrite_positions(self, plan):
        tags = {
            "mergeCell": ("ref",), "ignoredError": ("sqref",), "conditionalFormatting": ("sqref",),
            "dataValidation": ("sqref",), "sheetView": ("topLeftCell",),
            "selection": ("activeCell", "sqref"), "pane": ("topLeftCell",),
        }
        for tag, attrs in tags.items():
            for element in self.root.getElementsByTagNameNS(MAIN, tag):
                for attr in attrs:
                    refs = element.getAttribute(attr)
                    if not refs:
                        continue
                    if tag == "mergeCell":
                        start, _, end, _ = bounds(refs)
                        if plan.shift(start) - start != plan.shift(end) - end:
                            raise Feature(self.name, "合併儲存格", refs).error("插欄會穿過合併範圍。")
                    element.setAttribute(attr, " ".join(self._shift_range(ref, plan) for ref in refs.split()))
        for pane in self.root.getElementsByTagNameNS(MAIN, "pane"):
            if pane.getAttribute("state") in ("frozen", "frozenSplit") and pane.hasAttribute("xSplit"):
                count = int(float(pane.getAttribute("xSplit")))
                pane.setAttribute("xSplit", str(plan.shift(count)))
        for tag in ("autoFilter", "sortState"):
            for node in node_children(self.root, tag):
                self._rewrite_filter(node, plan, Feature(self.name, "篩選／排序", node.getAttribute("ref")))
        for tag in ("rowBreaks", "colBreaks"):
            for section in node_children(self.root, tag):
                for item in node_children(section, "brk"):
                    if tag == "rowBreaks":
                        for attr in ("min", "max"):
                            if item.hasAttribute(attr):
                                column = int(item.getAttribute(attr))
                                if column < MAX_COLUMN - 1:
                                    item.setAttribute(attr, str(plan.shift(column + 1) - 1))
                    else:
                        column = int(item.getAttribute("id"))
                        item.setAttribute("id", str(plan.shift(column)))

    def _rewrite_drawings(self, plan):
        changes = {}
        for part, (document, anchors) in self.drawings.items():
            changed = False
            for markers, mode, feature in anchors:
                shifts = [plan.shift(column) - column for _, ref in markers for column in (bounds(ref)[0],)]
                if mode == "absolute" and any(shifts):
                    raise feature.error("以兩個儲存格表示的固定繪圖在插欄後無法保持精確像素位置。")
                if mode == "oneCell" and len(set(shifts)) > 1:
                    raise feature.error("插欄穿過固定大小的繪圖，無法保持精確寬度。")
                for (node, _), delta in zip(markers, shifts):
                    if delta:
                        set_xml_text(node, int(xml_text(node)) + delta)
                        changed = True
            if changed:
                changes[part] = serialize(document)
        return changes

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

        changes = self._rewrite_tables(plan, result_cells, validate_text)
        self._rewrite_positions(plan)
        changes.update(self._rewrite_drawings(plan))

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

        if plan.insertions:
            if self.hyperlinks:
                for link in node_children(self.hyperlinks, "hyperlink"):
                    link.setAttribute("ref", self._shift_range(link.getAttribute("ref"), plan))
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
