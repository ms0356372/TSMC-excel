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
WORKBOOK_RELATIONS = {
    "worksheet", "styles", "theme", "sharedStrings", "calcChain",
}
SHEET_RELATIONS = {
    "hyperlink": "超連結", "comments": "註解", "vmlDrawing": "傳統繪圖／註解框",
    "table": "Excel 組件／表格", "drawing": "圖片或圖表", "printerSettings": "印表機設定",
}
# 這些元素有專用的位移或關聯處理。其他元素依實際內容判斷。
REWRITTEN_SHEET_ELEMENTS = {
    "dimension", "sheetViews", "cols", "sheetData", "autoFilter", "sortState",
    "mergeCells", "hyperlinks", "rowBreaks", "colBreaks", "ignoredErrors",
    "conditionalFormatting", "dataValidations", "cellWatches", "protectedRanges",
}
FEATURE_LABELS = {
    "extLst": "進階工作表擴充", "customSheetViews": "自訂工作表檢視",
    "controls": "表單控制項", "oleObjects": "嵌入物件",
    "pivotTableParts": "樞紐分析表", "scenarios": "分析藍本",
}
REFERENCE_FIELDS = {
    "r", "ref", "sqref", "cell", "cellref", "sourcecell", "targetcell", "rangeref", "selection",
    "range", "address", "celladdress", "topleftcell", "activecell", "location", "linkedcell", "fmlalink",
    "fmlarange", "sourcerange", "printarea", "refersto",
}
FORMULA_FIELDS = {"f", "formula", "formula1", "formula2", "fmlalink", "fmlarange", "calculatedcolumnformula"}
COLUMN_FIELDS = {"col", "column", "colindex", "columnindex", "startcolumn", "endcolumn", "firstcolumn", "lastcolumn"}
OPAQUE_EMBEDDING = "application/vnd.openxmlformats-officedocument.oleObject"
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
        self.sheets = {}
        self.sheet_parts = {}
        self.inspected_parts = set()
        self.relationship_cache = {}
        self.by_name = {}
        self.formulas = []
        self.related_documents = {}
        self.sheet_ids = {}
        self.calc_chain = None
        self.formulas_need_recalculation = False
        self._catalog()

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
        if part in self.relationship_cache:
            return self.relationship_cache[part]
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
        self.relationship_cache[part] = result
        return result

    def target(self, owner, relation, feature):
        if relation.mode != "Internal":
            raise feature.error("此元件要求內部關聯，但目標指向外部。")
        try:
            target = urlsplit(relation.target)
        except ValueError:
            raise feature.error("內部元件的目標格式無效。") from None
        if target.scheme or target.netloc or target.query or target.fragment:
            raise feature.error("內部元件的目標格式無法確認。")
        name = unquote(target.path)
        part = posixpath.normpath(name.lstrip("/") if name.startswith("/")
                                  else posixpath.join(posixpath.dirname(owner), name))
        if part not in self.members or part.startswith("../") or "\\" in part:
            raise feature.error("內部關聯目標不存在或路徑無效。")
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

    def _catalog(self):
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
        self.root_relations = root_relations
        self.workbook_relation = workbooks[0]
        self.workbook_part = workbook
        self.workbook_document = self.xml(workbook, all_sheets, dom=True)
        root = self.workbook_document.documentElement
        if root.namespaceURI != MAIN or root.localName != "workbook":
            raise all_sheets.error("活頁簿 XML 格式不受支援。")
        relations = self.relationships(workbook, all_sheets)
        self.workbook_relations = relations
        sheets_node = first(root, "sheets")
        for node in node_children(sheets_node, "sheet") if sheets_node else []:
            name = node.getAttribute("name")
            feature = Feature(name, "工作表", "整張工作表")
            relation = relations.get(node.getAttributeNS(OFFICE, "id"))
            if relation is None or relation.type not in (OFFICE + "/worksheet", OFFICE + "/chartsheet"):
                raise feature.error("找不到有效的工作表或圖表工作表關聯。")
            part = self.target(workbook, relation, feature)
            if not name or name.casefold() in self.by_name or any(
                other == part for other, _ in self.sheet_parts.values()
            ):
                raise feature.error("工作表名稱或目標無效或重複。")
            self.sheet_parts[name] = part, relation.kind
            self.by_name[name.casefold()] = name
            sheet_id = node.getAttribute("sheetId")
            if not sheet_id.isdigit() or sheet_id in self.sheet_ids:
                raise feature.error("工作表數字識別碼無效或重複。")
            self.sheet_ids[sheet_id] = name
        if not self.sheet_parts:
            raise all_sheets.error("活頁簿沒有可輸出的工作表。")

    def _sheet(self, name):
        if name not in self.sheets:
            self.sheets[name] = Worksheet(self, name, self.sheet_parts[name][0])
        return self.sheets[name]

    def inspect(self, plans):
        root = self.workbook_document.documentElement
        all_sheets = Feature("全部", "活頁簿結構", "整份活頁簿")
        for relation in self.root_relations.values():
            if relation != self.workbook_relation:
                feature = all_sheets.at_relation(relation.kind)
                if relation.kind in ("origin", "signature"):
                    raise feature.error("修改已簽章的封裝會使原有簽章失效。")
                self.inspect_relation("", relation, "", feature, plans)

        for relation in self.workbook_relations.values():
            feature = all_sheets.at_relation(relation.kind)
            if relation.kind in WORKBOOK_RELATIONS and relation.type == OFFICE + "/" + relation.kind:
                part = self.target(self.workbook_part, relation, feature)
                if relation.kind == "calcChain":
                    self.calc_chain = part, self.xml(part, feature, dom=True)
            elif relation.kind == "chartsheet" and relation.type == OFFICE + "/chartsheet":
                continue
            elif relation.kind == "externalLink" and relation.type == OFFICE + "/externalLink":
                self.preserve(self.workbook_part, {relation.id: relation}, feature,
                              compatible=lambda kind, mime: kind == "externalLink" and bool(mime))
            elif relation.type == VBA_RELATION:
                if self.source.suffix.lower() != ".xlsm":
                    raise feature.error("含巨集的來源須使用 .xlsm。")
                self.preserve(self.workbook_part, {relation.id: relation}, feature,
                              compatible=lambda kind, mime: kind in ("vbaProject", "vbaData") and bool(mime))
            else:
                self.inspect_relation(self.workbook_part, relation, "", feature, plans)

        for extensions in node_children(root, "extLst"):
            self.inspect_references(extensions, "", all_sheets, plans)
        names = first(root, "definedNames")
        for item in node_children(names, "definedName") if names else []:
            sheet_index = item.getAttribute("localSheetId")
            if sheet_index and (not sheet_index.isdigit() or int(sheet_index) >= len(self.sheet_parts)):
                raise all_sheets.error("定義名稱的工作表範圍無效。")
            scope = list(self.sheet_parts)[int(sheet_index)] if sheet_index else ""
            feature = Feature(scope or "全部", f"定義名稱「{item.getAttribute('name')}」", xml_text(item))
            self.register_formula(self.workbook_part, item, scope, feature)
        for name, (part, kind) in self.sheet_parts.items():
            if kind == "worksheet":
                self._sheet(name).inspect(plans)
            else:
                feature = Feature(name, "圖表工作表", "整張工作表")
                self.inspect_part(part, "chartsheet", name, feature, plans)
        self.validate_package_links()

    def validate_package_links(self):
        """檢查封裝關聯的結構，不以未使用的元件名稱作為拒絕條件。"""
        for part in sorted(self.members):
            parent, filename = posixpath.split(part)
            if not filename.endswith(".rels") or posixpath.basename(parent) != "_rels":
                continue
            root = part == "_rels/.rels"
            owner = "" if root else posixpath.join(posixpath.dirname(parent), filename[:-5])
            feature = Feature("全部", "封裝關聯", owner or "整份活頁簿")
            if not root and owner not in self.members:
                raise feature.error("找不到關聯所屬的元件。")
            for rel in self.relationships(owner, feature, root=root).values():
                if rel.mode == "Internal":
                    self.target(owner, rel, feature.at_relation(rel.kind))

    def inspect_relation(self, owner, relation, scope, feature, plans):
        if relation.mode == "External":
            self.check_external(relation.target, feature)
            return
        target = self.target(owner, relation, feature)
        self.inspect_part(target, relation.kind, scope, feature, plans)

    def inspect_part(self, part, kind, scope, feature, plans):
        key = part, scope
        if key in self.inspected_parts:
            return
        self.inspected_parts.add(key)
        mime = self.media_type(part)
        relations = self.relationships(part, feature)
        if not passive_part(kind, mime):
            if mime.endswith(("xml", "vml")) or part.endswith((".xml", ".vml")):
                document = self.xml(part, feature, dom=True)
                root = document.documentElement
                if kind == "chart" and (root.namespaceURI, root.localName) != (CHART, "chartSpace"):
                    raise feature.error("圖表 XML 結構無效。")
                if root.namespaceURI == CHART and root.localName == "chartSpace":
                    for formula in root.getElementsByTagNameNS(CHART, "f"):
                        self.register_formula(part, formula, scope, feature)
                    self.inspect_references(root, scope, feature, plans, skip={(CHART, "f")})
                else:
                    self.inspect_references(root, scope, feature, plans)
                    for element in (root, *root.getElementsByTagName("*")):
                        for attr in ("id", "embed", "link"):
                            rel_id = element.getAttributeNS(OFFICE, attr)
                            if rel_id and rel_id not in relations:
                                raise feature.error("元件引用的關聯識別碼不存在。")
            elif not (scope and not plans[scope].insertions and kind == "oleObject" and mime == OPAQUE_EMBEDDING):
                raise feature.error("無法確認此二進位元件是否包含指向本次插欄的參照。")
        for relation in relations.values():
            self.inspect_relation(part, relation, scope, feature.at_relation(relation.kind), plans)

    def inspect_references(self, root, scope, feature, plans, *, skip=()):
        """對沒有專用位移處理的 XML，檢查其結構所指定的範圍、公式與欄號。"""
        skip = set(skip)
        pending = [(root, scope)]
        label = FEATURE_LABELS.get(root.localName, feature.kind)
        while pending:
            node, inherited_scope = pending.pop()
            if (node.namespaceURI, node.localName) in skip:
                continue
            context = node.getAttribute("sheet") or node.getAttribute("sheetName")
            local = self.by_name.get(context.casefold(), "") if context else inherited_scope
            pending.extend((child, local) for child in reversed(node_children(node)))
            fields = [(attr.localName.lower(), attr.value) for attr in node.attributes.values()
                      if attr.namespaceURI not in (OFFICE, "http://www.w3.org/2000/xmlns/")]
            fields.append((node.localName.lower(), xml_text(node)))
            for key, value in fields:
                value = value.strip()
                if not value:
                    continue
                detail = Feature(feature.sheet, label, value if len(value) < 120 else feature.region)
                if key in FORMULA_FIELDS:
                    if self.translate_formula(value, local, detail, plans) != value:
                        raise detail.error("此元件的公式會受插欄影響，目前沒有可安全更新的處理方式。")
                elif key in REFERENCE_FIELDS:
                    self._inspect_opaque_range(value, local, detail, plans)
                elif key in COLUMN_FIELDS and value.isdigit():
                    candidates = (plans[local],) if local else plans.values()
                    column = int(value)
                    if any(plan.shift(column + 1) != column + 1 for plan in candidates):
                        raise detail.error("此元件的欄號會受插欄影響，但無法確認其索引格式。")

    def _inspect_opaque_range(self, value, scope, feature, plans):
        try:
            ranges = [bounds(ref) for ref in value.split() if not ROW_RANGE.fullmatch(ref)]
        except ValueError:
            if "!" in value and self.translate_formula(value, scope, feature, plans) != value:
                raise feature.error("此元件含受插欄影響且無法安全更新的跨表參照。")
            return
        candidates = (plans[scope],) if scope else plans.values()
        for left, _, right, _ in ranges:
            if any(plan.shift(left) != left or plan.shift(right) != right for plan in candidates):
                raise feature.error("此元件的範圍會受插欄影響，目前沒有可安全更新的處理方式。")

    def register_formula(self, part, node, sheet, feature, *, attribute=None, areas=()):
        self.formulas.append((part, node, sheet, feature, attribute, areas))

    def translate_formula(self, formula, sheet, feature, plans, areas=()):
        if not formula:
            return formula
        local_unchanged = bool(sheet and not plans[sheet].insertions)
        try:
            tokens = Tokenizer("=" + formula.removeprefix("=")).items
        except TokenizerError as exc:
            # 例如其他工作表的本地溢位參照 A1#。沒有表名或間接取位時不需翻譯。
            probe = re.sub(r"(\$?[A-Z]{1,3}\$?[1-9][0-9]*)#", r"\1", formula, flags=re.IGNORECASE)
            if (probe != formula and local_unchanged and "!" not in formula
                    and not re.search(r"\b(?:INDIRECT|OFFSET|EVALUATE)\s*\(", formula, re.IGNORECASE)):
                try:
                    Tokenizer("=" + probe.removeprefix("="))
                except TokenizerError:
                    pass
                else:
                    return formula
            raise feature.error(f"無法安全更新參照：{exc}。") from None
        try:
            changed = False
            for index, token in enumerate(tokens):
                if token.type == "FUNC" and token.subtype == "OPEN":
                    function = token.value[:-1].rsplit(".", 1)[-1].upper()
                    if function in ("INDIRECT", "OFFSET", "EVALUATE") and not (
                        local_unchanged and self._local_dynamic_base(function, tokens, index)
                    ):
                        raise ValueError("無法靜態確認動態參照")
                if token.type == "OPERAND" and token.subtype == "RANGE":
                    rewritten = self.translate_operand(token.value, sheet, plans, areas)
                    changed |= rewritten != token.value
                    token.value = rewritten
            if changed:
                return ("=" if formula.startswith("=") else "") + "".join(token.value for token in tokens)
            return formula
        except (ValueError, IndexError) as exc:
            raise feature.error(f"無法安全更新參照：{exc}。") from None

    @staticmethod
    def _local_dynamic_base(function, tokens, index):
        arguments = (item for item in tokens[index + 1:] if item.type != "WHITE-SPACE")
        argument = next(arguments, None)
        after = next(arguments, None)
        if argument is None or argument.type != "OPERAND" or after is None:
            return False
        subtype = "TEXT" if function == "INDIRECT" else "RANGE"
        if function == "EVALUATE" or argument.subtype != subtype:
            return False
        # 只接受單一可確認的本地地址；動態串接或名稱仍需證明來源。
        if after.value not in (",", ")"):
            return False
        ref = argument.value[1:-1] if subtype == "TEXT" else argument.value
        if not all(CELL_REF.fullmatch(part) for part in ref.split(":")):
            return False
        try:
            bounds(ref)
        except ValueError:
            return False
        return not (function == "INDIRECT" and after.value == ",")

    def translate_operand(self, value, sheet, plans, areas):
        if STRUCTURED_REF.fullmatch(value):
            return value
        implicit = "@" if value.startswith("@") else ""
        value = value.removeprefix("@")
        qualifier, bang, ref = value.rpartition("!")
        if bang:
            name = qualifier.strip("'").replace("''", "'")
            if name.startswith("["):
                return implicit + value
            sheet = self.by_name.get(name.casefold())
            if sheet is None:
                ends = name.split(":")
                order = list(self.sheet_parts)
                if len(ends) == 2 and all(end.casefold() in self.by_name for end in ends):
                    begin, end = sorted(order.index(self.by_name[title.casefold()]) for title in ends)
                    if not any(plans[title].insertions for title in order[begin:end + 1]):
                        return implicit + value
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
        changed = False
        for match in matches:
            absolute, letters, row = match.groups()
            column = column_index_from_string(letters)
            if areas and not absolute:
                check_relative_reference(column, plan, areas)
            new_column = plan.shift(column)
            if new_column > MAX_COLUMN:
                raise ValueError("參照超出 Excel 欄位上限")
            changed |= new_column != column
            new_letters = get_column_letter(new_column) if new_column != column else letters
            rewritten.append(f"{absolute}{new_letters}{row or ''}")
        return implicit + qualifier + bang + ":".join(rewritten) if changed else implicit + value

    def plans(self, jobs):
        per_sheet = defaultdict(list)
        for job in jobs:
            scan, _, _ = job
            if self.sheet_parts.get(scan.sheet_name, (None, None))[1] != "worksheet":
                raise ValueError(f"找不到可插欄的工作表「{scan.sheet_name}」")
            per_sheet[scan.sheet_name].append(job)
        return {name: self._sheet(name).plan(per_sheet[name]) if name in per_sheet else ColumnPlan([])
                for name in self.sheet_parts}

    def rewrite(self, plans, validate_text):
        self.inspect(plans)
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
        if self.formulas_need_recalculation or documents:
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

    def inspect_layout(self):
        self.base_right = max((max(cells, default=0) for _, cells in self.rows.values()), default=0)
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

    def inspect(self, plans):
        plan = plans[self.name]
        moving = bool(plan.insertions)
        self._inspect_cell_formulas(plans)
        self._inspect_relations(plans)
        for element in node_children(self.root):
            name = element.localName
            if element.namespaceURI == MAIN and name == "mergeCells" and moving:
                for merge in node_children(element, "mergeCell"):
                    ref = merge.getAttribute("ref")
                    self.reserve(ref, Feature(self.name, "合併儲存格", ref))
            elif element.namespaceURI == MAIN and name in ("conditionalFormatting", "dataValidations"):
                self._inspect_rules(element)
            elif element.namespaceURI != MAIN or name not in REWRITTEN_SHEET_ELEMENTS:
                feature = self.feature.at_relation(FEATURE_LABELS.get(name, name))
                self.package.inspect_references(element, self.name, feature, plans)
            # 新格式可在既有工作表區塊內帶擴充資訊。只檢查重寫器不會處理的部分。
            if element.namespaceURI == MAIN and name in REWRITTEN_SHEET_ELEMENTS:
                for extension in element.getElementsByTagNameNS(MAIN, "extLst"):
                    self.package.inspect_references(extension, self.name,
                                                    self.feature.at_relation("進階工作表擴充"), plans)

        if moving and plan.shift(self.base_right) > MAX_COLUMN:
            raise Feature(self.name, "欄位容量", f"A:{get_column_letter(self.base_right)}").error(
                "插入後超出 Excel 欄位上限。")

    def _inspect_rules(self, element):
        conditional = element.localName == "conditionalFormatting"
        nodes = [element] if conditional else node_children(element, "dataValidation")
        for node in nodes:
            refs = node.getAttribute("sqref")
            feature = Feature(self.name, "條件式格式" if conditional else "資料驗證", refs)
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

    def _inspect_cell_formulas(self, plans):
        plan = plans[self.name]
        shared, groups = {}, defaultdict(list)
        for row, (_, cells) in self.rows.items():
            for column, cell in cells.items():
                formula = first(cell, "f")
                if formula is None:
                    continue
                ref = coordinate(column, row)
                region = formula.getAttribute("ref") or ref
                feature = Feature(self.name, "公式", region)
                kind = formula.getAttribute("t")
                if kind == "shared":
                    index = formula.getAttribute("si")
                    text = xml_text(formula)
                    if not index.isdigit():
                        raise feature.error("共用公式缺少有效的識別碼。")
                    if text:
                        if index in shared or not formula.getAttribute("ref"):
                            raise feature.error("共用公式範圍或主公式無效。")
                        try:
                            area = bounds(region)
                        except ValueError:
                            raise feature.error("共用公式範圍無效。") from None
                        shared[index] = (ref, text, area)
                    groups[index].append((formula, ref, feature))
                elif kind in ("", "normal"):
                    self.package.register_formula(self.part, formula, self.name, feature)
                    if plan.shift(column) != column:
                        self.package.formulas_need_recalculation = True
                else:
                    attributes = ("ref", "r1", "r2")
                    moving_range = any(
                        shift_range(formula.getAttribute(attr), plan, feature) != formula.getAttribute(attr)
                        for attr in attributes if formula.hasAttribute(attr)
                    )
                    original = xml_text(formula)
                    if (plan.shift(column) != column or moving_range
                            or self.package.translate_formula(original, self.name, feature, plans) != original):
                        raise feature.error("陣列、資料表或溢位公式的範圍會受插欄影響，無法安全改寫。")

        for index, group in groups.items():
            if index not in shared:
                raise group[0][2].error("找不到共用公式的主公式。")
            origin, text, area = shared[index]
            expanded = []
            for formula, ref, feature in group:
                column, row, _, _ = bounds(ref)
                if not (area[0] <= column <= area[2] and area[1] <= row <= area[3]):
                    raise feature.error("共用公式的儲存格超出主公式範圍。")
                try:
                    expression = Translator("=" + text, origin=origin).translate_formula(ref)[1:]
                except (ValueError, TokenizerError, TranslatorError):
                    raise feature.error("無法展開共用公式。") from None
                updated = self.package.translate_formula(expression, self.name, feature, plans)
                expanded.append((formula, updated, updated != expression or plan.shift(column) != column))
            if not any(changed for _, _, changed in expanded):
                continue
            for formula, updated, _ in expanded:
                set_xml_text(formula, updated)
                for attr in ("t", "si", "ref"):
                    if formula.hasAttribute(attr):
                        formula.removeAttribute(attr)
            self.package.related_documents[self.part] = self.document

    def _inspect_relations(self, plans):
        package = self.package
        moving = bool(plans[self.name].insertions)
        relations = package.relationships(self.part, self.feature)
        expected = {"hyperlink": "hyperlink", "drawing": "drawing",
                    "legacyDrawing": "vmlDrawing", "tablePart": "table",
                    "pageSetup": "printerSettings", "legacyDrawingHF": "vmlDrawing"}
        header_drawings = set()
        required = {"drawing", "legacyDrawing", "tablePart", "legacyDrawingHF"}
        for element in self.root.getElementsByTagName("*"):
            rel_id = element.getAttributeNS(OFFICE, "id")
            built_in = element.namespaceURI == MAIN
            kind = expected.get(element.localName) if built_in else None
            invalid_id = rel_id and (rel_id not in relations or (kind and kind != relations[rel_id].kind))
            extra_ids = (element.getAttributeNS(OFFICE, attr) for attr in ("embed", "link"))
            if (invalid_id or (built_in and not rel_id and element.localName in required)
                    or any(value and value not in relations for value in extra_ids)):
                region = element.getAttribute("ref") or "整張工作表"
                relation = expected.get(element.localName, element.localName)
                raise Feature(self.name, RELATION_LABELS.get(relation, relation), region).error(
                    "工作表引用的關聯識別碼不存在或類型不符。")
            if rel_id and kind == "vmlDrawing" and element.localName == "legacyDrawingHF":
                header_drawings.add(rel_id)
        for relation in relations.values():
            feature = self.feature.at_relation(relation.kind)
            if relation.kind not in SHEET_RELATIONS:
                package.inspect_relation(self.part, relation, self.name, feature, plans)
                continue
            if relation.type != OFFICE + "/" + relation.kind:
                raise feature.error("工作表的內建關聯類型不符。")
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
                self._inspect_table(part, feature, plans)
            elif relation.kind == "drawing":
                self._inspect_drawing(part, feature, plans)
            elif relation.kind == "comments":
                self._inspect_comments(part, feature, moving)
            elif relation.kind == "vmlDrawing":
                if relation.id in header_drawings:
                    root = package.xml(part, feature)
                    if root.find(f".//{{{EXCEL_VML}}}ClientData") is not None:
                        raise feature.error("頁首頁尾繪圖含儲存格錨點。")
                    package.preserve(part, package.relationships(part, feature), feature, compatible=passive_part)
                else:
                    self._inspect_vml(part, feature, plans)

        if self.hyperlinks:
            for link in node_children(self.hyperlinks, "hyperlink"):
                ref = link.getAttribute("ref")
                feature = Feature(self.name, "超連結", ref)
                if moving:
                    self.reserve(ref, feature)
                    start, _, end, _ = bounds(ref)
                    plan = plans[self.name]
                    if plan.shift(start) - start != plan.shift(end) - end:
                        raise feature.error("插欄會拆開跨欄的超連結範圍。")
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

    def _inspect_table(self, part, feature, plans):
        document = self.package.xml(part, feature, dom=True)
        root = document.documentElement
        ref = root.getAttribute("ref")
        if root.namespaceURI != MAIN or root.localName != "table" or not ref:
            raise feature.error("Excel 表格 XML 結構無效。")
        feature = Feature(self.name, f"表格「{root.getAttribute('displayName')}」", ref)
        for tag in ("calculatedColumnFormula", "totalsRowFormula"):
            for formula in root.getElementsByTagNameNS(MAIN, tag):
                self.package.register_formula(part, formula, self.name, feature)
        for extension in node_children(root, "extLst"):
            self.package.inspect_references(extension, self.name, feature, plans)
        for relation in self.package.relationships(part, feature).values():
            self.package.inspect_relation(part, relation, self.name, feature, plans)
        if not plans[self.name].insertions:
            return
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
        self.tables[part] = document, feature, table_columns, columns

    def _inspect_drawing(self, part, feature, plans):
        package = self.package
        document = package.xml(part, feature, dom=True)
        root = document.documentElement
        relations = package.relationships(part, feature)
        if root.namespaceURI != DRAWING or root.localName != "wsDr":
            raise feature.error("繪圖 XML 結構無效。")
        anchors = []
        for anchor in node_children(root):
            kind = anchor.localName
            standard = anchor.namespaceURI == DRAWING and kind in (
                "oneCellAnchor", "twoCellAnchor", "absoluteAnchor")
            skip = {(DRAWING, "from"), (DRAWING, "to")} if standard else set()
            package.inspect_references(anchor, self.name, feature, plans, skip=skip)
            if not standard or not plans[self.name].insertions:
                continue
            a = first(anchor, "from", DRAWING)
            b = first(anchor, "to", DRAWING)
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
            if relation.type == OFFICE + "/image":
                if not package.media_type(target).startswith("image/"):
                    raise item.error("圖片關聯目標未宣告有效的圖片內容類型。")
                continue
            package.inspect_part(target, relation.kind, self.name, item, plans)
        for element in root.getElementsByTagName("*"):
            for attr in ("id", "embed", "link"):
                rel_id = element.getAttributeNS(OFFICE, attr)
                if rel_id and rel_id not in relations:
                    raise feature.error("繪圖物件引用的關聯不存在。")

    def _inspect_comments(self, part, feature, moving):
        document = self.package.xml(part, feature, dom=True)
        root = document.documentElement
        if root.namespaceURI != MAIN or root.localName != "comments":
            raise feature.error("註解 XML 結構無效。")
        notes = list(root.getElementsByTagNameNS(MAIN, "comment"))
        for note in notes:
            ref = note.getAttribute("ref")
            self.reserve(ref, Feature(self.name, "註解", ref))
        if moving:
            self.comment_parts[part] = document, notes

    def _inspect_vml(self, part, feature, plans):
        document = self.package.xml(part, feature, dom=True)
        root = document.documentElement
        plan = plans[self.name]
        notes = []
        for data in root.getElementsByTagNameNS(EXCEL_VML, "ClientData"):
            anchor = first(data, "Anchor", EXCEL_VML)
            try:
                coords = [int(item.strip()) for item in xml_text(anchor).split(",")] if anchor else []
                if anchor and (len(coords) != 8 or not 0 <= coords[0] <= coords[4] < MAX_COLUMN):
                    raise ValueError
            except ValueError:
                raise feature.error("VML 物件的欄列錨點無效。") from None
            if data.getAttribute("ObjectType") != "Note":
                if coords and any(plan.shift(column + 1) != column + 1 for column in (coords[0], coords[4])):
                    region = ":".join(get_column_letter(column + 1) for column in (coords[0], coords[4]))
                    kind = data.getAttribute("ObjectType") or "未知"
                    raise Feature(self.name, f"VML 物件「{kind}」", region).error(
                        "錨點會受插欄影響，目前沒有可安全更新的處理方式。")
                self.package.inspect_references(data, self.name, feature, plans)
                continue
            try:
                row = 1 + int(xml_text(first(data, "Row", EXCEL_VML)))
                column = 1 + int(xml_text(first(data, "Column", EXCEL_VML)))
                if not 1 <= row <= MAX_ROW or not 1 <= column <= MAX_COLUMN:
                    raise ValueError
                shape = data.parentNode
                if ((shape.namespaceURI, shape.localName) != (VML, "shape")
                        or len(node_children(shape, "ClientData", EXCEL_VML)) != 1):
                    raise ValueError
            except (AttributeError, ValueError):
                raise feature.error("註解框的欄列座標或錨點無效。") from None
            notes.append(data)
            self.base_right = max(self.base_right, column, coords[4] + 1 if coords else 0)
        if plan.insertions:
            self.vml_parts[part] = document, notes
        for relation in self.package.relationships(part, feature).values():
            self.package.inspect_relation(part, relation, self.name, feature, plans)

    def plan(self, jobs):
        if not jobs:
            return ColumnPlan([])
        self.inspect_layout()
        plan = ColumnPlan(jobs, tuple(sorted(job[0].column + 1 for job in jobs)))
        right = max(self.base_right, *(job[0].column for job in jobs))
        if plan.shift(right) > MAX_COLUMN or right + len(jobs) > MAX_COLUMN:
            raise Feature(self.name, "欄位容量", f"A:{get_column_letter(right)}").error("插入後超出 Excel 欄位上限。")
        offsets = defaultdict(int)
        for scan, _, _ in jobs:
            offsets[scan.column] += 1
            plan.destinations.append(plan.shift(scan.column) + offsets[scan.column])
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
            "cellWatch": ("r",), "protectedRange": ("sqref",),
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
