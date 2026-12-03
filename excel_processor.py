"""不依賴 GUI 的字串辨識、完整預覽及 Excel 批次輸出。"""
from __future__ import annotations

import os
import re
import shutil
import tempfile
from collections import Counter, defaultdict
from copy import copy
from dataclasses import dataclass, field
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string, get_column_letter
from openpyxl.utils.exceptions import CellCoordinatesException

from excel_output import MAX_COLUMN, MAX_ROW, WorkbookPackage
SEPARATORS = ";；,，"
SEPARATOR_CHARACTERS = SEPARATORS + " \t\r\n"
IGNORED = "已忽略"


def normalize_value(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


@dataclass(frozen=True)
class Recognition:
    source: str
    target: str
    known: bool
    disposition: str = ""


@dataclass(frozen=True)
class Conversion:
    result: str
    steps: tuple[Recognition, ...]
    ordered: tuple[Recognition, ...]
    before_append: str
    appended: str = ""

    @property
    def unknown(self):
        return tuple(step.source for step in self.steps if not step.known)

    @property
    def ignored(self):
        return tuple(step.source for step in self.steps if step.disposition == IGNORED)


class Converter:
    def __init__(self, rules, input_delimiter, output_delimiter, sort_order,
                 keep_unknown=True, remove_duplicates=True, *,
                 input_enabled=True, output_enabled=True, append_enabled=False, append_text=""):
        if input_enabled and not input_delimiter:
            raise ValueError("啟用的輸入分隔符不可空白")
        if output_enabled and not output_delimiter:
            raise ValueError("啟用的輸出分隔符不可空白")
        if append_enabled and not append_text:
            raise ValueError("統一附加字串不可空白")
        self.rules = rules
        self.input_delimiter = input_delimiter if input_enabled else None
        self.output_delimiter = output_delimiter if output_enabled else ""
        self.rank = {code: i for i, code in enumerate(sort_order)}
        self.keep_unknown = keep_unknown
        self.remove_duplicates = remove_duplicates
        self.append_text = append_text if append_enabled else ""
        self.prefixes = defaultdict(list)
        if not input_enabled:
            for code in sorted(filter(None, rules), key=len, reverse=True):
                self.prefixes[code[0]].append(code)

    def _recognize(self, text):
        if self.input_delimiter is not None:
            for part in text.split(self.input_delimiter):
                token = part.strip()
                if token:
                    yield token, token in self.rules
            return

        # 在辨識項目之間略過分隔標點，保留文字外側的標點。
        end = position = 0
        matched = False
        while position < len(text):
            candidates = self.prefixes.get(text[position], ())
            code = next((item for item in candidates if text.startswith(item, position)), None)
            if code is None:
                position += 1
                continue
            for part in self._gap_tokens(text[end:position], left=matched, right=True):
                yield part, False
            yield code, True
            matched = True
            position += len(code)
            end = position
        for part in self._gap_tokens(text[end:], left=matched, right=False):
            yield part, False

    @staticmethod
    def _gap_tokens(gap, *, left, right):
        gap = gap.strip()
        if not gap:
            return
        if not gap.strip(SEPARATOR_CHARACTERS):
            if not (left and right):
                yield gap
            return
        start = len(gap) - len(gap.lstrip(SEPARATOR_CHARACTERS)) if left else 0
        stop = len(gap.rstrip(SEPARATOR_CHARACTERS)) if right else len(gap)
        # 同一種標點若在已辨識項目旁用於分隔，才將它當作此段的分隔符。
        # 99;甲,乙;02 中，甲,乙 仍是同一段未知文字。
        marks = set(gap[:start] + gap[stop:]).intersection(SEPARATORS)
        text = gap[start:stop]
        parts = re.split("[" + re.escape("".join(sorted(marks))) + "]", text) if marks else (text,)
        for part in parts:
            if part.strip():
                yield part.strip()

    def convert(self, value):
        text = normalize_value(value)
        if not text:
            return Conversion("", (), (), "")
        if not self.rules and self.append_text:
            # 單純附加時保留文字前後的空格與原有分隔符。
            original = str(value)
            return Conversion(original + self.output_delimiter + self.append_text, (), (),
                              original, self.append_text)
        steps, ordered, seen = [], [], set()
        for token, known in self._recognize(text):
            disposition = ""
            if not known and not self.keep_unknown:
                disposition = IGNORED
            elif self.remove_duplicates and token in seen:
                disposition = "重複，已移除"
            step = Recognition(token, self.rules[token] if known else token, known, disposition)
            steps.append(step)
            if not disposition:
                ordered.append(step)
                seen.add(token)
        ordered.sort(key=lambda step: (
            not step.known, self.rank.get(step.source, len(self.rank)) if step.known else 0
        ))
        before_append = self.output_delimiter.join(step.target for step in ordered)
        separator = self.output_delimiter if before_append and self.append_text else ""
        return Conversion(before_append + separator + self.append_text, tuple(steps), tuple(ordered),
                          before_append, self.append_text)


def transform_cell(value: object, rules: dict[str, str], input_delimiter: str,
                   output_delimiter: str, sort_order: list[str], keep_unknown: bool = True,
                   remove_duplicates: bool = True, *,
                   input_enabled: bool = True, output_enabled: bool | None = None,
                   append_enabled: bool = False, append_text: str = "") -> str:
    # 舊呼叫可用空輸出分隔符指定直接串接。
    converter = Converter(
        rules, input_delimiter, output_delimiter, sort_order, keep_unknown, remove_duplicates,
        input_enabled=input_enabled,
        output_enabled=bool(output_delimiter) if output_enabled is None else output_enabled,
        append_enabled=append_enabled, append_text=append_text,
    )
    return converter.convert(value).result


def parse_start_cell(value: str) -> tuple[int, int]:
    try:
        letters, row = coordinate_from_string(value.strip().upper())
        column = column_index_from_string(letters)
        if not (1 <= column <= MAX_COLUMN and 1 <= row <= MAX_ROW):
            raise ValueError
        return column, row
    except (AttributeError, ValueError, TypeError, CellCoordinatesException):
        raise ValueError("開始儲存格格式錯誤，請輸入 Excel 範圍內的欄列，例如 E4 或 AA10") from None


def check_extension(path):
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("只支援 .xlsx 與 .xlsm")


def get_sheet_names(path: Path) -> list[str]:
    check_extension(path)
    book = load_workbook(path, read_only=True)
    try:
        if not book.worksheets:
            raise ValueError("活頁簿沒有可用的工作表")
        return [sheet.title for sheet in book.worksheets]
    finally:
        book.close()


@dataclass
class PreviewEntry:
    raw: object
    conversion: Conversion | None
    error: str = ""
    rows: list[int] = field(default_factory=list)

    @property
    def status(self):
        if self.error:
            return "轉換失敗"
        if self.conversion.appended and self.conversion.before_append and not self.conversion.steps:
            return "正常"
        if not any(step.known for step in self.conversion.steps):
            return "無符合規則"
        return "含未知字串" if self.conversion.unknown else "正常"


@dataclass
class Scan:
    sheet_name: str
    column: int
    start_row: int
    entries: list[PreviewEntry]
    total: int
    blank: int
    statistics: ConversionStatistics

    def count(self, status):
        return sum(len(entry.rows) for entry in self.entries if entry.status == status)


@dataclass(frozen=True)
class ItemCount:
    text: str
    occurrences: int
    cells: int


@dataclass(frozen=True)
class ValueCount(ItemCount):
    codes: tuple[str, ...]


@dataclass(frozen=True)
class ConversionStatistics:
    values: tuple[ValueCount, ...]
    ignored: tuple[ItemCount, ...]
    ignored_cells: int
    appended: int


def conversion_statistics(entries, mapping):
    sources = defaultdict(list)
    for source, target in mapping.items():
        sources[target].append(source)
    value_counts, value_cells = Counter(), Counter()
    ignored_counts, ignored_cells = Counter(), Counter()
    total_ignored_cells = appended = 0
    for entry in entries:
        conversion = entry.conversion
        if conversion is None:
            continue
        cells = len(entry.rows)
        ignored = Counter(conversion.ignored)
        if ignored:
            total_ignored_cells += cells
        for text, occurrences in ignored.items():
            ignored_counts[text] += occurrences * cells
            ignored_cells[text] += cells
        if entry.error:
            continue
        for text, occurrences in Counter(step.target for step in conversion.ordered if step.known).items():
            value_counts[text] += occurrences * cells
            value_cells[text] += cells
        if conversion.appended:
            appended += cells
    return ConversionStatistics(
        tuple(ValueCount(text, value_counts[text], value_cells[text], tuple(codes))
              for text, codes in sources.items()),
        tuple(ItemCount(text, count, ignored_cells[text]) for text, count in ignored_counts.items()),
        total_ignored_cells, appended,
    )


def scan_excel(path, sheet_name, start_cell, rules, input_delimiter, output_delimiter,
               unknown_behavior="keep", remove_duplicates=True, *, input_enabled=True,
               output_enabled=True, append_enabled=False, append_text="", progress=None) -> Scan:
    check_extension(path)
    column, start_row = parse_start_cell(start_cell)
    mapping = {rule["source"]: rule["target"] for rule in rules}
    converter = Converter(
        mapping, input_delimiter, output_delimiter, list(mapping),
        unknown_behavior == "keep", remove_duplicates,
        input_enabled=input_enabled, output_enabled=output_enabled,
        append_enabled=append_enabled, append_text=append_text,
    )
    groups = {}
    total = blank = 0
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        if sheet_name not in [sheet.title for sheet in book.worksheets]:
            raise ValueError("找不到指定工作表")
        sheet = book[sheet_name]
        estimate = max(0, (sheet.max_row or 0) - start_row + 1)
        # 直接掃描 XML 中的所有列，避免信任某些匯出工具留下的錯誤範圍。
        sheet.reset_dimensions()
        for row, (cell,) in enumerate(sheet.iter_rows(
            min_row=start_row, min_col=column, max_col=column
        ), start_row):
            total += 1
            raw = cell.value
            if not normalize_value(raw):
                blank += 1
            else:
                text = str(raw) if not hasattr(raw, "ref") else str(dict(raw))
                key = (cell.data_type, type(raw), text)
                if key not in groups:
                    detail = None
                    try:
                        if cell.data_type == "e":
                            raise ValueError("來源儲存格含 Excel 錯誤值")
                        if cell.data_type == "f" and not isinstance(raw, str):
                            raise ValueError("來源儲存格含進階 Excel 公式")
                        detail = converter.convert(raw)
                        validate_excel_text(detail.result)
                        groups[key] = PreviewEntry(raw, detail)
                    except ValueError as exc:
                        groups[key] = PreviewEntry(raw if isinstance(raw, (str, int, float, bool)) else text,
                                                   detail, str(exc))
                groups[key].rows.append(row)
            if progress and (total == 1 or total % 256 == 0):
                progress(total, max(estimate, total))
        if progress:
            progress(total, total)
        entries = list(groups.values())
        return Scan(sheet_name, column, start_row, entries, total, blank,
                    conversion_statistics(entries, mapping))
    finally:
        book.close()


def preview_rows(path: Path, sheet_name: str, start_cell: str, rules: list[dict[str, str]],
                 input_delimiter: str, output_delimiter: str, unknown_behavior: str,
                 remove_duplicates: bool, limit: int | None = None, *,
                 append_enabled: bool = False, append_text: str = "") -> list[tuple[int, object, str]]:
    """相容原有逐列預覽入口，預設回傳完整範圍。"""
    scan = scan_excel(path, sheet_name, start_cell, rules, input_delimiter, output_delimiter,
                      unknown_behavior, remove_duplicates, output_enabled=bool(output_delimiter),
                      append_enabled=append_enabled, append_text=append_text)
    rows = {}
    stop = scan.start_row + (scan.total if limit is None else min(scan.total, limit))
    for entry in scan.entries:
        for row in entry.rows:
            if row >= stop:
                break
            rows[row] = (row, entry.raw, entry.conversion.result if entry.conversion else "")
    return [rows.get(row, (row, None, "")) for row in range(scan.start_row, stop)]


def validate_excel_text(text):
    if len(text.encode("utf-16-le", errors="surrogatepass")) // 2 > 32767:
        raise ValueError("結果文字超過 Excel 儲存格的 32,767 字元上限")
    if ILLEGAL_CHARACTERS_RE.search(text) or re.search(r"[\ud800-\udfff\ufffe\uffff]", text):
        raise ValueError("結果文字含 Excel 無法儲存的字元")


def has_vba(path):
    with ZipFile(path) as archive:
        return "xl/vbaProject.bin" in archive.namelist()


def export_excel(source: Path, destination: Path, jobs, *, verify_source=None, append=False):
    """檢查 OOXML 後寫入結果欄，成功才原子替換目的檔。"""
    check_extension(source)
    check_extension(destination)
    if (source.resolve() == destination.resolve()
            or (destination.exists() and source.samefile(destination))):
        raise ValueError("輸出檔不可覆蓋原始 Excel")
    if source.suffix.lower() != destination.suffix.lower():
        raise ValueError("輸出副檔名必須與來源相同")
    jobs = list(jobs)
    if not jobs:
        raise ValueError("請先建立並轉換任務")
    if any(scan.count("轉換失敗") for scan, _, _ in jobs):
        raise ValueError("轉換含失敗資料，請先修正")
    if verify_source:
        verify_source()
    temporary = None
    try:
        with ZipFile(source) as original:
            package = WorkbookPackage(original, source, destination)
            plans = package.plans(jobs, append)
            changes = package.rewrite(plans, validate_excel_text)
            destination.parent.mkdir(parents=True, exist_ok=True)
            with tempfile.NamedTemporaryFile(dir=destination.parent, suffix=destination.suffix,
                                             delete=False) as stream:
                temporary = Path(stream.name)
            with ZipFile(temporary, "w") as output:
                output.comment = original.comment
                for entry in original.infolist():
                    if entry.filename in changes:
                        output.writestr(copy(entry), changes[entry.filename])
                    else:
                        with original.open(entry) as incoming, output.open(copy(entry), "w") as outgoing:
                            shutil.copyfileobj(incoming, outgoing)
        if verify_source:
            verify_source()
        os.replace(temporary, destination)
    finally:
        if temporary:
            temporary.unlink(missing_ok=True)


def process_excel(source: Path, destination: Path, sheet_name: str, start_cell: str,
                  rules: list[dict[str, str]], input_delimiter: str, output_delimiter: str,
                  unknown_behavior: str = "keep", remove_duplicates: bool = True,
                  result_header: str = "轉換結果", create_header: bool = True,
                  progress=None, *, input_enabled=True, output_enabled=None,
                  append_enabled=False, append_text="", append=False) -> dict[str, int]:
    """相容既有單欄入口，使用相同的掃描與插欄流程。"""
    scan = scan_excel(source, sheet_name, start_cell, rules, input_delimiter, output_delimiter,
                      unknown_behavior, remove_duplicates, input_enabled=input_enabled,
                      output_enabled=bool(output_delimiter) if output_enabled is None else output_enabled,
                      append_enabled=append_enabled, append_text=append_text,
                      progress=progress)
    export_excel(source, destination, [(scan, result_header, create_header)], append=append)
    unknown = {code for entry in scan.entries for code in entry.conversion.unknown}
    return {"processed": scan.total, "unknown": len(unknown)}
