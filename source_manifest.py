"""Source provenance and advisory checks, independent of metric verdicts."""
from datetime import datetime, timezone
from hashlib import file_digest
import re
import operations
from xml.parsers import expat

from openpyxl.styles.numbers import BUILTIN_FORMATS
from openpyxl.utils import get_column_letter
from workbook_reader import NamedSheet, MixedSheet, BINARY_FORMATS

EXCEL_ROWS = 1_048_576
SCIENTIFIC = re.compile(r"[+-]?(?:\d+\.?\d*|\.\d+)[eE][+-]?\d+")


def files(paths):
    manifest, warnings, seen = {}, [], {}
    for path in paths:
        with path.open("rb") as stream:
            digest = file_digest(stream, "sha256").hexdigest()
        if digest in seen:
            warnings.append(f"同一数据集重复选入文件，{seen[digest]} 与 {path.name} 内容相同，请核对映射。")
        seen[digest] = path.name
        manifest[path] = {"name": path.name, "size": path.stat().st_size, "sha256": digest, "sheets": []}
    return manifest, warnings


def stamp(quality, imported=None):
    imported = imported or datetime.now(timezone.utc).isoformat(timespec="seconds")
    return {**quality, "files": [{**f, "imported": imported} for f in quality.get("files", [])]}


def xml_counts(sheet, header, included, ids, examples):
    """Read row flags, formulas and number formats without loading a second cell grid."""
    if isinstance(sheet, NamedSheet):
        sheet = sheet.sheet
    if isinstance(sheet, MixedSheet):
        sheet = sheet.slow
    if not hasattr(sheet, "_worksheet_path"):
        return None, None, None
    book = sheet.parent
    styles = set()
    for i, style in enumerate(book._cell_styles):
        n = style.numFmtId
        fmt = BUILTIN_FORMATS.get(n, "") if n < 164 else book._number_formats[n-164]
        if re.search(r"[0#]E[+-][0#]", fmt, re.I):
            styles.add(str(i))
    hidden = formulas = cells = row = 0
    scientific_cell = None

    def start(name, attrs):
        nonlocal hidden, formulas, cells, row, scientific_cell
        name = name.rsplit(":", 1)[-1]
        if name == "row":
            row = int(attrs.get("r", row+1))
            if row % 4096 == 0:
                operations.check()
            if attrs.get("hidden") in ("1", "true", "True") and row in included:
                hidden += 1
        elif row > header:
            if name == "c":
                cells += 1
                scientific_cell = None
                if styles and attrs.get("s") in styles and attrs.get("t", "n") == "n":
                    address = attrs.get("r", "")
                    col = address.rstrip("0123456789")
                    if col in ids and row in included:
                        scientific_cell = (ids[col], address)
            elif name == "v" and scientific_cell:
                examples.setdefault((scientific_cell[0], "科学计数法显示"), scientific_cell[1])
            elif name == "f":
                formulas += 1

    # Plain, large sheets normally have no hidden rows or formulas.
    if not styles:
        with book._archive.open(sheet._worksheet_path) as stream:
            tail = b""
            while chunk := stream.read(1 << 20):
                operations.check()
                block = tail + chunk
                if any(marker in block for marker in (b"hidden", b"<f", b":f", b"\0")):
                    break
                tail = block[-8:]
            else:
                return 0, 0, 0
    included = set(included)
    parser = expat.ParserCreate()
    parser.StartElementHandler = start
    with book._archive.open(sheet._worksheet_path) as stream:
        parser.ParseFile(stream)
    return hidden, formulas, cells


def mapped_sheet(sheet, path, item, rows, included, summary, dates, warnings):
    fields = item["fields"]
    ids = {get_column_letter(c): k for k, c in fields.items() if k.endswith("_id")}
    examples, zeros, integers = {}, {}, {}
    if ids:
        for index, raw in rows:
            if index % 4096 == 0:
                operations.check()
            for letter, field in ids.items():
                value = raw.get(field)
                if type(value) in (float, int):
                    if abs(value) >= 10**15:
                        examples.setdefault((field, "数值型 ID 超过 15 位，可能已丢失精度"), f"{letter}{index}")
                    if value >= 0 and (type(value) is int or value.is_integer()):
                        integers.setdefault(field, f"{letter}{index}")
                elif isinstance(value, str) and re.fullmatch(r"0\d+", value.strip()):
                    zeros.setdefault(field, f"{letter}{index}")
                if isinstance(value, (float, str)) and SCIENTIFIC.fullmatch(str(value).strip()):
                    examples.setdefault((field, "科学计数法显示"), f"{letter}{index}")
        for field in integers:
            if field in zeros:
                examples[field, f"疑似丢失前导零，同列 {zeros[field]} 为带前导零文本"] = integers[field]
    name = sheet.title
    if summary["rows"] >= EXCEL_ROWS * .95:
        warnings.append(f"{name} 已读 {summary['rows']} 行，接近或达到 Excel 上限 1,048,576 行，请核实是否截断。")
    coverage = "二进制格式未检查隐藏行、公式及显示格式" if path.suffix.lower() in BINARY_FORMATS else ""
    try:
        hidden, formulas, cells = xml_counts(sheet, item["header"], included, ids, examples)
    except operations.Cancelled:
        raise
    except (expat.ExpatError, IndexError, KeyError, ValueError, AttributeError):
        hidden = formulas = cells = None
        coverage = "无法完整读取隐藏行、公式和显示格式"
        warnings.append(f"{name} · {coverage}，请在表格软件内核实。")
    if hidden:
        warnings.append(f"{name} 已计入 {hidden} 行隐藏数据（含筛选隐藏行），请核对筛选范围。")
    if formulas and formulas * 10 >= cells:
        warnings.append(f"{name} 有 {formulas} 个公式单元格，占数据区 {formulas/cells:.1%}，缓存值可能过期，请先在表格软件中重算并保存。")
    for (field, issue), cell in examples.items():
        warnings.append(f"{name}!{cell} · {field} · {issue}，请核对源系统并按文本保存 ID。")
    original = sheet.sheet if isinstance(sheet, NamedSheet) else sheet
    if isinstance(original, MixedSheet):
        original = original.slow
    return {**summary, "visibility": getattr(original, "sheet_state", None), "dates": dates or "—", "hidden": hidden, "formulas": formulas,
            "coverage": coverage}


def add_baseline(quality, book, digest):
    source = {**book["baseline_source"], "sha256": digest, "imported": datetime.now(timezone.utc).isoformat(timespec="seconds")}
    quality["files"] = [*quality["files"], source]
    quality["warnings"] = [*quality["warnings"], *book["baseline_warnings"]]


def display_rows(quality):
    for source in quality.get("files", []):
        for sheet in source["sheets"] or [{}]:
            yield [source["name"], source["size"], source["sha256"], source.get("imported"),
                   sheet.get("name", "未映射"), sheet.get("role"), sheet.get("rows"), sheet.get("dates"),
                   sheet.get("coverage", "")]


HEADERS = ["文件", "字节", "SHA-256", "导入时间", "工作表", "用途", "行数", "时间范围", "检查限制"]
