"""统一读取 Excel/CSV/TSV：优先 Calamine，遇公式或特殊 XML 回退 openpyxl，并处理 `.xls/.xlsb`、编码检测与按表降级。"""

import csv
import operations
import sys
from contextlib import closing, contextmanager, ExitStack
from datetime import date, datetime
from importlib.machinery import EXTENSION_SUFFIXES
from importlib.util import find_spec
from itertools import islice
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


XML_FORMATS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
BINARY_FORMATS = {".xls", ".xlsb"}


def load_calamine():
    """统一启动、自检和二进制工作簿的依赖诊断。"""
    try:
        import python_calamine
        if not hasattr(python_calamine, "CalamineWorkbook") or not hasattr(python_calamine, "CalamineError"):
            raise ImportError("缺少 Calamine 接口")
        return python_calamine
    except (ImportError, OSError) as error:
        spec = find_spec("python_calamine")
        version = f"Python {sys.version_info.major}.{sys.version_info.minor}"
        if spec is None:
            reason = "未安装 python-calamine，或当前解释器未找到该依赖"
        else:
            files = [p.name for folder in spec.submodule_search_locations or ()
                     for p in Path(folder).glob("_python_calamine.*") if p.suffix in (".pyd", ".so")]
            if files and not any("_python_calamine" + suffix in files for suffix in EXTENSION_SUFFIXES):
                reason = ("python-calamine 原生库与当前 Python 版本或平台不匹配，找到 "
                          + "、".join(files) + "，需要 _python_calamine" + EXTENSION_SUFFIXES[0])
            else:
                reason = "python-calamine 已安装，但原生库缺失或加载失败，请检查安装完整性及 DLL 依赖"
        raise ImportError(f"{version} · {reason}。源码版请用当前解释器按 requirements.txt 安装依赖，"
                          "便携版请重新完整解压。") from error


def excel_path(raw_path):
    path = Path(raw_path.strip().strip('"')).expanduser()
    if not path.is_file():
        raise ValueError(f"文件读取失败「{path.name}」。请确认路径存在且当前账户可读。")
    if path.suffix.lower() not in XML_FORMATS | BINARY_FORMATS:
        if path.suffix.lower() == ".csv":
            raise ValueError(f"文件「{path.name}」为 CSV，当前仅支持 Excel，未读取任何行。")
        raise ValueError("支持 .xlsx、.xlsm、.xls、.xlsb、.xltx 和 .xltm。")
    return path


# A plain XML table has no styled dates, formulas or error cells. Calamine
# maps Excel errors to blanks, so only accelerate this conservative subset.
FAST_BYTES = 1 << 20


def plain_workbook(path):
    if path.suffix.lower() not in XML_FORMATS or path.stat().st_size < FAST_BYTES:
        return False
    with ZipFile(path) as book:
        for name in book.namelist():
            if not name.startswith("xl/worksheets/") or not name.endswith(".xml"):
                continue
            with book.open(name) as stream:
                tail = b""
                while chunk := stream.read(1024 * 1024):
                    block = tail + chunk
                    # Unusual encodings or attribute spacing also stay on the original reader.
                    if any(marker in block for marker in (
                            b' s=', b't="e"', b"t='e'", b'<f', b't="d"', b"t='d'",
                            b'\0', b' =', b'= ', b'\t', b'\r', b'\n')):
                        return False
                    tail = block[-8:]
    return True


class ReaderFallback(Exception):
    """A native value cannot be mapped losslessly. Re-read using openpyxl."""


def styled_value(value):
    if isinstance(value, date):
        if value.year <= 1900:
            raise ReaderFallback
        return value if isinstance(value, datetime) else datetime.combine(value, datetime.min.time())
    return xml_value(value)


def xml_value(value):
    if value == "":
        return None
    if type(value) is float and value.is_integer():
        if abs(value) >= 2 ** 53:
            raise ReaderFallback
        return int(value)
    if value is not None and type(value) not in (str, float, int, bool):
        raise ReaderFallback
    return value


@contextmanager
def fast_workbook(path):
    try:
        calamine = load_calamine()
    except ImportError as exc:
        raise ReaderFallback from exc
    try:
        with closing(calamine.CalamineWorkbook.from_path(path)) as book:
            yield BinaryWorkbook(book, xml=True)
    except (calamine.CalamineError, OverflowError) as exc:
        raise ReaderFallback from exc


class BinarySheet:
    def __init__(self, workbook, name, xml=False):
        self.xml = xml
        self.workbook = workbook
        self.title = name
        self.sheet = None

    def reset_dimensions(self):
        pass  # Calamine reads the actual data extent.

    def iter_rows(self, min_row=1, max_row=None, max_col=None, values_only=True):
        if self.sheet is None:
            self.sheet = self.workbook.get_sheet_by_name(self.title)
        if self.sheet.start is None:
            return
        padding = (None,) * self.sheet.start[1]
        for data in islice(self.sheet.iter_rows(), min_row - 1, max_row):
            row = (padding + tuple(data))[:max_col]
            if self.xml:
                row = tuple(map(styled_value, row))
                if max_col is None:
                    end = len(row)
                    while end and row[end - 1] is None:
                        end -= 1
                    row = row[:end] if end else []
            yield row


class BinaryWorkbook:
    def __init__(self, workbook, xml=False):
        self.sheets = {name: BinarySheet(workbook, name, xml) for name in workbook.sheet_names}

    def __iter__(self):
        return iter(self.sheets.values())

    def __getitem__(self, name):
        return self.sheets[name]

    @property
    def sheetnames(self):
        return list(self.sheets)


@contextmanager
def open_workbook(path, *, data_only=True):
    if path.suffix.lower() in XML_FORMATS:
        try:
            try:
                source = load_workbook(path, read_only=True, data_only=data_only, keep_links=False)
            except (KeyError, ValueError, TypeError, IndexError, SyntaxError) as error:
                raise ValueError(f"文件读取失败「{path.name}」。Excel 内容损坏或格式不受支持。") from error
            with closing(source) as book:
                yield book
        except (BadZipFile, InvalidFileException, SyntaxError, OSError, EOFError) as error:
            raise ValueError(f"文件读取失败「{path.name}」。请检查文件完整性、访问权限和打开密码。") from error
        return
    try:
        calamine = load_calamine()
    except ImportError as error:
        raise ValueError(f"无法读取 .xls 或 .xlsb。{error}") from error
    try:
        with closing(calamine.CalamineWorkbook.from_path(path)) as book:
            yield BinaryWorkbook(book)
    except calamine.CalamineError as error:
        raise ValueError(f"文件读取失败「{path.name}」。请检查文件完整性、访问权限和打开密码。") from error


# The existing Excel-only entry points (external baselines and whole-book
# exploration) deliberately remain separate from confirmed local datasets.

TEXT_FORMATS = {".csv", ".tsv"}


def source_paths(raw):
    paths = []
    for line in raw.splitlines():
        if not line.strip():
            continue
        path = Path(line.strip().strip('"')).expanduser().resolve()
        if path.suffix.lower() not in TEXT_FORMATS:
            excel_path(str(path))
        elif not path.is_file():
            raise ValueError(f"文件读取失败「{path.name}」。请检查路径和权限。")
        paths.append(path)
    if len(set(paths)) != len(paths):
        raise ValueError("同一数据集重复选入相同路径，请移除重复文件。")
    if not paths or len(paths) > 32:
        raise ValueError("每次支持 1 至 32 个文件，请按数据集拆分批次，每行粘贴一个路径。")
    return paths


def text_encoding(path):
    with path.open("rb") as stream:
        bom = stream.read(3) == b"\xef\xbb\xbf"
    for encoding in (["utf-8-sig"] if bom else ["utf-8", "gb18030"]):
        try:
            with path.open("r", encoding=encoding) as stream:
                while chunk := stream.read(262144):
                    if "\0" in chunk:
                        raise ValueError(f"文件读取失败「{path.name}」包含空字符，请另存为 UTF-8 文本。")
            return encoding
        except UnicodeDecodeError:
            continue
    raise ValueError(f"文件读取失败「{path.name}」编码无法识别，请另存为 UTF-8 或 GB18030。")


class TextSheet:
    def __init__(self, path):
        self.path = path
        self.title = path.name
        self.encoding = text_encoding(path)

    def reset_dimensions(self):
        pass

    def iter_rows(self, min_row=1, max_row=None, max_col=None, values_only=True):
        delimiter = "\t" if self.path.suffix.lower() == ".tsv" else ","
        with self.path.open(encoding=self.encoding, newline="") as stream:
            rows = csv.reader(stream, delimiter=delimiter, strict=True)
            try:
                for row in islice(rows, min_row - 1, max_row):
                    yield tuple(v if v != "" else None for v in row[:max_col])
            except csv.Error as error:
                raise ValueError(f"文件读取失败「{self.title}」第 {rows.line_num} 行分隔或引号有误。") from error


def safe_sheet(archive, name):
    # Formula caches, Excel errors, ISO dates and unusual XML stay with openpyxl.
    with archive.open(name) as stream:
        tail = b""
        while chunk := stream.read(1 << 20):
            block = tail + chunk
            if any(mark in block for mark in (b'<f', b't="e"', b"t='e'", b't="d"', b"t='d'",
                                               b'\0', b' =', b'= ', b'\t', b'\r', b'\n', b'_x00')):
                return False
            tail = block[-16:]
    return True


class MixedSheet:
    """Retry the whole sheet before emitting a single row on conversion failure."""
    def __init__(self, slow, fast):
        self.slow, self.fast, self.title = slow, fast, slow.title

    def reset_dimensions(self):
        self.slow.reset_dimensions()

    def iter_rows(self, min_row=1, max_row=None, max_col=None, values_only=True):
        from python_calamine import CalamineError
        if self.fast is not None:
            try:
                rows = []
                for row in self.fast.iter_rows(min_row, max_row, max_col):
                    if len(rows) % 4096 == 0:
                        operations.check()
                    rows.append(row)
            except operations.Cancelled:
                raise
            except (ReaderFallback, CalamineError, OverflowError, ValueError, KeyError):
                self.fast = None
            else:
                yield from rows
                return
        yield from self.slow.iter_rows(min_row=min_row, max_row=max_row, max_col=max_col, values_only=True)


class NamedSheet:
    def __init__(self, title, sheet):
        self.title, self.sheet = title, sheet
        self.iter_rows, self.reset_dimensions = sheet.iter_rows, sheet.reset_dimensions


class SourceBook:
    def __init__(self):
        self.sheet_files = {}
        self.sheet_paths = {}
        self.sheets = {}

    def __iter__(self):
        return iter(self.sheets.values())

    def __getitem__(self, name):
        return self.sheets[name]

    @property
    def sheetnames(self):
        return list(self.sheets)


@contextmanager
def open_sources(paths, *, accelerate=True):
    result = SourceBook()
    with ExitStack() as stack:
        for path in paths:
            operations.stage("读取文件 · " + path.name)
            if path.suffix.lower() in TEXT_FORMATS:
                sheets = [TextSheet(path)]
            else:
                sheets = list(stack.enter_context(open_workbook(path)))
                if accelerate and path.suffix.lower() in XML_FORMATS and path.stat().st_size >= FAST_BYTES:
                    try:
                        fast = stack.enter_context(fast_workbook(path))
                    except ReaderFallback:
                        fast = None
                    if fast:
                        with ZipFile(path) as archive:
                            sheets = [MixedSheet(s, fast[s.title]) if s.title in fast.sheetnames
                                      and safe_sheet(archive, s._worksheet_path) else s for s in sheets]
            for sheet in sheets:
                title = sheet.title
                if len(paths) > 1 and not isinstance(sheet, TextSheet):
                    title = path.name + " / " + title
                if title in result.sheets:
                    raise ValueError(f"工作表「{title}」重名，请检查是否重复选入同一文件或区分文件名。")
                result.sheet_files[title] = path.name
                result.sheet_paths[title] = path
                result.sheets[title] = sheet if title == sheet.title else NamedSheet(title, sheet)
        yield result


def reader_name(sheet):
    if isinstance(sheet, NamedSheet):
        sheet = sheet.sheet
    if isinstance(sheet, TextSheet):
        return sheet.encoding
    if isinstance(sheet, MixedSheet):
        return "Calamine" if sheet.fast else "openpyxl（回退）"
    return "Calamine" if isinstance(sheet, BinarySheet) else "openpyxl"
