"""Read common Excel containers without an application or an import template."""

from contextlib import closing, contextmanager
from itertools import islice
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


XML_FORMATS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
BINARY_FORMATS = {".xls", ".xlsb"}


def excel_path(raw_path):
    path = Path(raw_path.strip().strip('"')).expanduser()
    if not path.is_file():
        raise ValueError("请输入本机上可读取的 Excel 文件路径。")
    if path.suffix.lower() not in XML_FORMATS | BINARY_FORMATS:
        raise ValueError("支持 .xlsx、.xlsm、.xls、.xlsb、.xltx 和 .xltm。")
    return path


class BinarySheet:
    def __init__(self, workbook, name):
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
            row = padding + tuple(data)
            yield row[:max_col]


class BinaryWorkbook:
    def __init__(self, workbook):
        self.sheets = {name: BinarySheet(workbook, name) for name in workbook.sheet_names}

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
            with closing(load_workbook(path, read_only=True, data_only=data_only, keep_links=False)) as book:
                yield book
        except (BadZipFile, InvalidFileException) as error:
            raise ValueError("Excel 文件无法读取。请确认文件完整、可打开，并已解除打开密码。") from error
        return
    try:
        from python_calamine import CalamineError, CalamineWorkbook
    except ImportError as error:
        raise ValueError("读取 .xls 或 .xlsb 需要安装项目的 python-calamine 依赖。") from error
    try:
        with closing(CalamineWorkbook.from_path(path)) as book:
            yield BinaryWorkbook(book)
    except CalamineError as error:
        raise ValueError("Excel 文件无法读取。请确认文件完整、可打开，并已解除打开密码。") from error
