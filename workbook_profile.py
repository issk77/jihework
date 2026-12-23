"""Summarize the structure and quality of worksheets without metric mappings."""

from collections import Counter
from datetime import date, datetime, time, timedelta
from hashlib import sha256
import json
import re

from openpyxl.utils import get_column_letter

from workbook_reader import open_sources, source_paths


MAX_ROWS = 50_000
MAX_CELLS = 2_000_000
MAX_VISIBLE_COLUMNS = 256
ERROR_TEXT = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!"}


def populated(value):
    return value is not None and (not isinstance(value, str) or bool(value.strip()))


def kind(value):
    if isinstance(value, bool):
        return "布尔"
    if isinstance(value, (int, float)):
        return "数值"
    if isinstance(value, (date, datetime, time, timedelta)):
        return "日期/时间"
    if isinstance(value, str) and value in ERROR_TEXT:
        return "Excel 错误"
    return "文本"


def looks_like_header(values):
    cells = [cell for cell in values if populated(cell)]
    if not cells or any(not isinstance(cell, str) for cell in cells):
        return False
    normalized = [cell.strip().casefold() for cell in cells]
    return len(set(normalized)) == len(normalized) and all(
        len(cell) <= 100 and not re.match(r"^\d{4}[-/]\d+|^\d+[.,]?\d*$", cell) for cell in normalized
    )


def trim(row):
    end = next((index for index in range(len(row), 0, -1) if populated(row[index - 1])), 0)
    return row[:end]


def sheet_profile(raw_path, sheet_name, header=None):
    if not isinstance(sheet_name, str):
        raise ValueError("请选择要查看的工作表。")
    if header is not None and (type(header) is not int or not 0 <= header <= 1_048_576):
        raise ValueError("请输入有效的表头行号，填 0 表示无表头。")
    with open_sources(source_paths(raw_path), accelerate=False) as book:
        sheets = {sheet.title: sheet for sheet in book}
        if sheet_name not in sheets:
            raise ValueError("工作簿中找不到这张表，请重新读入。")
        sheet = sheets[sheet_name]
        sheet.reset_dimensions()
        if header is None:
            preview = list(sheet.iter_rows(max_row=12, values_only=True))
            header = next((row for row, cells in enumerate(preview, 1) if looks_like_header(cells)
                           and sum(populated(value) for value in cells) >= 2), 0)
            if not header and preview and looks_like_header(preview[0]):
                header = 1
        names = trim(next(sheet.iter_rows(min_row=header, max_row=header, values_only=True), ())) if header else ()
        scanned = data_rows = duplicates = used = 0
        width = len(names)
        fingerprints = set()
        types = {}
        limited = False
        for raw_row in sheet.iter_rows(min_row=header + 1, values_only=True):
            row = trim(raw_row)
            if scanned >= MAX_ROWS or used + len(row) > MAX_CELLS:
                limited = True
                break
            scanned += 1
            used += len(row)
            if not row:
                continue
            data_rows += 1
            width = max(width, len(row))
            signature = sha256(json.dumps(
                [(kind(v), v) if populated(v) else None for v in row], ensure_ascii=False, default=str
            ).encode()).digest()
            if signature in fingerprints:
                duplicates += 1
            fingerprints.add(signature)
            for col, value in enumerate(row):
                if populated(value):
                    types.setdefault(col, Counter())[kind(value)] += 1
    columns = []
    for col in range(min(width, MAX_VISIBLE_COLUMNS)):
        counts = types.get(col, Counter())
        label = get_column_letter(col + 1)
        columns.append({"letter": label,
                        "name": str(names[col]).strip() if col < len(names) and populated(names[col]) else f"列 {label}",
                        "types": dict(counts), "missing": data_rows - sum(counts.values())})
    return {
        "sheet": sheet_name, "header": header, "rows": data_rows, "width": width, "scanned": scanned,
        "duplicates": duplicates, "missing": data_rows * width - sum(sum(count.values()) for count in types.values()),
        "limited": limited, "columns": columns,
    }


# These columns are diagnostic only. They never enter role scoring or SQL tables.
DIMENSIONS = ("国家", "币种", "客户", "金额单位")
CLASSES = ("商品", "运费", "调整", "费用")
EXACT = {"M": "调整", "D": "调整", "DOT": "运费", "BANK CHARGES": "费用",
         "C2": "运费", "AMAZONFEE": "费用", "CRUK": "费用"}
PREFIX = {"POST": "运费", "SHIPPING": "运费", "MANUAL": "调整", "BANK": "费用", "FEE": "费用"}
PAID = {"已支付", "paid"}


def classify(code):
    key = code.strip().upper()
    if key in EXACT:
        return EXACT[key]
    return next((kind for prefix, kind in PREFIX.items() if key.startswith(prefix)), "商品")


def month_index(key):
    return int(key[:4]) * 12 + int(key[5:7]) - 1


def month_name(index):
    return f"{index // 12:04d}-{index % 12 + 1:02d}"


class Overview:
    """Summarize mapped rows during import, without a second workbook scan."""
    def __init__(self, cell_info, known):
        self.cell_info = cell_info
        self.known = known
        self.today = date.today().isoformat()
        self.orders, self.paid = set(), set()
        self.dimensions = {k: {} for k in DIMENSIONS}
        self.checks, self.numbers, self.dates, self.statuses = {}, {}, {}, {}
        self.codes, self.currencies, self.months = {}, {}, set()
        self.paid_counts = Counter()
        self.examples = {}
        self.columns = {}
        self.symbols = re.compile(r"[¥￥$£€]|万元|元")
        self.available = set()
        self.anchor = None

    def sample(self, field, problem, row, value):
        cell = self.cell_info(self.item, row, field, value, problem)
        return {**cell,
                "role": self.role, "severity": "提示", "metrics": [], "isolated": False,
                "condition": " · ".join(("提示", cell["sheet"], field, problem)),
                "action": "核实原值、归属和纳入范围"}

    def hit(self, title, field, row, value, *, count=1, note=""):
        check = self.checks.get(title)
        if check is None:
            check = self.checks[title] = {"count": 0, "samples": []}
        check["count"] += count
        if len(check["samples"]) < 5:
            sample = self.sample(field, title, row, value)
            if note:
                sample["action"] = note
            check["samples"].append(sample)

    def start(self, role, item, columns, dates):
        self.item, self.role = item, role
        self.available.add(role)
        names = list(columns)
        fields = item["fields"]
        self.date_fields = [(names.index(k), k) for k in fields if k in dates]
        self.number_fields = [(names.index(k), k) for k in fields if k in columns and columns[k] != "TEXT"]
        self.extra = [k for k in DIMENSIONS if k in fields]
        self.columns[role] = item
        tests = []
        if self.date_fields:
            tests.extend(("日期解析失败", "未来日期", "月份缺口"))
        if "订单状态" in fields:
            tests.append("未知或空状态")
        if "数量" in fields:
            tests.append("负数量")
        if "单价" in fields:
            tests.extend(("零单价", "空单价"))
        if any(k != "数量" for _, k in self.number_fields) or "单价" in fields:
            tests.append("负金额")
        if role == "04":
            tests.append("重复明细行")
        if "order_id" in fields:
            tests.extend("同一订单多" + k for k in self.extra)
        for title in tests:
            self.checks.setdefault(title, {"count": 0, "samples": []})
        self.signatures = set()
        self.limit = min(MAX_ROWS, MAX_CELLS // max(1, len(fields)))
        self.invalid_dates = set()
        if role in ("04", "05") and "03" in self.available and "order_id" in fields and self.has_orders:
            self.checks["孤儿明细" if role == "04" else "孤儿退款"] = {"count": 0, "samples": []}
        if role == "03":
            self.has_orders = "order_id" in fields
        if role == "04":
            self.price = "单价" in fields
            self.code_sheet = item["sheet"] if "product_id" in fields else None
            self.qty = "数量" in fields

    def add(self, index, raw, parsed, price, seq):
        role = self.role
        if self.anchor is None:
            field = next(iter(raw))
            self.anchor = self.sample(field, "疑似重复导入", index, raw[field])
        if role == "03":
            order, state = parsed[0], parsed[3]
            if order:
                self.orders.add(order)
            if "订单状态" in raw:
                label = state or "（空）"
                if label not in self.statuses:
                    self.examples["状态 · " + label] = self.sample("订单状态", "状态分布", index, raw["订单状态"])
                self.statuses[label] = self.statuses.get(label, 0) + 1
                if not state or state.casefold() not in self.known:
                    self.hit("未知或空状态", "订单状态", index, state)
                if order and state and state.casefold() in PAID:
                    self.paid.add(order)
        else:
            order = parsed[1] if role == "05" else parsed[0]
        if role in ("04", "05"):
            orphan = "孤儿明细" if role == "04" else "孤儿退款"
            if orphan in self.checks and order not in self.orders:
                self.hit(orphan, "order_id", index, order)
        if role == "04":
            paid = order in self.paid
            self.paid_counts["明细"] += paid
            signature = tuple(raw.values())
            if signature in self.signatures:
                self.hit("重复明细行", "order_id" if "order_id" in raw else next(iter(raw)), index, order)
            self.signatures.add(signature)
            code = parsed[1]
            if code and not code.isdecimal():
                if code not in self.codes:
                    kind = classify(code)
                    self.codes[code] = [kind, 0, 0, index]
                    if kind != "商品":
                        self.examples["编码 · " + code] = self.sample("product_id", "建议分类为" + kind, index, code)
                rec = self.codes[code]
                rec[1] += 1
                rec[2] += paid
                if rec[0] != "商品":
                    self.hit("疑似非商品 · " + rec[0], "product_id", index, code)
            if self.price:
                if price in (None, "", 0):
                    self.hit("零单价" if price == 0 else "空单价", "单价", index, raw["单价"])
                    self.paid_counts["零或空单价"] += paid
                if isinstance(price, (int, float)):
                    self.number("单价", price, index, seq, raw["单价"])
            if paid and isinstance(parsed[3], (int, float)) and parsed[3] < 0:
                self.paid_counts["负数量"] += 1
        for field in self.extra:
            value = str(raw[field]).strip() if raw[field] is not None else ""
            if field in ("币种", "金额单位"):
                title = field + " · " + (value or "（空）")
                if title not in self.currencies:
                    self.examples[title] = self.sample(field, "币种与单位", index, raw[field])
                self.currencies[title] = self.currencies.get(title, 0) + 1
                if not value:
                    self.hit(field + "为空", field, index, value)
            if not value or not order:
                continue
            seen = self.dimensions[field]
            if order not in seen:
                seen[order] = value
            elif seen[order] is not None and seen[order] != value:
                self.hit("同一订单多" + field, field, index, value, note=f"订单 {order}，另见 {seen[order]}")
                seen[order] = None
        for pos, field in self.date_fields:
            value = parsed[pos]
            if not value:
                continue
            if (index, field) in self.invalid_dates:
                self.hit("日期解析失败", field, index, raw[field])
                continue
            day = value[:10]
            if day > self.today:
                self.hit("未来日期", field, index, raw[field])
            if role in ("03", "06"):
                self.months.add(day[:7])
            if field not in self.dates:
                self.dates[field] = [day, day, {}, self.item, role]
            stats = self.dates[field]
            if day < stats[0]:
                stats[0] = day
            if day > stats[1]:
                stats[1] = day
            if day[:7] not in stats[2]:
                stats[2][day[:7]] = (index, raw[field])
        for pos, field in self.number_fields:
            if isinstance(parsed[pos], (int, float)):
                self.number(field, parsed[pos], index, seq, raw[field])

    def number(self, field, value, index, seq, raw):
        if field != "数量" and isinstance(raw, str) and (match := self.symbols.search(raw)):
            title = "金额标记 · " + match[0]
            if title not in self.currencies:
                self.examples[title] = self.sample(field, "核实币种和单位", index, raw)
            self.currencies[title] = self.currencies.get(title, 0) + 1
        if field not in self.numbers:
            self.numbers[field] = {"min": value, "max": value, "negative": 0, "zero": 0, "values": [], "n": 0}
        stats = self.numbers[field]
        stats["n"] += 1
        if value < stats["min"]:
            stats["min"] = value
        if value > stats["max"]:
            stats["max"] = value
        if value < 0:
            stats["negative"] += 1
            self.hit("负数量" if field == "数量" else "负金额", field, index, raw)
        if value == 0:
            stats["zero"] += 1
        if seq <= self.limit:
            stats["values"].append(value)

    def finish(self, units):
        dates = {}
        for field, (first, last, rows, item, role) in self.dates.items():
            self.item, self.role = item, role
            gaps = []
            keys = sorted(rows)
            for left, right in zip(keys, keys[1:]):
                lo, hi = month_index(left) + 1, month_index(right) - 1
                if lo <= hi:
                    gap = month_name(lo) if lo == hi else month_name(lo) + " 至 " + month_name(hi)
                    gaps.append(gap)
                    self.hit("月份缺口", field, *rows[right], count=hi-lo+1, note="前面缺少 " + gap)
            dates[field] = {"first": first, "last": last, "months": len(rows), "values": sorted(rows), "gaps": gaps}
        for stats in self.numbers.values():
            values = sorted(stats.pop("values"))
            stats["sample"] = len(values)
            stats["quartiles"] = [values[((len(values)-1)*q+2)//4] for q in (1, 2, 3)] if values else []
        paid = {"明细": self.paid_counts["明细"], "负数量": self.paid_counts["负数量"] if self.qty else None,
                "零或空单价": self.paid_counts["零或空单价"] if self.price else None,
                "POST": self.codes.get("POST", [None, 0, 0])[2] if self.code_sheet else None} if "04" in self.available and self.paid else None
        for role, names in units.items():
            if role not in self.columns:
                continue
            self.item, self.role = self.columns[role], role
            for field, unit in names.items():
                self.examples["表头 · " + field] = self.sample(field, "表头单位", self.item["header"], unit)
        return {"examples": self.examples, "dates": dates, "numbers": self.numbers, "statuses": self.statuses, "checks": self.checks,
                "paid": paid, "codeSheet": getattr(self, "code_sheet", None), "codes": self.codes, "currencies": self.currencies, "units": units,
                "dimensions": [k for k, v in self.dimensions.items() if v], "as_of": self.today,
                "months": sorted(self.months), "anchor": self.anchor}
