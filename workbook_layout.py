"""按字段签名而非表名识别订单、明细、报表等角色，定位表头行、检测冲突列并做内存上限检查。"""

from datetime import date, datetime
import re
import operations
from itertools import zip_longest
import unicodedata

from metric_registry import REGISTRY, REPORTS, PARSING


DOCUMENT = tuple(REGISTRY["document_columns"])
LABELS = {
    "02": "商品表", "03": "订单主表", "04": "订单明细", "05": "退款记录",
    "06": "会话表", "07": "月度报表", "08": "品类报表", "09": "指标口径",
}
ALIASES = {
    "单价": ("商品单价", "unit_price", "price"),
    "渠道": ("订单渠道", "销售渠道", "channel", "sales_channel"),
    "门店": ("店铺", "门店名称", "store", "shop", "store_name"),
    "国家": ("国家地区", "国家/地区", "country", "country_code", "收货国家"),
    "客户": ("客户编号", "客户ID", "用户ID", "customer_id", "customer", "user_id"),
    "user_id": ("用户ID", "客户ID", "客户编号", "用户编号", "customer_id"),
    "币种": ("货币", "货币代码", "currency", "currency_code", "金额币种"),
    "金额单位": ("货币单位", "单位", "amount_unit"),
    "product_id": ("商品ID", "商品编号", "SKU", "SKU ID", "item_id"),
    "order_id": ("订单ID", "订单号", "订单编号", "order_no", "order_number"),
    "下单时间": ("订单时间", "下单日期", "订单日期", "order_date", "order_time", "created_at"),
    "支付时间": ("成交时间", "支付日期", "payment_date", "payment_time", "paid_at"),
    "订单状态": ("交易状态", "状态名称", "status_name", "order_status", "status"),
    "商品金额": ("订单商品金额", "商品总额", "商品金额(元)", "gross_amount", "product_amount", "order_amount"),
    "优惠金额": ("优惠(元)", "优惠总额", "折扣金额", "discount", "discount_amount"),
    "运费": ("运费(元)", "物流费", "shipping", "shipping_amount", "shipping_fee"),
    "品类": ("商品品类", "商品类目", "类目", "分类", "category", "product_category"),
    "数量": ("商品数量", "数量(件)", "购买数量", "qty", "quantity"),
    "行金额": ("明细金额", "行金额(元)", "line_amount", "item_amount"),
    "refund_id": ("退款单号", "退款ID", "退款编号", "refund_no"),
    "退款时间": ("退款日期", "退款完成时间", "refund_date", "refund_time", "refunded_at"),
    "退款金额": ("退款金额(元)", "refund_amount"),
    "session_id": ("会话ID", "访问会话ID", "会话编号", "visit_id"),
    "会话时间": ("访问时间", "会话日期", "session_date", "session_time", "visit_time"),
    "会话结果": ("访问状态", "转化状态", "会话状态", "session_result", "session_status", "event_result"),
    "月份": ("月度", "统计月", "报表月份", "年月", "month", "report_month", "period"),
    "GMV(元)": ("GMV", "成交总额", "交易总额", "成交金额", "成交金额(含税)", "成交额(元)", "gmv_yuan"),
    "有效订单数": ("有效单量", "成交订单数", "valid_orders", "valid_order_count"),
    "下单转化率": ("下单转化率(%)", "会话转化率", "conversion_rate", "order_conversion_rate"),
    "销量(件)": ("销量", "销售件数", "销量件数", "units_sold", "sales_quantity"),
    "指标名称": ("指标名", "指标", "metric", "metric_name"),
    "业务定义": ("业务描述", "描述", "definition"),
    "计算规则": ("口径", "指标口径", "计算口径", "计算逻辑", "rule", "calculation_rule"),
    "备注 / 口径说明": ("备注", "口径说明", "notes", "remark"),
}
SIGNATURES = {
    **{role: tuple(spec.get("signature", spec["columns"])) for role, spec in REGISTRY["sources"].items()},
    **{role: tuple(columns) if len(columns) == 2 else (columns[0],) for role, columns in REPORTS.items()},
    "09": tuple(REGISTRY["document_signature"]),
}
PREVIEW_ROWS = 12
ROLE_NAMES = {
    "02": {"商品表", "products"},
    "03": {"订单主表", "订单表", "orders", "orderinfo"},
    "04": {"订单明细", "orderitems", "orderdetails"},
    "05": {"退款记录", "refunds"},
    "06": {"会话表", "sessions"},
}


def header_key(value):
    return re.sub(r"[\s_\-]+", "", unicodedata.normalize("NFKC", str(value)).strip().casefold())


UNIT_SUFFIX = re.compile(r"\s*\(\s*(GBP|USD|EUR|CNY|HKD|JPY|元|万元|单|件|笔|个|%|英镑|美元|欧元|人民币)\s*\)$", re.I)
UNIT_NAMES = {"英镑": "GBP", "美元": "USD", "欧元": "EUR", "人民币": "元", "CNY": "元"}


def split_unit(value):
    text = unicodedata.normalize("NFKC", str(value)).strip()
    match = UNIT_SUFFIX.search(text)
    if not match:
        return text, ""
    unit = match[1].upper()
    return text[:match.start()], UNIT_NAMES.get(unit, unit)


def columns_for(headers, fields, conflicts=None):
    by_header = {}
    for column, name in enumerate(headers, 1):
        if name is not None and str(name).strip():
            by_header.setdefault(header_key(split_unit(name)[0]), []).append(column)
    mapped = {}
    for field in fields:
        keys = {header_key(split_unit(name)[0]) for name in (field, *ALIASES.get(field, ()))}
        matches = sorted({col for key in keys for col in by_header.get(key, ())})
        if len(matches) == 1:
            mapped[field] = matches[0]
        elif matches and conflicts is not None:
            conflicts[field] = {"status": "冲突", "columns": [
                {"index": col, "name": headers[col - 1], "unit": split_unit(headers[col - 1])[1]}
                for col in matches]}
    return mapped


def mapped_units(headers, item):
    return {key: unit for key, col in item["fields"].items()
            if (unit := split_unit(headers[col - 1])[1])}


def available_sheets(book):
    operations.stage("识别工作表与列映射")
    result = []
    for sheet in book:
        operations.check()
        if any(label in sheet.title for label in ("参考答案", "校验SQL示例")):
            continue
        sheet.reset_dimensions()
        head = []
        for row in sheet.iter_rows(max_row=PREVIEW_ROWS, values_only=True):
            head.append([None if cell is None else str(cell) for cell in row])
        result.append({"name": sheet.title, "headers": head})
    return result


def missing_signature(role, fields):
    missing = list(SIGNATURES[role])
    if role == REGISTRY["defaults"]["time_field"]["role"]:
        missing.append("或".join(REGISTRY["fields"]["time_field"]["options"]))
    if role in REPORTS and len(fields) > 2:
        missing.append("或".join(fields[1:]))
    return missing


def infer(catalog, fields_by_role, diagnostics=None):
    layout = {}
    for role, fields in fields_by_role.items():
        candidates = []
        near = []
        for sheet in catalog:
            for number, headers in enumerate(sheet["headers"], 1):
                conflicts = {}
                fields_map = columns_for(headers, fields, conflicts)
                if diagnostics is not None and conflicts:
                    diagnostics.setdefault("conflicts", {}).setdefault(role, []).append({
                        "sheet": sheet["name"], "header": number, "fields": conflicts})
                missing = sorted(set(SIGNATURES[role]) - fields_map.keys())
                names = {header_key(value) for value in headers if value is not None}
                if role == "02" and names.intersection({"orderid", "订单号", "订单id"}):
                    continue
                if role == REGISTRY["defaults"]["time_field"]["role"]:
                    choices = REGISTRY["fields"]["time_field"]["options"].keys()
                    if not choices & fields_map.keys():
                        missing.append("或".join(choices))
                if role in REPORTS and len(fields) > 2 and not set(fields[1:]).intersection(fields_map):
                    missing.append("或".join(fields[1:]))
                if missing:
                    if diagnostics is not None and (fields_map or conflicts):
                        near.append({"sheet": sheet["name"], "header": number, "fields": fields_map,
                                     "missing": missing})
                    continue
                score = len(fields_map)
                if sheet["name"].startswith(role + "_"):
                    score += 100
                elif header_key(sheet["name"]) in ROLE_NAMES.get(role, ()):
                    score += 20
                candidates.append((score, {"sheet": sheet["name"], "header": number, "fields": fields_map}))
        if candidates:
            highest = max(score for score, _ in candidates)
            best = [item for score, item in candidates if score == highest]
            if len(best) == 1:
                layout[role] = best[0]
            elif diagnostics is not None:
                diagnostics["ambiguous"][role] = {
                    "score": highest, "candidates": best,
                    "reason": f"按命中字段数和表名加分计算，并列最高 {highest} 分。",
                }
        elif diagnostics is not None:
            diagnostics["unrecognized"][role] = min(
                near, key=lambda item: (len(item["missing"]), -len(item["fields"])),
                default={"sheet": None, "header": None, "fields": {}, "missing": missing_signature(role, fields)},
            )
    return layout


def describe(catalog, fields_by_role, resolved):
    info = {"ambiguous": {}, "unrecognized": {}, "conflicts": {}}
    infer(catalog, fields_by_role, info)
    result = {}
    for role in fields_by_role:
        item = resolved.get(role)
        if item:
            state = {"status": "已识别", **item}
        elif role in info["ambiguous"]:
            state = {"status": "歧义", **info["ambiguous"][role]}
        else:
            state = {"status": "未识别", **info["unrecognized"].get(role, {"reason": "已手动取消映射"})}
        state["conflicts"] = [entry for entry in info["conflicts"].get(role, [])
                              if not item or (item["sheet"], item["header"]) == (entry["sheet"], entry["header"])]
        result[role] = state
    return result


DIMENSION_FIELDS = ("渠道", "门店", "国家", "品类")


def parts(resolved):
    for role, item in sorted(resolved.items()):
        yield role, item
        for name in item.get("shards", []):
            yield role, {**item, "sheet": name}


def location(sheet, index):
    return index if isinstance(index, tuple) else (sheet, index)


def header_difference(first, other):
    return "、".join(f"第{i}列「{a or '空'}」→「{b or '空'}」"
                    for i, (a, b) in enumerate(zip_longest(first, other), 1) if a != b)[:500]


def resolve(catalog, fields_by_role, override=None, read_header=None):
    result = infer(catalog, fields_by_role)
    # Optional dimensions must not change which worksheet wins role recognition.
    by_sheet = {sheet["name"]: sheet["headers"] for sheet in catalog}
    for role in {"03", "04", "06"} & result.keys():
        item = result[role]
        head = by_sheet[item["sheet"]][item["header"]-1]
        for field, column in columns_for(head, DIMENSION_FIELDS).items():
            if column not in item["fields"].values():
                item["fields"][field] = column
    if override is None:
        return result
    if not isinstance(override, dict) or override.keys() - fields_by_role.keys():
        raise ValueError("工作表映射无效。")
    for role, item in override.items():
        if item is None:
            result.pop(role, None)
            continue
        if not isinstance(item, dict):
            raise ValueError("工作表映射无效。")
        sheet, row, fields = (item.get(key) for key in ("sheet", "header", "fields"))
        if (not isinstance(sheet, str) or sheet not in by_sheet or type(row) is not int
                or not 1 <= row <= 1_048_576):
            raise ValueError(f"{LABELS[role]} 的工作表或表头行有误。")
        row_headers = by_sheet[sheet][row - 1] if row <= len(by_sheet[sheet]) else (
            read_header(sheet, row) if read_header else []
        )
        optional = set(DIMENSION_FIELDS) if role in {"03", "04", "06"} else set()
        if (not isinstance(fields, dict) or fields.keys() - set(fields_by_role[role]) - optional
                or any(type(index) is not int or not 1 <= index <= len(row_headers)
                       or not row_headers[index - 1] for index in fields.values())):
            raise ValueError(f"{LABELS[role]} 的字段映射有误。")
        if len(set(fields.values())) != len(fields):
            raise ValueError(f"{LABELS[role]} 有多个字段用了同一列。")
        result[role] = {"sheet": sheet, "header": row, "fields": fields}
        shards = item.get("shards", [])
        if (not isinstance(shards, list) or any(not isinstance(s, str) or s not in by_sheet for s in shards)
                or len(set([sheet, *shards])) != len(shards)+1):
            raise ValueError(f"{LABELS[role]} 分片重复或不存在，请核对来源表。")
        for name in shards:
            other = by_sheet[name][row-1] if row <= len(by_sheet[name]) else (read_header(name, row) if read_header else [])
            if other != row_headers:
                raise ValueError(f"{LABELS[role]} 分片「{name}」第 {row} 行表头与「{sheet}」不一致，"
                                 + header_difference(row_headers, other) + "。请统一表头及列顺序。")
        if shards:
            result[role]["shards"] = shards
        if "date_orders" in item:
            orders = item["date_orders"]
            if (not isinstance(orders, dict) or orders.keys() - fields.keys()
                    or any(value not in ("mdy", "dmy") for value in orders.values())):
                raise ValueError(f"{LABELS[role]} 的列日期格式无效。")
            result[role]["date_orders"] = orders
        for key, options in (("decimal", ("dot", "comma")), ("date_order", ("dmy", "mdy"))):
            if key in item:
                if item[key] not in options:
                    raise ValueError(f"{LABELS[role]} 的数字或日期格式无效。")
                result[role][key] = item[key]
    return result


def peek_header(book, sheet, row):
    if not isinstance(sheet, str) or sheet not in book.sheetnames or type(row) is not int or not 1 <= row <= 1_048_576:
        raise ValueError("请选择有效的工作表和 Excel 表头行。")
    worksheet = book[sheet]
    worksheet.reset_dimensions()
    cells = next(worksheet.iter_rows(min_row=row, max_row=row, values_only=True), ())
    return [None if cell is None else str(cell) for cell in cells]


# 粗估同时保留的原始行、解析值、索引和 SQLite 工作空间，按数据集累计。
MIB = 1 << 20
MEMORY_LIMIT = 2048 * MIB


def check_memory(rows, cells):
    estimate = 64 * MIB + 1024 * rows + 128 * cells
    if estimate > MEMORY_LIMIT:
        raise ValueError(f"数据量过大，已停止处理。累计 {rows:,} 行、{cells:,} 个映射单元格，"
                         f"预计需要 {(estimate + MIB - 1) // MIB:,} MiB 内存，超过 {MEMORY_LIMIT // MIB:,} MiB 上限。"
                         "请按月份拆分明细和对应报表，分批导入。仅在页面缩小期间不会减少读入量。")


def mapped_rows(sheet, item, digest=None, prior=(0, 0)):
    sheet.reset_dimensions()
    columns = item["fields"]
    if not columns:
        return []
    rows = []
    prior_rows, prior_cells = prior
    for number, row in enumerate(sheet.iter_rows(min_row=item["header"] + 1, max_col=max(columns.values()) if digest is None else None,
                                                  values_only=True), item["header"] + 1):
        if number % 4096 == 0:
            operations.stage(f"读取数据 · {sheet.title} · 第 {number:,} 行")
        if digest is not None:
            end = len(row)
            while end and row[end-1] is None:
                end -= 1
            if end:
                digest.update((repr(tuple(row[:end])) + "\n").encode("utf-8"))
        values = {field: row[index - 1] if index <= len(row) else None for field, index in columns.items()}
        if any(value is not None and value != "" for value in values.values()):
            rows.append((number, values))
            if len(rows) % 4096 == 0:
                check_memory(prior_rows + len(rows), prior_cells + len(rows) * len(columns))
    check_memory(prior_rows + len(rows), prior_cells + len(rows) * len(columns))
    return rows


SLASH_DATE = re.compile(r"(\d{1,2})/(\d{1,2})/(\d{4})(?:[ T](\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?))?")


def slash_date(value):
    if isinstance(value, str) and ("/" in value or "／" in value):
        return SLASH_DATE.fullmatch(unicodedata.normalize("NFKC", value).strip())


def parse_slash(match, order):
    a, b, year = map(int, match.group(1, 2, 3))
    month, day = (a, b) if order == "mdy" else (b, a)
    stamp = date(year, month, day).isoformat()
    if match[4]:
        clock = match[4].split(":")
        clock[0] = clock[0].zfill(2)
        stamp = datetime.fromisoformat(stamp + " " + ":".join(clock)).isoformat(" ")
    return stamp


def canonical_date(value, month_only=False, date_order=None):
    if isinstance(value, (date, datetime)):
        return value.strftime("%Y-%m") if month_only else value.isoformat(sep=" ") if isinstance(value, datetime) else value.isoformat()
    if value is None or value == "":
        return None
    text = unicodedata.normalize("NFKC", str(value)).strip()
    if month_only and re.fullmatch(r"\d{6}", text):
        text = text[:4] + "-" + text[4:]
    if month_only and "%Y.%m.%d" in PARSING["date_formats"] and re.fullmatch(r"\d{4}\.\d{1,2}", text):
        text = text.replace(".", "-")
    standard = text.replace("年", "-").replace("月", "-").replace("日", "").replace("/", "-")
    match = re.fullmatch(r"(\d{4})-(\d{1,2})(?:-(\d{1,2})([ T].*)?)?-?", standard)
    if match and (month_only or match[3]):
        try:
            stamp = date(int(match[1]), int(match[2]), int(match[3] or 1)).isoformat()
            if match[4]:
                datetime.fromisoformat(stamp + match[4])
        except ValueError:
            return str(value)
        return stamp[:7] if month_only else stamp + (match[4] or "")
    # A compact date must have all eight digits. strptime alone accepts shorter strings.
    candidates = set()
    formats = PARSING["date_formats"]
    if match := SLASH_DATE.fullmatch(text):
        if date_order not in ("mdy", "dmy"):
            return str(value)
        try:
            stamp = parse_slash(match, date_order)
        except ValueError:
            return str(value)
        return stamp[:7] if month_only else stamp
    for fmt in formats:
        if fmt == "%Y%m%d" and not re.fullmatch(r"\d{8}", text):
            continue
        try:
            parsed = datetime.strptime(text, fmt)
        except ValueError:
            continue
        candidates.add(parsed.date().isoformat())
    if len(candidates) != 1:
        return str(value)
    stamp = candidates.pop()
    return stamp[:7] if month_only else stamp
