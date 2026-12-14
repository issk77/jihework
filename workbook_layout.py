"""Recognize workbook roles without relying on sheet names or positions."""

from datetime import date, datetime
import re
import unicodedata

from metric_registry import REGISTRY, REPORTS


DOCUMENT = tuple(REGISTRY["document_columns"])
LABELS = {
    "02": "商品表", "03": "订单主表", "04": "订单明细", "05": "退款记录",
    "06": "会话表", "07": "月度报表", "08": "品类报表", "09": "指标口径",
}
ALIASES = {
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
    "GMV(元)": ("GMV", "成交总额", "交易总额", "成交额(元)", "gmv_yuan"),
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


def columns_for(headers, fields):
    by_header = {}
    for column, name in enumerate(headers, 1):
        if name is not None and str(name).strip():
            by_header.setdefault(header_key(name), []).append(column)
    mapped = {}
    for field in fields:
        matches = by_header.get(header_key(field), [])
        if not matches:
            named_status = by_header.get("statusname", []) if field == "订单状态" else []
            matches = named_status if len(named_status) == 1 else list(dict.fromkeys(
                col for alias in ALIASES.get(field, ()) for col in by_header.get(header_key(alias), [])
            ))
        if len(matches) == 1:
            mapped[field] = matches[0]
    return mapped


def available_sheets(book):
    result = []
    for sheet in book:
        if any(label in sheet.title for label in ("参考答案", "校验SQL示例")):
            continue
        sheet.reset_dimensions()
        head = []
        for row in sheet.iter_rows(max_row=PREVIEW_ROWS, values_only=True):
            head.append([None if cell is None else str(cell) for cell in row])
        result.append({"name": sheet.title, "headers": head})
    return result


def infer(catalog, fields_by_role):
    layout = {}
    for role, fields in fields_by_role.items():
        candidates = []
        for sheet in catalog:
            for number, headers in enumerate(sheet["headers"], 1):
                fields_map = columns_for(headers, fields)
                if not set(SIGNATURES[role]) <= fields_map.keys():
                    continue
                names = {header_key(value) for value in headers if value is not None}
                if role == "02" and ("orderid" in names or "订单号" in names or "订单id" in names):
                    continue
                if role == REGISTRY["defaults"]["time_field"]["role"] and not (
                        REGISTRY["fields"]["time_field"]["options"].keys() & fields_map.keys()):
                    continue
                if role in REPORTS and len(fields_map) < 2:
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
    return layout


def resolve(catalog, fields_by_role, override=None, read_header=None):
    result = infer(catalog, fields_by_role)
    if override is None:
        return result
    if not isinstance(override, dict) or override.keys() - fields_by_role.keys():
        raise ValueError("工作表映射无效。")
    by_sheet = {sheet["name"]: sheet["headers"] for sheet in catalog}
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
        if (not isinstance(fields, dict) or fields.keys() - set(fields_by_role[role])
                or any(type(index) is not int or not 1 <= index <= len(row_headers)
                       or not row_headers[index - 1] for index in fields.values())):
            raise ValueError(f"{LABELS[role]} 的字段映射有误。")
        if len(set(fields.values())) != len(fields):
            raise ValueError(f"{LABELS[role]} 有多个字段用了同一列。")
        result[role] = {"sheet": sheet, "header": row, "fields": fields}
    return result


def peek_header(book, sheet, row):
    if not isinstance(sheet, str) or sheet not in book.sheetnames or type(row) is not int or not 1 <= row <= 1_048_576:
        raise ValueError("请选择有效的工作表和 Excel 表头行。")
    worksheet = book[sheet]
    worksheet.reset_dimensions()
    cells = next(worksheet.iter_rows(min_row=row, max_row=row, values_only=True), ())
    return [None if cell is None else str(cell) for cell in cells]


def mapped_rows(sheet, item):
    sheet.reset_dimensions()
    columns = item["fields"]
    if not columns:
        return []
    rows = []
    for number, row in enumerate(sheet.iter_rows(min_row=item["header"] + 1, max_col=max(columns.values()),
                                                  values_only=True), item["header"] + 1):
        values = {field: row[index - 1] if index <= len(row) else None for field, index in columns.items()}
        if any(value is not None and value != "" for value in values.values()):
            rows.append((number, values))
    return rows


def canonical_date(value, month_only=False):
    if isinstance(value, (date, datetime)):
        return value.strftime("%Y-%m") if month_only else value.isoformat(sep=" ") if isinstance(value, datetime) else value.isoformat()
    if value is None or value == "":
        return None
    text = unicodedata.normalize("NFKC", str(value)).strip()
    if month_only and re.fullmatch(r"\d{6}", text):
        text = text[:4] + "-" + text[4:]
    text = text.replace("年", "-").replace("月", "-").replace("日", "").replace("/", "-")
    m = re.fullmatch(r"(\d{4})-(\d{1,2})(?:-(\d{1,2})([ T].*)?)?-?", text)
    if not m or (not month_only and not m[3]):
        return text
    try:
        stamp = date(int(m[1]), int(m[2]), int(m[3] or 1)).isoformat()
    except ValueError:
        return text
    return stamp[:7] if month_only else stamp + (m[4] or "")
