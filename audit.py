"""Import workbooks and run built-in and approved metric checks."""

from contextlib import closing
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from hashlib import sha256
import json
from math import isclose, isfinite
import re
import sqlite3

from openpyxl.utils import get_column_letter
import definition_checks
from model_numbers import UNITS, metric_unit
from metric_registry import REGISTRY_FILE, REGISTRY, DEFINITIONS, REPORTS, BUILTINS, active
import workbook_layout as layout
from workbook_reader import excel_path, open_workbook, fast_workbook, plain_workbook, ReaderFallback


FIELDS = REGISTRY["fields"]
METRICS = {key: (m["label"], m["document"], m["report"], m["column"], m["precision"], tuple(m["related"]))
           for key, m in DEFINITIONS.items()}
SOURCES = {role: (source["table"], source["columns"]) for role, source in REGISTRY["sources"].items()}
# Configuration cannot add SQL tables or inject SQL identifiers/types.
if ({name for name, _ in SOURCES.values()} != {"products", "orders", "items", "refunds", "sessions"}
        or any(not field.isidentifier() or kind not in {"TEXT", "INTEGER", "REAL"}
               for _, columns in SOURCES.values() for field, kind in columns.items())):
    raise ValueError("metrics.json 含不支持的源表、字段名或类型。")
DEFAULTS = REGISTRY["defaults"]
ROLE_FIELDS = {**{role: tuple(columns) for role, (_, columns) in SOURCES.items()},
               **REPORTS, "09": layout.DOCUMENT}
DATE_FIELDS = set(REGISTRY["date_fields"])


def encode(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, allow_nan=False)


def fingerprint(value):
    return sha256(encode(value).encode("utf-8")).hexdigest()


def normalize(value):
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, date):
        return value.isoformat()
    return value


def numeric(value):
    if isinstance(value, str):
        text = value.strip().replace(",", "").replace("，", "").lstrip("¥￥").removesuffix("元").strip()
        try:
            number = Decimal(text.rstrip("%"))
            if number.is_finite():
                return float(number / 100 if text.endswith("%") else number)
        except ArithmeticError:
            pass
    return normalize(value)


def numeric_source(field, value, declared_type):
    if field in DATE_FIELDS:
        return layout.canonical_date(value)
    if declared_type != "TEXT":
        return numeric(value)
    if field.endswith("_id") and value is not None:
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value).strip()
    if isinstance(value, str):
        return value.strip()
    return str(value) if value is not None else None


def report_data(book, role, item):
    rows = []
    for index, values in layout.mapped_rows(book[item["sheet"]], item):
        key = values.get(REPORTS[role][0])
        if str(key).strip().casefold() in {"合计", "总计", "小计", "total", "grand total"}:
            continue
        mapped = {}
        for key, value in values.items():
            if key == "月份":
                mapped[key] = layout.canonical_date(value, month_only=True)
            elif key == "品类":
                mapped[key] = str(value).strip() if value is not None else None
            else:
                mapped[key] = numeric(value)
        rows.append((index, mapped))
    return {"name": item["sheet"], "columns": item["fields"], "rows": rows}


def document_name(value):
    known = {"销量", "月份归属", "品类", *(metric[1] for metric in METRICS.values())}
    if not isinstance(value, str):
        return None
    candidates = tuple(m["column"] for m in DEFINITIONS.values())
    canonical = layout.columns_for([value], candidates)
    if value.strip() in known:
        return value.strip()
    aliases = {m["column"]: m["document"] for m in DEFINITIONS.values()}
    return next((aliases.get(key, key) for key in canonical), value.strip())


def load_input(raw_path, mapping=None):
    path = excel_path(raw_path)
    if plain_workbook(path):
        try:
            return read_input(path, mapping, fast_workbook)
        except ReaderFallback:
            pass
    return read_input(path, mapping, open_workbook)


def read_input(path, mapping, reader):
    sources, reports, documents, sheets = {}, {}, {}, []
    with reader(path) as book:
        sheet_names = [sheet.title for sheet in book]
        catalog = layout.available_sheets(book)
        resolved = layout.resolve(catalog, ROLE_FIELDS, mapping, lambda sheet, row: layout.peek_header(book, sheet, row))
        for role, item in sorted(resolved.items()):
            sheet = book[item["sheet"]]
            if role in REPORTS:
                reports[role] = report_data(book, role, item)
                rows = reports[role]["rows"]
            else:
                rows = layout.mapped_rows(sheet, item)
            sheets.append({"name": sheet.title, "rows": len(rows), "role": layout.LABELS[role]})
            if role in SOURCES:
                table, columns = SOURCES[role]
                sources[table] = [
                    [numeric_source(field, row.get(field), kind) for field, kind in columns.items()] for _, row in rows
                ]
            elif role == "09":
                for index, row in rows:
                    key = document_name(row.get(layout.DOCUMENT[0]))
                    if not key:
                        continue
                    columns = item["fields"].values()
                    location = f"{sheet.title}!{get_column_letter(min(columns))}{index}:{get_column_letter(max(columns))}{index}"
                    text = "。".join(str(row[field]) for field in layout.DOCUMENT[1:] if row.get(field))
                    if key in documents:
                        documents[key]["text"] += "。" + text
                        documents[key]["cell"] += "、" + location
                    else:
                        documents[key] = {"cell": location, "text": text}
    report_months = [row.get("月份") for _, row in reports.get("07", {}).get("rows", [])]
    valid_months = {str(month) for month in report_months if valid_month(month)}
    if not valid_months:
        for role, names in (("03", ("下单时间", "支付时间")), ("06", ("会话时间",))):
            table, columns = SOURCES[role]
            for field in names:
                position = list(columns).index(field)
                valid_months.update(value[:7] for row in sources.get(table, []) if
                                    isinstance(value := row[position], str) and valid_month(value[:7]))
    return {
        "name": path.name, "path": str(path.resolve()), "sources": sources, "reports": reports,
        "documents": documents, "sheets": sheets, "months": sorted(valid_months),
        "layout": resolved, "catalog": catalog, "sheet_names": sheet_names,
        "source_hash": fingerprint(sources),
    }


def valid_month(value):
    return bool(re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", str(value)))


def read_header(raw_path, sheet, row):
    with open_workbook(excel_path(raw_path)) as book:
        return layout.peek_header(book, sheet, row)


def load_baseline(raw_path, workbook, rules):
    """Use only the selected report tabs, with the current workbook's source and period."""
    path = excel_path(raw_path)
    wanted = {}
    for metric in rules:
        if metric not in METRICS:
            raise ValueError("选择了不支持的指标。")
        _, _, prefix, column, _, _ = METRICS[metric]
        wanted.setdefault(prefix, set()).add(column)
    reports = {}
    with open_workbook(path) as book:
        found = layout.infer(layout.available_sheets(book), REPORTS)
        for prefix, columns in wanted.items():
            if prefix not in found:
                raise ValueError(f"基线 Excel 无法唯一识别{layout.LABELS[prefix]}，请核对工作表和表头。")
            key = REPORTS[prefix][0]
            report = report_data(book, prefix, found[prefix])
            require_fields(report["name"], report["columns"], {*columns, key})
            if prefix == "07":
                months = {str(row.get(key)) for _, row in report["rows"]}
                if months != set(workbook["months"]):
                    expected = "、".join(workbook["months"])
                    raise ValueError(f"基线月报的月份必须与当前工作簿一致（{expected}）。")
            reports[prefix] = report
    return {**workbook, "name": path.name, "reports": reports}


def require_fields(sheet, headers, needed):
    missing = set(needed) - set(headers)
    if missing:
        raise ValueError(f"{sheet} 缺少字段 {'、'.join(sorted(missing))}。")


def evidence(workbook, metric):
    _, document, _, _, _, extra = METRICS[metric]
    if metric not in BUILTINS:
        spec = DEFINITIONS[metric]
        return {document: {"cell": "人工审核 · 本地基准", "text": spec["description"] + " · SQL " + fingerprint(spec["sql"])[:12]}}
    return {key: workbook["documents"][key] for key in (document, *extra) if key in workbook["documents"]}


def has_columns(workbook, required):
    return all(fields_present(workbook, role, fields) for role, fields in required.items())


def proposals(workbook):
    text = {key: row["text"] for key, row in workbook["documents"].items()}
    defaults = {}
    for key, setting in DEFAULTS.items():
        if not isinstance(setting, dict):
            defaults[key] = setting
        elif key == "time_field":
            defaults[key] = next((field for field in FIELDS[key]["options"]
                                  if fields_present(workbook, setting["role"], [field])), None)
        elif key in ("states", "success"):
            table, columns = SOURCES[setting["role"]]
            index = list(columns).index(setting["column"])
            values = sorted({str(row[index]) for row in workbook["sources"].get(table, []) if row[index]})
            document = text.get(setting["document"], "")
            matches = [v for v in values if v in document and
                       any(word in v.casefold() for word in setting.get("keywords", [""]))]
            choices = matches or [v for v in values if v.casefold() in setting["fallback"]]
            defaults[key] = choices if FIELDS[key]["type"] == "list" else next(iter(choices), None)
        elif key == "category_source":
            defaults[key] = next((name for name, required in setting.items()
                                  if has_columns(workbook, required)), None)
        elif "present" in setting:
            defaults[key] = has_columns(workbook, setting["present"])
    draft = {}
    for metric, spec in DEFINITIONS.items():
        rule = draft[metric] = {}
        found = definition_checks.extract(metric, evidence(workbook, metric), spec["document"])
        for field in spec["rule_fields"]:
            item = found[field]
            if item["state"] != "未识别":
                rule[field] = item["value"]
            elif field in defaults:
                rule[field] = defaults[field]
            else:
                setting = DEFAULTS[field]
                rule[field] = setting["value"] if setting["contains"] in text.get(spec["document"], "") else None
    return draft


def validate_rules(metric, rule):
    if not isinstance(rule, dict) or rule.keys() != set(DEFINITIONS[metric]["rule_fields"]):
        raise ValueError(f"{METRICS[metric][0]} 的口径字段不完整。")
    for key, value in rule.items():
        field = FIELDS[key]
        if field["type"] == "boolean":
            valid = type(value) is bool and value == field.get("must_be", value)
        elif field["type"] == "list":
            valid = isinstance(value, list) and value and all(isinstance(v, str) and v.strip() for v in value)
        else:
            valid = isinstance(value, str) and value.strip() and (
                "options" not in field or value in field["options"])
        # This field is interpolated as an identifier by compile_query.
        if key == "time_field" and valid:
            valid = value in SOURCES[DEFAULTS[key]["role"]][1] and value in DATE_FIELDS
        if not valid:
            raise ValueError(f"请确认{field['label']}的取值。")


def quote(value):
    return "'" + value.replace("'", "''") + "'"


def compile_query(metric, rule, months, additional_success=(), *, detail=False):
    validate_rules(metric, rule)
    if metric not in BUILTINS:
        if detail:
            raise ValueError("自定义指标没有逐笔查询。")
        return DEFINITIONS[metric]["sql"]
    date_list = ", ".join(map(quote, months))
    if metric == "conversion":
        identity = "DISTINCT session_id" if rule["deduplicate"] else "session_id"
        success = ", ".join(map(quote, [rule["success"], *additional_success]))
        numerator = ("DISTINCT " if rule["deduplicate"] else "") + f"CASE WHEN 会话结果 IN ({success}) THEN session_id END"
        if detail:
            return f"""SELECT substr(会话时间, 1, 7) AS bucket, session_id AS entity,
       1.0 * COUNT({numerator}) / SUM(COUNT({identity})) OVER (PARTITION BY substr(会话时间, 1, 7)) AS value
FROM sessions WHERE substr(会话时间, 1, 7) IN ({date_list})
GROUP BY bucket, session_id"""
        return f"""SELECT substr(会话时间, 1, 7) AS bucket,
       1.0 * COUNT({numerator}) / NULLIF(COUNT({identity}), 0) AS value
FROM sessions WHERE substr(会话时间, 1, 7) IN ({date_list})
GROUP BY bucket"""
    ordering = "ROW_NUMBER() OVER (PARTITION BY order_id ORDER BY rowid) AS rn"
    pick = f"SELECT * FROM (SELECT *, {ordering} FROM orders) WHERE rn = 1" if rule["deduplicate"] else "SELECT * FROM orders"
    states = ", ".join(map(quote, rule["states"]))
    cte = f"""WITH eligible AS (
    SELECT *, substr("{rule['time_field']}", 1, 7) AS month
    FROM ({pick})
    WHERE 订单状态 IN ({states}) AND substr("{rule['time_field']}", 1, 7) IN ({date_list})
)"""
    if metric == "orders":
        if detail:
            return cte + "\nSELECT month AS bucket, order_id AS entity, COUNT(*) AS value FROM eligible GROUP BY month, order_id"
        return cte + "\nSELECT month AS bucket, COUNT(*) AS value FROM eligible GROUP BY month"
    entity = "o.order_id AS entity, " if detail else ""
    grouping = ", o.order_id" if detail else ""
    if metric == "units":
        category = 'p.品类' if rule["category_source"] == "products" else 'i.品类'
        product_join = "LEFT JOIN products p ON p.product_id = i.product_id" if rule["category_source"] == "products" else ""
        return cte + f"""
SELECT COALESCE({category}, '未映射品类') AS bucket, {entity}SUM(i.数量) AS value
FROM items i JOIN eligible o ON o.order_id = i.order_id
{product_join}
GROUP BY bucket{grouping}"""
    amount = "商品金额" + (" - 优惠金额" if rule["deduct_discount"] else "")
    if rule["include_shipping"]:
        amount += " + 运费"
    if rule["refund_cutoff"] != "none":
        cutoff = " AND date(r.退款时间) < date(o.month || '-01', '+1 month')" if rule["refund_cutoff"] == "month_end" else ""
        amount += f" - COALESCE((SELECT SUM(r.退款金额) FROM refunds r WHERE r.order_id = o.order_id{cutoff}), 0)"
    return cte + f"\nSELECT month AS bucket, {entity}SUM({amount}) AS value FROM eligible o GROUP BY month{grouping}"


def make_db(workbook):
    db = sqlite3.connect(":memory:")
    try:
        for table, columns in SOURCES.values():
            definition = ", ".join(f'"{field}" {kind}' for field, kind in columns.items())
            db.execute(f"CREATE TABLE {table} ({definition})")
            marks = ", ".join("?" for _ in columns)
            db.executemany(f"INSERT INTO {table} VALUES ({marks})", workbook["sources"].get(table, []))
        db.execute("CREATE TABLE audit_periods (month TEXT PRIMARY KEY)")
        db.executemany("INSERT INTO audit_periods VALUES (?)", [(month,) for month in workbook["months"]])
        # Build after bulk loading. Duplicate keys must remain available to the risk checks.
        db.execute("CREATE INDEX idx_products_product_id ON products(product_id)")
        db.execute("CREATE INDEX idx_items_order_id ON items(order_id)")
        db.execute("CREATE INDEX idx_items_product_id ON items(product_id)")
        db.execute("CREATE INDEX idx_orders_order_id ON orders(order_id)")
        db.commit()
        db.execute("PRAGMA query_only = ON")
        return db
    except BaseException:
        db.close()
        raise


def query(db, sql, *, reads=None):
    permitted_tables = {"audit_periods", *(table for table, _ in SOURCES.values())}
    permitted_functions = {
        "abs", "avg", "cast", "coalesce", "count", "date", "datetime", "ifnull", "julianday",
        "lower", "max", "min", "nullif", "round", "row_number", "strftime", "substr",
        "substring", "sum", "trim", "upper",
    }

    def authorize(action, first, second, *_):
        if reads is not None and action == sqlite3.SQLITE_READ:
            reads.setdefault(first, set()).add(second)
        allowed = (
            action == sqlite3.SQLITE_SELECT
            or (action == sqlite3.SQLITE_READ and first in permitted_tables)
            or (action == sqlite3.SQLITE_FUNCTION and second in permitted_functions)
        )
        return sqlite3.SQLITE_OK if allowed else sqlite3.SQLITE_DENY

    budget = 20_000

    def progress():
        nonlocal budget
        budget -= 1
        return int(budget <= 0)

    db.set_authorizer(authorize)
    db.set_progress_handler(progress, 1000)
    try:
        cursor = db.execute(sql)
        if cursor.description is None or [column[0] for column in cursor.description] != ["bucket", "value"]:
            raise ValueError("查询必须返回 bucket 和 value 两列。")
        result = {}
        for key, value in cursor:
            if key is None or str(key) in result or len(result) >= 10_000:
                raise ValueError("校验 SQL 返回了空键、重复键或过多分组。")
            if value is not None and (type(value) not in (int, float) or not Decimal(str(value)).is_finite()):
                raise ValueError("校验 SQL 的 value 必须是有限数字或空值。")
            result[str(key)] = value
        return result
    finally:
        db.set_authorizer(None)
        db.set_progress_handler(None, 0)


def report_values(workbook, metric):
    _, _, prefix, column, _, _ = METRICS[metric]
    key_field = DEFINITIONS[metric]["grain"]
    values, duplicates, cells = {}, set(), {}
    report = workbook["reports"].get(prefix)
    if report is None or not {column, key_field} <= report["columns"].keys():
        raise ValueError(f"请在工作表映射中提供{layout.LABELS[prefix]}的「{key_field}」和「{column}」。")
    letter = get_column_letter(report["columns"][column])
    for index, row in report["rows"]:
        key = str(row.get(key_field) or "").strip()
        if not key:
            raise ValueError(f"{report['name']} 第 {index} 行缺少 {key_field}。")
        if prefix == "07" and not valid_month(key):
            raise ValueError(f"{report['name']} 第 {index} 行的月份无法识别。请使用日期或 YYYY-MM。")
        if key in values:
            duplicates.add(key)
        values[key] = row.get(column)
        cells.setdefault(key, []).append(f"{report['name']}!{letter}{index}")
    return values, duplicates, cells


def metric_snapshot(key, result, thresholds):
    # The run already retains the evaluated rules, evidence and executed SQL.
    spec = DEFINITIONS[key]
    sql = result.get("sql") or spec.get("sql")
    definition = {name: spec[name] for name in (
        "label", "grain", "column", "precision", "excel_format", "next_check", "evidence_hint",
        "description", "review", "rule_fields", "report"
    ) if name in spec}
    definition.update(
        key=key, unit=metric_unit(key, spec),
        tolerance={k: str(v) for k, v in thresholds["tolerance"].items()},
        materiality=str(thresholds["materiality"]), sql_hash=fingerprint(sql) if sql else None,
    )
    if sql and "sql" not in result:
        definition["approved_sql"] = sql
    return {**definition, "version": fingerprint(definition)}


def run_definitions(run):
    """Use frozen display metadata without registering old metrics for new audits."""
    if "metric_snapshot" in run:
        return {item["key"]: item for item in run["metric_snapshot"]}
    # Pre-snapshot history: custom metrics had fixed precision and the label in evidence.
    definitions = {}
    for key in run.get("rules", run["metrics"]):
        result = run["metrics"].get(key, {})
        if key in BUILTINS:
            spec = DEFINITIONS[key]
            definitions[key] = {name: spec[name] for name in
                                ("label", "precision", "excel_format", "next_check", "evidence_hint")}
        else:
            hint = "核对已审核的本地 SQL 与报表口径"
            definitions[key] = {"label": next(iter(result.get("evidence", {})), key),
                                "precision": 6, "excel_format": "#,##0.######", "next_check": hint,
                                "evidence_hint": "检查本地基准 SQL 和源表映射"}
        definitions[key].update(key=key, legacy=True, unit=UNITS.get(key, ""))
    return definitions


def metric_thresholds():
    with REGISTRY_FILE.open(encoding="utf-8-sig") as source:
        registry = json.load(source, parse_float=Decimal, parse_int=Decimal)
    metrics = registry.get("metrics") if isinstance(registry, dict) else None
    metrics = active(metrics)
    if metrics.keys() != METRICS.keys():
        raise ValueError("metrics.json 的指标必须与工作台一致。")
    config = {key: {"tolerance": m.get("tolerance"), "materiality": m.get("materiality")}
              for key, m in metrics.items()}
    for metric, settings in config.items():
        tolerance = settings["tolerance"]
        if (not isinstance(tolerance, dict) or tolerance.keys() != {"absolute", "relative"}
                or any(not isinstance(n, Decimal) or not n.is_finite() or n < 0
                       for n in (*tolerance.values(), settings["materiality"]))):
            raise ValueError(f"请检查 metrics.json 中 {metric} 的绝对容差、相对容差和重要性阈值，均须为非负数。")
    return config


def compare(expected, actual, precision, duplicates=(), required=(), *, tolerance=None, materiality=0):
    result = []
    tolerance = tolerance or {"absolute": 0, "relative": 0}
    absolute, relative = Decimal(str(tolerance["absolute"])), Decimal(str(tolerance["relative"]))
    materiality = Decimal(str(materiality))
    quantum = Decimal(1).scaleb(-precision)
    for key in sorted(set(expected) | set(actual) | set(required)):
        left, right = expected.get(key), actual.get(key)
        difference = None
        if key in duplicates:
            status = "报表分组键重复"
            right = None
        elif key not in actual:
            status = "报表缺行"
        elif key not in expected:
            status = "重算缺行"
        elif left is None or right is None:
            status = "数值为空"
        else:
            try:
                a, b = Decimal(str(left)), Decimal(str(right))
                if not a.is_finite() or not b.is_finite():
                    raise ValueError
                if precision == 0:
                    if a != a.to_integral_value() or b != b.to_integral_value():
                        raise ValueError
                else:
                    a, b = (n.quantize(quantum, rounding=ROUND_HALF_UP) for n in (a, b))
                difference = format(b - a, "f")
                status = "通过" if a == b else "数值偏差"
            except (ArithmeticError, ValueError):
                status = "数值格式错误"
        if status == "数值偏差":
            delta = abs(Decimal(difference))
            within = delta <= absolute or delta <= abs(a) * relative
            severity = "提示" if within or delta < materiality else "重要"
        else:
            severity = "正常" if status == "通过" else "阻断"
        result.append({"bucket": key, "expected": left, "reported": right, "difference": difference,
                       "status": status, "severity": severity})
    return result


def fields_present(workbook, role, fields):
    return set(fields) <= workbook["layout"].get(role, {}).get("fields", {}).keys()


def source_value_problem(workbook, specs, rule):
    eligible = set()
    for role, fields in specs.items():
        table, columns = SOURCES[role]
        names = list(columns)
        id_index = names.index("order_id") if "order_id" in columns else None
        positions = [(names.index(field), field, columns[field] != "TEXT", field in DATE_FIELDS) for field in fields]
        state_index = names.index("订单状态") if role == "03" and "states" in rule else None
        for row in workbook["sources"].get(table, []):
            if state_index is not None:
                state = row[state_index]
                if not state:
                    return "订单主表存在空的订单状态，无法判定是否应纳入统计。"
                if state not in rule["states"]:
                    continue
                eligible.add(row[id_index])
            if "states" in rule and role in {"04", "05"} and row[id_index] not in eligible:
                continue
            for index, field, numeric_field, date_field in positions:
                value = row[index]
                if value is None or (isinstance(value, str) and not value.strip()):
                    return f"{layout.LABELS[role]}的「{field}」存在影响计算的空值。"
                if numeric_field and type(value) is not int and (type(value) is not float or not isfinite(value)):
                    return f"{layout.LABELS[role]}的「{field}」存在无法识别的数字。"
                if date_field:
                    try:
                        date.fromisoformat(value[:10])
                    except (TypeError, ValueError):
                        return f"{layout.LABELS[role]}的「{field}」存在无法识别的日期。"
    return None


def data_risks(db, workbook):
    checks = (
        ("订单号重复", "SELECT COUNT(*) FROM (SELECT order_id FROM orders GROUP BY order_id HAVING COUNT(*) > 1)"),
        ("同一订单存在不同取数值", """SELECT COUNT(*) FROM (
            SELECT order_id FROM (SELECT DISTINCT * FROM orders) GROUP BY order_id HAVING COUNT(*) > 1)"""),
        ("商品 ID 重复", "SELECT COUNT(*) FROM (SELECT product_id FROM products GROUP BY product_id HAVING COUNT(*) > 1)"),
        ("明细未找到标准品类", """SELECT COUNT(*) FROM items i WHERE NOT EXISTS (
            SELECT 1 FROM products p WHERE p.product_id = i.product_id AND p.品类 IS NOT NULL)"""),
        ("明细品类与商品表不一致", """SELECT COUNT(*) FROM items i
            WHERE EXISTS (SELECT 1 FROM products p WHERE p.product_id = i.product_id AND p.品类 <> i.品类)"""),
        ("订单商品金额与明细合计不符", """SELECT COUNT(*) FROM (
            SELECT DISTINCT order_id, 商品金额 FROM orders) o
            LEFT JOIN (SELECT order_id, SUM(行金额) AS total FROM items GROUP BY order_id) i USING (order_id)
            WHERE ABS(o.商品金额 - COALESCE(i.total, 0)) > 0.01"""),
    )
    fields = (
        {"03": ("order_id",)}, {"03": ("order_id",)}, {"02": ("product_id",)},
        {"04": ("product_id",), "02": ("product_id", "品类")},
        {"04": ("product_id", "品类"), "02": ("product_id", "品类")},
        {"03": ("order_id", "商品金额"), "04": ("order_id", "行金额")},
    )
    return [
        {"title": title, "count": count, "sql": sql}
        for (title, sql), spec in zip(checks, fields)
        if all(fields_present(workbook, role, required) for role, required in spec.items())
        and (count := db.execute(sql).fetchone()[0])
    ]


def source_requirements(workbook, metric, rule):
    configured = rule is not None
    rule = rule or {}
    definition = DEFINITIONS[metric]
    specs = {role: list(fields) for role, fields in definition["required"].items()}
    if "time_field" in definition["rule_fields"]:
        role = DEFAULTS["time_field"]["role"]
        options = FIELDS["time_field"]["options"]
        if date := rule.get("time_field"):
            specs[role].append(date)
        elif not any(fields_present(workbook, role, [field]) for field in options):
            return f"{layout.LABELS[role]}缺少{'或'.join(options)}。"
    for key, choices in definition.get("conditional_required", {}).items():
        choice = str(rule.get(key)).lower()
        if not configured and key == "category_source":
            # Readiness needs the join key on both sides. The proposal only checks the lookup table.
            choice = next((name for name, required in choices.items() if has_columns(workbook, required)),
                          next(reversed(choices)))
        for role, fields in choices.get(choice, {}).items():
            specs.setdefault(role, []).extend(fields)
    for role, fields in specs.items():
        present = workbook["layout"].get(role, {}).get("fields", {})
        if not present:
            return f"缺少{layout.LABELS[role]}，可在工作表映射中指定。"
        if missing := [field for field in fields if field not in present]:
            return f"{layout.LABELS[role]}缺少 { '、'.join(missing) }。"
        table = SOURCES[role][0]
        if not workbook["sources"].get(table) and not REGISTRY["sources"][role].get("allow_empty"):
            return f"{layout.LABELS[role]}没有数据行。"
    if not workbook["months"]:
        return "没有识别到有效的报表月份或明细日期。"
    return source_value_problem(workbook, specs, rule) if configured else None


def report_requirements(workbook, metric):
    _, _, prefix, column, _, _ = METRICS[metric]
    key = REPORTS[prefix][0]
    return None if {key, column} <= workbook["reports"].get(prefix, {}).get("columns", {}).keys() else (
        f"{layout.LABELS[prefix]}缺少「{key}」或「{column}」，无法与 Excel 报表对账。"
    )


def workbook_readiness(workbook):
    return {metric: {"source": source_requirements(workbook, metric, None),
                     "report": report_requirements(workbook, metric)} for metric in METRICS}


def document_hash(workbook):
    if workbook["documents"]:
        # Keep old confirmations available when the source text has not changed.
        return fingerprint({key: row["text"] for key, row in workbook["documents"].items()})
    return fingerprint({"path": workbook["path"], "layout": workbook["layout"]})


def possible_causes(db, workbook, metric, rule, months, actual, rows, detail_trials=None):
    precision = METRICS[metric][4]
    deviations = {row["bucket"]: row for row in rows if row["status"] in {"数值偏差", "重算缺行"}}
    findings = []
    leads = []
    for candidate in DEFINITIONS[metric]["candidates"]:
        title, changes, additional_success = candidate["title"], candidate["changes"], candidate["additional_success"]
        alternative = {**rule, **changes}
        if (alternative == rule and not additional_success) or source_requirements(workbook, metric, alternative):
            continue
        sql = compile_query(metric, alternative, months, additional_success)
        trials = [row for row in compare(query(db, sql), actual, precision) if row["bucket"] in deviations]
        if detail_trials is not None:
            for trial in trials:
                bucket = trial["bucket"]
                if trial["difference"] is None:
                    continue
                previous = deviations[bucket]["difference"]
                residual = abs(Decimal(trial["difference"]))
                if previous is None or residual < abs(Decimal(previous)):
                    if bucket not in detail_trials or residual < abs(Decimal(detail_trials[bucket][3])):
                        detail_trials[bucket] = (title, alternative, additional_success, trial["difference"])
        matched = [row["bucket"] for row in trials if row["status"] == "通过"]
        if matched:
            findings.append({"title": title, "matched": matched, "sql": sql})
            continue
        distances = [
            (row["bucket"], abs(Decimal(deviations[row["bucket"]]["difference"])), abs(Decimal(row["difference"])))
            for row in trials if row["difference"] is not None and deviations[row["bucket"]]["difference"] is not None
        ]
        closer = [bucket for bucket, before, after in distances if after < before]
        reduction = sum((before - after for _, before, after in distances), Decimal(0))
        if len(closer) >= 2 and reduction > 0:
            leads.append((len(closer), reduction, {"title": title, "closer": closer, "tested": len(distances), "sql": sql}))
    exact = {bucket for finding in findings for bucket in finding["matched"]}
    leads = [lead for lead in leads if set(lead[2]["closer"]) - exact]
    if leads:
        findings.append(max(leads, key=lambda lead: lead[:2])[2])
    return findings


def category_alias_evidence(db, rows):
    """Show actual source mappings for report buckets absent from the standard dimension."""
    groups = {row["bucket"] for row in rows if row["status"] == "重算缺行"}
    if not groups:
        return None
    sql = """SELECT i.品类 AS 明细品类, p.品类 AS 标准品类, COUNT(*) AS 明细行数
FROM items i JOIN products p USING (product_id)
WHERE i.品类 <> p.品类
GROUP BY i.品类, p.品类 ORDER BY i.品类, p.品类"""
    links = [{"alias": alias, "standard": standard, "rows": count}
             for alias, standard, count in db.execute(sql) if alias in groups]
    return {"links": links, "sql": sql} if links else None


def codex_prompt(months, rules=None):
    metrics = rules if rules is not None else METRICS
    selected = "、".join(METRICS[key][0] for key in METRICS if key in metrics)
    reference = "、".join(months)
    constraints = ""
    if rules:
        constraints = "\n以下是当前看板使用的已确认口径。只在这些规则与我的业务一致时复用，否则先把差异交给我确认。\n" + encode(rules) + "\n"
    for key in metrics:
        if key not in BUILTINS:
            spec = DEFINITIONS[key]
            constraints += f"\n自定义指标「{spec['label']}」按{spec['grain']}分组，在 {spec['report']} 报表使用列「{spec['column']}」。口径为{spec['description']}\n"
    return f"""请用我附上的业务源数据、指标口径文档和业务报表，制作一份可导入「指标口径稽核」看板的基线 Excel。

当前选择的指标为 {selected}。当前看板的月份为 {reference}。用于其他业务时，以实际对账工作簿的指标、日期、分组、单位和精度为准。
{constraints}
1. 先读我提供的材料，对齐主键、维度、统计期间、时间字段、去重、过滤条件和单位。把材料里的叙述当作业务证据。对缺失或冲突的口径向我确认。
2. 若我指定了已审批的历史报表作为基线，保留该快照的值和取数时点。若我需要制作一份用于验收的正确基线，请用已确认口径从底层明细独立计算。不要直接照抄待核验报表的值来充当正确基线。
3. 另存为一个 .xlsx，可以只有下列报表工作表。表头放在第一行，指标按所选范围保留。
   - 07_月度基线，列名使用「月份」「GMV(元)」「有效订单数」「下单转化率」。月份用 YYYY-MM 文本，每月一行，月份集合与当前对账工作簿完全相同。金额单位为元，转化率保存为 0–1 小数，订单数用整数。
   - 08_品类基线，列名使用「品类」「销量(件)」。使用业务确认的品类键，每个品类一行，销量用整数。
4. 如源业务的指标与上述列不等价，请指出无法映射之处，说明需要新增的列映射和校验口径，等待我确认后再修改应用。请保留业务指标原意。
5. 交付前检查重复键、缺行和单位，并抽查至少一个月份和品类（如适用）。交付 .xlsx 的完整路径，以及口径说明和复算 SQL。我会把路径粘贴到看板的「使用自选 Excel 基线」。请勿改动源文件。"""


def row_reason(row, result):
    status = row["status"]
    if status == "通过":
        return ""
    if status != "数值偏差":
        return {
            "报表缺行": "重算存在该分组，报表缺少对应行。",
            "重算缺行": "报表存在该分组，按已确认口径重算后没有对应行。",
            "报表分组键重复": "多条报表行使用同一分组键，无法确定采用哪个值。",
            "数值为空": "报表值或重算值为空，需要检查源值或分母。",
            "数值格式错误": "该分组的值不符合指标的数字格式或整数精度。",
        }.get(status, status)
    override = result["overrides"].get(row["bucket"])
    if override:
        return f"模拟报表单元值由 {override['before']} 改为 {override['after']}。"
    changed = {item["field"] for item in result["conflict"]}
    if "include_shipping" in changed:
        return "模拟报表 SQL 与已确认口径对运费的处理不同。"
    if "deduplicate" in changed:
        return "模拟报表 SQL 与已确认口径对会话去重的处理不同。"
    candidates = [item["title"] for item in result.get("hypotheses", []) if row["bucket"] in item.get("matched", [])]
    if candidates:
        return "可能原因：" + "、".join(candidates) + "。复现 SQL 得到了相同的报表值，实际取数逻辑待确认。"
    return "报表值与确认口径重算值有差异。现有证据未复现具体原因，需核对生成报表的 SQL、筛选条件及数据时点。"


MAX_DETAIL_BYTES = 256 * 1024
MAX_DETAIL_ROWS = 1500


def detail_query(db, metric, base, candidate, top_n):
    # Rank after netting the two sides by ID. Keep query()'s exact two-column contract.
    components = base
    if candidate:
        components = f"""SELECT bucket, entity, -value AS value FROM ({base})
UNION ALL SELECT bucket, entity, value FROM ({candidate})"""
    amount = "ROUND(SUM(value), 2)" if metric == "gmv" else "SUM(value)"
    sql = f"""WITH net AS (
    SELECT bucket, entity, {amount} AS amount FROM ({components})
    GROUP BY bucket, entity HAVING {amount} <> 0
), ranked AS (
    SELECT bucket, entity, amount,
           ROW_NUMBER() OVER (PARTITION BY bucket ORDER BY ABS(amount) DESC, entity) AS position
    FROM net
)
SELECT bucket || X'1F' || entity AS bucket, amount AS value FROM ranked
WHERE position <= {top_n:d} ORDER BY ranked.bucket, position"""
    groups = {}
    for key, value in query(db, sql).items():
        bucket, entity = key.split("\x1f")
        groups.setdefault(bucket, []).append({"id": entity, "value": value})
    return groups


def add_drilldowns(db, metric, rule, months, result, trials, top_n, budget):
    local = result["sql"] == compile_query(metric, rule, months)
    base = compile_query(metric, rule, months, detail=True)
    cache = {}
    for row in result["rows"]:
        if row["status"] not in {"数值偏差", "重算缺行", "报表缺行"}:
            continue
        bucket = row["bucket"]
        trial = trials.get(bucket)
        items = []
        measure = "重算构成"
        if not local:
            note = "自定义 SQL 无法可靠拆分到明细。"
        elif bucket in result["overrides"]:
            note = "模拟报表直接改值，无对应的订单变动。"
        elif row.get("unit_warning"):
            note = "请先核对转化率的量纲。"
        elif trial or row["expected"] is not None:
            title = None
            if trial:
                title, alternative, extra, residual = trial
                measure = "试算减重算" if row["expected"] is not None else "试算构成"
                kind = "已确认" if result["actual_sql"] else "可复现" if not Decimal(residual) else "分组试算"
                note = f"{kind} · {title}。报表减完整试算为 {residual}。"
            else:
                note = "仅展示重算构成，缺少可归因的报表明细。"
            if title not in cache:
                try:
                    candidate = compile_query(metric, alternative, months, extra, detail=True) if trial else None
                    cache[title] = detail_query(db, metric, base, candidate, top_n)
                except (sqlite3.Error, ValueError):
                    cache[title] = None
            if cache[title] is None:
                note = "明细查询失败或超出只读查询限制。"
            else:
                items = cache[title].get(bucket, [])
        else:
            note = "该分组没有可用的重算明细。"
        if len(items) > budget["rows"]:
            result["drilldown_limited"] = True
            return
        detail = {"note": note, "items": items, "measure": measure}
        size = len(encode({"drilldown": detail}).encode("utf-8"))
        if size > budget["bytes"]:
            result["drilldown_limited"] = True
            return
        row["drilldown"] = detail
        budget["bytes"] -= size
        budget["rows"] -= len(items)


def check_sql(db, sql, expected, precision, actual=None, duplicates=()):
    """Compare in the same read-only database and keep bounded examples for known groups."""
    result = {"fingerprint": fingerprint(sql)[:12]}
    try:
        output = query(db, sql)
    except (sqlite3.Error, ValueError) as error:
        # SQLite diagnostics may quote the submitted query.
        message = str(error) if actual is None else "请检查业务 SQL 语法、沙箱限制与返回列。"
        return {**result, "error": message}, None
    if not output or not expected:
        return {**result, "error": "查询或重算没有返回分组，无法判定一致性。"}, None
    known = set(expected) | set(actual or {})
    issues = {}
    for name, other in (("rule", expected), ("report", actual)):
        if other is None:
            continue
        rows = compare(other, output, precision, duplicates if name == "report" else ())
        wrong = [r for r in rows if r["status"] != "通过"]
        result[name] = {"total": len(rows), "different": len(wrong),
                        "examples": [row["bucket"][:100] for row in wrong if row["bucket"] in known][:5]}
        if actual is not None:
            for row in wrong:
                bucket = row["bucket"]
                if bucket in known and (len(issues) < 20 or bucket in issues):
                    explanation = {"报表缺行": "SQL 缺组", "重算缺行": "重算缺组" if name == "rule" else "报表缺组"}
                    issues.setdefault(bucket, {})[name] = explanation.get(row["status"], row["status"])
    if actual is not None:
        result["examples"] = [{"bucket": key, "sql": output.get(key), "expected": expected.get(key),
                               "reported": actual.get(key) if key not in duplicates else None,
                               "rule_check": status.get("rule", "通过" if key in expected else "均缺组"),
                               "report_check": status.get("report", "通过" if key in actual else "均缺组")}
                              for key, status in issues.items()]
    return result, output


def run_audit(workbook, rules, mode, sql_generator=None, reference=None, *, top_n=20, report_sql=None):
    if mode not in {"excel", "simulation_base", "simulation_changed", "custom_base"} or rules.keys() - METRICS.keys():
        raise ValueError("校验模式或指标有误。")
    if not rules:
        raise ValueError("至少确认一项口径后才可执行。")
    if report_sql is None:
        report_sql = {}
    if (not isinstance(report_sql, dict) or report_sql.keys() - rules.keys() or (report_sql and mode != "excel")
            or any(not isinstance(s, str) or not s.strip() or len(s) > 15000 for s in report_sql.values())):
        raise ValueError("报表 SQL 仅适用于已选择的 Excel 指标，每项限 15,000 字。")
    if type(top_n) is not int or not 1 <= top_n <= 50:
        raise ValueError("每组下钻条数必须是 1–50 的整数。")
    # Reserve space for a possible drilldown_limited flag on each metric.
    budget = {"bytes": MAX_DETAIL_BYTES - 32 * len(METRICS), "rows": MAX_DETAIL_ROWS}
    thresholds = metric_thresholds()
    results = {}
    with closing(make_db(workbook)) as db:
        risks = data_risks(db, workbook)
        risk_titles = {risk["title"] for risk in risks}
        for metric, (_, _, _, _, precision, _) in METRICS.items():
            proof = evidence(workbook, metric)
            if metric not in rules:
                results[metric] = {"evidence": proof, "blocked": source_requirements(workbook, metric, None) or "待确认口径"}
                continue
            rule = rules[metric]
            try:
                validate_rules(metric, rule)
            except ValueError as error:
                results[metric] = {"evidence": proof, "blocked": str(error)}
                continue
            blocked = source_requirements(workbook, metric, rule)
            if not blocked and mode in {"excel", "custom_base"}:
                blocked = report_requirements(workbook, metric)
            if blocked:
                results[metric] = {"evidence": proof, "blocked": blocked}
                continue
            if "03" in DEFINITIONS[metric]["required"] and "同一订单存在不同取数值" in risk_titles:
                results[metric] = {"evidence": proof, "blocked": "订单号重复且取数值相互冲突"}
                continue
            if ("商品 ID 重复" in risk_titles and (
                    (metric == "units" and rule["category_source"] == "products")
                    or (metric not in BUILTINS and "02" in DEFINITIONS[metric]["required"]))):
                results[metric] = {"evidence": proof, "blocked": "商品 ID 重复，无法唯一映射品类"}
                continue
            sql = compile_query(metric, rule, workbook["months"])
            checks = {}
            expected = None
            actual_sql, conflict, overrides = None, [], {}
            detail_trials = {}
            try:
                if reference is not None:
                    verified = reference["metrics"][metric]
                    if "rows" not in verified:
                        results[metric] = {"evidence": proof, "blocked": "当前报表的同一校验没有产出，无法建立可比基线"}
                        continue
                    sql = verified["sql"]
                elif metric in BUILTINS and sql_generator and mode == "excel":
                    expected = query(db, sql)
                    try:
                        generated = sql_generator(metric, rule)
                        check, output = check_sql(db, generated, expected, precision)
                        if not check.get("error") and check["rule"]["different"] == 0:
                            sql = generated
                            expected = output
                    except ValueError as error:
                        check = {"error": str(error)}
                    checks["model"] = check
                if expected is None:
                    expected = query(db, sql)
                if mode in {"excel", "custom_base"}:
                    actual, duplicates, cells = report_values(workbook, metric)
                    if metric in report_sql:
                        checks["business"], _ = check_sql(db, report_sql[metric], expected, precision, actual, duplicates)
                else:
                    simulated = dict(rule)
                    if mode == "simulation_changed":
                        if metric == "gmv" and fields_present(workbook, "03", ["运费"]):
                            simulated["include_shipping"] = not rule["include_shipping"]
                        if metric == "conversion":
                            simulated["deduplicate"] = not rule["deduplicate"]
                    actual_sql = compile_query(metric, simulated, workbook["months"])
                    actual = query(db, actual_sql)
                    conflict = [
                        {"field": key, "expected": rule[key], "reported": simulated[key]}
                        for key in rule if rule[key] != simulated[key]
                    ]
                    if mode == "simulation_changed" and metric == "units" and actual:
                        key = min(actual)
                        overrides[key] = {"before": actual[key], "after": actual[key] + 1}
                        actual[key] += 1
                    duplicates, cells = (), {}
                rows = compare(expected, actual, precision, duplicates, workbook["months"] if DEFINITIONS[metric]["grain"] == "月份" else (),
                               **thresholds[metric])
                for row in rows:
                    row["cells"] = cells.get(row["bucket"], [])
                if conflict:
                    detail_trials = {row["bucket"]: ("模拟报表规则", simulated, (), "0") for row in rows}
                hypotheses = possible_causes(db, workbook, metric, rule, workbook["months"], actual, rows, detail_trials) if (
                    mode in {"excel", "custom_base"} and any(row["status"] in {"数值偏差", "重算缺行"} for row in rows)
                ) else []
                aliases = category_alias_evidence(db, rows) if metric == "units" and rule["category_source"] == "products" else None
            except (sqlite3.Error, ValueError) as error:
                results[metric] = {"evidence": proof, "blocked": f"查询或对账失败：{error}", "sql": sql}
                continue
            results[metric] = {
                "evidence": proof, "sql": sql, "actual_sql": actual_sql, "conflict": conflict,
                "overrides": overrides, "rows": rows, "hypotheses": hypotheses, "aliases": aliases,
                "sql_checks": checks,
            }
            for row in rows:
                row["reason"] = row_reason(row, results[metric])
                if metric == "conversion" and row["status"] == "数值偏差":
                    reported, expected_rate = row["reported"], row["expected"]
                    if 1 < reported <= 100 or (0 < reported <= 1 and isclose(reported, expected_rate * 100, rel_tol=0.01)):
                        row["unit_warning"] = "报表值疑似以百分数存储，请核对 0–100 与 0–1 的量纲。对账保留原值。"
                        row["reason"] += " " + row["unit_warning"]
            if metric in BUILTINS:
                add_drilldowns(db, metric, rule, workbook["months"], results[metric], detail_trials, top_n, budget)
    defaults = proposals(workbook)
    for metric, rule in rules.items():
        if metric in report_sql and "blocked" in results[metric]:
            results[metric]["sql_checks"] = {"business": {"fingerprint": fingerprint(report_sql[metric])[:12],
                                                         "error": "该指标未完成重算，未执行报表 SQL。"}}
        if isinstance(rule, dict):
            spec = DEFINITIONS[metric]
            proof = results[metric]["evidence"]
            fields = definition_checks.extract(metric, proof, spec["document"])
            for key, field in fields.items():
                if field["state"] == "未识别":
                    field["matches_default"] = rule.get(key) is not None and rule[key] == defaults[metric][key]
            results[metric]["document_fields"] = fields
            results[metric]["document_issues"] = definition_checks.review(
                metric, proof, spec, rule, fields)
    fallback = any(check.get("error") or check.get("rule", {}).get("different")
                   for item in results.values() if (check := item.get("sql_checks", {}).get("model")))
    return {
        "workbook_key": fingerprint(workbook["path"].casefold()),
        "name": workbook["name"], "source_hash": workbook["source_hash"], "months": workbook["months"],
        "document_hash": document_hash(workbook),
        "rules": rules, "prompt": codex_prompt(workbook["months"], rules), "rule_hash": fingerprint({"rules": rules, "evidence": {
            metric: evidence(workbook, metric) for metric in rules
        }}), "mode": mode, "engine": reference["engine"] if reference else (
            "模型校验异常 · 含本地回退" if fallback else "模型 SQL" if sql_generator and mode == "excel" and BUILTINS.intersection(rules) else "本地规则 SQL"
        ),
        "metrics": results, "risks": risks,
        "metric_snapshot": [metric_snapshot(k, results[k], thresholds[k]) for k in METRICS if k in rules],
    }
