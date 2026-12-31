"""稽核主引擎：装载工作簿与报表、生成 SQLite 只读沙箱和 SQL、按确认口径重算并逐组对比，输出行级问题与证据。"""

from contextlib import closing, contextmanager
from time import perf_counter
import logging
import operations
from collections import Counter
import unicodedata
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from hashlib import sha256
import json
from math import isclose, isfinite
import re
import sqlite3

from openpyxl.utils import get_column_letter
import definition_checks
import metric_config as config
from model_numbers import UNITS, metric_unit
from metric_registry import PARSING, REGISTRY_FILE, REGISTRY, DEFINITIONS, REPORTS, BUILTINS, active
import workbook_layout as layout
import workbook_profile as profile
import source_manifest
from workbook_reader import excel_path, open_workbook, open_sources, source_paths, reader_name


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
CATEGORIES = layout.DIMENSION_FIELDS
MAPPING_FIELDS = {role: tuple(dict.fromkeys([*fields, *CATEGORIES])) if role in {"03", "04", "06"} else fields
                  for role, fields in ROLE_FIELDS.items()}
KNOWN_STATES = set(DEFAULTS["states"]["fallback"]) | {"已取消", "已退款", "未支付", "已关闭", "cancelled", "refunded"}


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


def numeric(value, decimal=None):
    if not isinstance(value, str):
        return normalize(value)
    text = value.strip().replace("，", ",")
    negative = PARSING["accounting_negative"] and text.startswith("(") and text.endswith(")")
    if negative:
        text = text[1:-1].strip()
    sign = ""
    if text.startswith(("-", "+")):
        sign, text = text[0], text[1:].strip()
    if text.startswith(("¥", "￥", *PARSING["currency_symbols"])):
        text = text[1:].strip()
    if not sign and text.startswith(("-", "+")):
        sign, text = text[0], text[1:]
    if negative and sign:
        return value
    text = text.removesuffix("元").strip()
    percent = text.endswith("%")
    factor = 1
    if percent:
        text = text[:-1].strip()
    else:
        for suffix in sorted(PARSING["multipliers"], key=len, reverse=True):
            if text.endswith(suffix):
                factor = PARSING["multipliers"][suffix]
                text = text[:-len(suffix)].strip()
                break
    if decimal == "comma":
        if not PARSING["european_decimal"] or not re.fullmatch(r"(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d+)?", text):
            return value
        text = text.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?(?:[eE][+-]?\d+)?|\.\d+(?:[eE][+-]?\d+)?", text):
        text = text.replace(",", "")
    elif decimal != "dot" and PARSING["european_decimal"] and re.fullmatch(r"(?:\d{1,3}(?:\.\d{3})+|\d+),\d+", text):
        text = text.replace(".", "").replace(",", ".")
    else:
        return value
    try:
        number = Decimal(sign + text) * (-factor if negative else factor)
        parsed = float(number / 100 if percent else number)
        if isfinite(parsed) and (parsed or not number):
            return parsed
    except ArithmeticError:
        pass
    return value


def numeric_source(field, value, declared_type, item=None):
    if field in DATE_FIELDS:
        return layout.canonical_date(value, date_order=(item or {}).get("date_orders", {}).get(field, (item or {}).get("date_order")))
    if declared_type != "TEXT":
        return numeric(value, (item or {}).get("decimal"))
    if field.endswith("_id") and value is not None:
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value).strip()
    if isinstance(value, str):
        return value.strip()
    return str(value) if value is not None else None


def parse_problem(field, value, numeric_field):
    if value is None or (isinstance(value, str) and not value.strip()):
        return "空值"
    if field == "月份" and not valid_month(value):
        return "月份无法识别"
    if field in DATE_FIELDS:
        try:
            if not re.fullmatch(r"\d{4}-\d{2}-\d{2}(?:[ T].+)?", value):
                return "日期无法识别"
            datetime.fromisoformat(value)
        except (TypeError, ValueError):
            return "日期无法识别"
    if numeric_field and type(value) is not int and (type(value) is not float or not isfinite(value)):
        return "数字无法识别"


def cell_info(item, index, field, raw, problem):
    column = item["fields"][field]
    sheet, index = layout.location(item["sheet"], index)
    return {"sheet": sheet, "row": index, "column": column,
            "cell": f"{get_column_letter(column)}{index}", "field": field,
            "raw": normalize(raw), "problem": problem}


def infer_dates(book, item, role, rows, risks, records):
    fields = [k for k in item["fields"] if k in DATE_FIELDS or k == "月份"]
    if not fields:
        return item

    def samples():
        yield from rows
        # Shards share one logical column. Read subsequent shards only for date evidence.
        for name in item.get("shards", []):
            sheet = book[name]
            sheet.reset_dimensions()
            cols = {k: item["fields"][k] for k in fields}
            for i, values in enumerate(sheet.iter_rows(min_row=item["header"] + 1, max_col=max(cols.values()),
                                                        values_only=True), item["header"] + 1):
                yield (name, i), {k: values[n-1] for k, n in cols.items() if n <= len(values)}

    evidence = {}
    for seq, (index, row) in enumerate(samples()):
        if seq % 4096 == 0:
            operations.check()
        for field in fields:
            value = row.get(field)
            if not (match := layout.slash_date(value)):
                continue
            _, _, counts = evidence.setdefault(field, (index, value, Counter()))
            order = "dmy" if int(match[1]) > 12 else "mdy" if int(match[2]) > 12 else None
            if order:
                try:
                    layout.parse_slash(match, order)
                except ValueError:
                    continue
                counts[order] += 1
    orders = {}
    for field, (index, value, counts) in evidence.items():
        order = item.get("date_orders", {}).get(field, item.get("date_order"))
        if order:
            reason = "映射中已指定"
        elif len(counts) == 1:
            order = next(iter(counts))
            reason = f"{counts[order]} 行有效日期的{'第一' if order == 'dmy' else '第二'}段大于 12"
        else:
            reason = "同列存在两种相反的月日顺序" if counts else "没有可区分月日的有效日期"
            if risks is not None:
                risks.setdefault(role, {})[field] = {
                    **cell_info(item, index, field, value, "格式有歧义"), "option": "date_order"}
        orders[field] = order
        label = {"mdy": "M/D（月/日/年）", "dmy": "D/M（日/月/年）", None: "格式待确认，斜杠日期未解析"}[order]
        records.append({"role": role, "field": field, "order": order, "reason": reason,
                        "label": f"{layout.LABELS[role]} · {field} · {label} · {reason}"})
    return {**item, "date_orders": orders}


def format_risk(risks, role, item, index, field, value):
    if not isinstance(value, str) or not PARSING["european_decimal"] or not re.search(
            r"(?<![\d.,])\d{1,3}[.,，]\d{3}(?![\d.,])", value):
        return
    key = "decimal"
    if key not in item and field not in risks.get(role, {}):
        risks.setdefault(role, {})[field] = {**cell_info(item, index, field, value, "格式有歧义"), "option": key}


def report_data(book, role, item, risks=None, digest=None, prior=(0, 0), *, raw=None):
    rows, problems = [], []
    if raw is None:
        raw = layout.mapped_rows(book[item["sheet"]], item, digest, prior)
        item = infer_dates(book, item, role, raw, risks, [])
    for index, values in raw:
        key = values.get(REPORTS[role][0])
        if str(key).strip().casefold() in {"合计", "总计", "小计", "total", "grand total"}:
            continue
        mapped = {}
        for key, value in values.items():
            if risks is not None and key not in {"品类", "月份"}:
                format_risk(risks, role, item, index, key, value)
            if key == "月份":
                mapped[key] = layout.canonical_date(value, month_only=True, date_order=item["date_orders"].get(key))
            elif key == "品类":
                mapped[key] = str(value).strip() if value is not None else None
            else:
                mapped[key] = numeric(value, item.get("decimal"))
            problem = parse_problem(key, mapped[key], key not in {"月份", "品类"})
            if problem:
                issue = cell_info(item, index, key, value, problem)
                problems.append(issue)
        rows.append((index, mapped))
    report = {"name": item["sheet"], "columns": item["fields"], "rows": rows}
    if problems:
        report["problems"] = problems
    return report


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
    return read_input(source_paths(raw_path), mapping, open_sources)


def read_input(paths, mapping, reader):
    started = perf_counter()
    sources, reports, documents, sheets = {}, {}, {}, []
    row_numbers, observations, units = {}, {}, {}
    formats, currencies, raw_rows, seen = {}, {}, {}, {}
    manifest, warnings = source_manifest.files(paths)
    date_formats, date_items = [], {}
    overview = profile.Overview(cell_info, KNOWN_STATES)
    with reader(paths) as book:
        sheet_files = dict(getattr(book, "sheet_files", {}))
        sheet_names = [sheet.title for sheet in book]
        catalog = layout.available_sheets(book)
        resolved = layout.resolve(catalog, ROLE_FIELDS, mapping, lambda sheet, row: layout.peek_header(book, sheet, row))
        preview = {item["name"]: item["headers"] for item in catalog}
        total_rows = total_cells = 0
        for role, item in layout.parts(resolved):
            operations.stage("读取数据 · " + item["sheet"])
            digest = sha256() if item.get("shards") else None
            first = resolved[role]["sheet"] == item["sheet"]
            sheet_start = perf_counter()
            head = preview[item["sheet"]]
            headers = (head[item["header"] - 1] if item["header"] <= len(head)
                       else layout.peek_header(book, item["sheet"], item["header"]))
            if annotations := layout.mapped_units(headers, item):
                units[role] = annotations
            sheet = book[item["sheet"]]
            read_item = item
            prior = total_rows, total_cells
            if role in ("03", "04", "05", "06"):
                optional = list(profile.DIMENSIONS) if role != "06" else []
                extra = layout.columns_for(headers, [*optional, *(["单价"] if role == "04" else [])])
                extra = {k: v for k, v in extra.items() if k not in item["fields"] and v not in item["fields"].values()}
                if role == "03" and "user_id" in item["fields"]:
                    extra["客户"] = item["fields"]["user_id"]
                if extra:
                    read_item = {**item, "fields": {**item["fields"], **extra}}
                    if annotations := layout.mapped_units(headers, read_item):
                        units[role] = annotations
            rows = layout.mapped_rows(sheet, read_item, digest, prior)
            if first:
                date_items[role] = infer_dates(book, item, role, rows, formats, date_formats).get("date_orders", {})
            item = {**item, "date_orders": date_items[role]}
            if role in REPORTS:
                report = report_data(book, role, item, formats, raw=rows)
                rows = report["rows"]
            path = book.sheet_paths[sheet.title]
            if digest is not None:
                token = (role, digest.digest())
                if token in seen:
                    warnings.append(f"{layout.LABELS[role]} 分片「{sheet.title}」与「{seen[token]}」内容相同，已跳过重复分片。")
                    manifest[path]["sheets"].append({"name": sheet.title, "rows": 0, "role": layout.LABELS[role],
                                                     "coverage": "重复分片，未计入", "dates": "—"})
                    continue
                seen[token] = sheet.title
            total_rows += len(rows)
            total_cells += len(rows) * len(read_item["fields"])
            sheets.append({"name": sheet.title, "rows": len(rows), "role": layout.LABELS[role]})
            if role in SOURCES:
                table, columns = SOURCES[role]
                if first:
                    sources[table], row_numbers[role], observations[role] = [], [], []
                    raw_rows[role] = {}
                    overview.start(role, read_item, columns, DATE_FIELDS)
                else:
                    overview.item = read_item
                offset = len(sources[table])
                ranges = {}
                mapped = set(item["fields"]).intersection(columns)
                for seq, (number, raw) in enumerate(rows):
                    if seq % 4096 == 0:
                        operations.stage(f"解析字段 · {sheet.title} · {seq:,} / {len(rows):,} 行")
                    index = (sheet.title, number) if digest else number
                    if mapped and not any(raw[k] not in (None, "") for k in mapped):
                        continue
                    raw_rows[role][index] = raw
                    parsed = [numeric_source(field, raw.get(field), kind, item) for field, kind in columns.items()]
                    if role == "03":
                        code = str(raw.get("币种") or raw.get("金额单位") or "").strip().upper()
                        amount = raw.get("商品金额")
                        prefix = amount.strip().lstrip("(-+ ")[:1] if isinstance(amount, str) else ""
                        symbol = {"£": "GBP", "€": "EUR", "¥": "元", "￥": "元"}.get(prefix)
                        if code or symbol:
                            units_in_row = {layout.UNIT_NAMES.get(code, code), symbol} - {"", None}
                            currencies[index] = sorted(units_in_row)
                    sources[table].append(parsed)
                    row_numbers[role].append(index)
                    for (field, kind), value in zip(columns.items(), parsed):
                        if field not in raw or raw[field] in (None, ""):
                            continue
                        if kind != "TEXT":
                            format_risk(formats, role, item, index, field, raw[field])
                        problem = parse_problem(field, value, kind != "TEXT")
                        if problem:
                            issue = cell_info(item, index, field, raw[field], problem)
                            observations[role].append(issue)
                            if field in DATE_FIELDS:
                                overview.invalid_dates.add((index, field))
                        elif field in DATE_FIELDS:
                            day = value[:10]
                            span = ranges.setdefault(field, [day, day])
                            span[0], span[1] = min(day, span[0]), max(day, span[1])
                        elif field == "数量" and value < 0:
                            observations[role].append(cell_info(item, index, field, raw[field], "负数量"))
                    price = None
                    if "单价" in raw:
                        price = numeric(raw["单价"], item.get("decimal"))
                        problem = "零或空单价" if price in (None, "", 0) else parse_problem("单价", price, True)
                        if problem:
                            observations[role].append(cell_info(read_item, index, "单价", raw["单价"], problem))
                    overview.add(index, raw, parsed, price, len(sources[table]))
                sheets[-1]["rows"] = len(sources[table]) - offset
            elif role in REPORTS:
                if digest:
                    report["rows"] = [((sheet.title, n), row) for n, row in rows]
                if first:
                    reports[role] = report
                else:
                    reports[role]["rows"].extend(report["rows"])
                    if report.get("problems"):
                        reports[role].setdefault("problems", []).extend(report["problems"])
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
            dates = [f"{field} {a} 至 {b}" for field, (a, b) in ranges.items()] if role in SOURCES else []
            if role == "07":
                months = [r.get("月份") for _, r in rows if valid_month(r.get("月份"))]
                if months:
                    dates.append(f"月份 {min(months)} 至 {max(months)}")
            included = ((layout.location(sheet.title, n)[1] for n in row_numbers[role][offset:])
                        if role in row_numbers else (i for i, _ in rows))
            manifest[path]["sheets"].append(source_manifest.mapped_sheet(
                sheet, path, item, rows, included, sheets[-1], "、".join(dates), warnings))
            logging.getLogger(__name__).info("读取 %s · %s · %.3f 秒", sheet.title, reader_name(sheet), perf_counter() - sheet_start)
    logging.getLogger(__name__).info("读取与映射共 %.3f 秒", perf_counter() - started)
    report_months = [row.get("月份") for _, row in reports.get("07", {}).get("rows", [])]
    valid_months = {str(month) for month in report_months if valid_month(month)}
    workbook = {
        "name": " + ".join(p.name for p in paths), "path": "\n".join(str(p) for p in paths), "sources": sources, "reports": reports,
        "documents": documents, "sheets": sheets, "period": {"report": sorted(valid_months)}, "units": units,
        "layout": resolved, "catalog": catalog, "sheet_names": sheet_names, "sheet_files": sheet_files,
        "quality": {**overview.finish(units), "date_formats": date_formats, "files": list(manifest.values()), "warnings": warnings}, "format_risks": formats, "currencies": currencies,
        "currency_set": sorted({u for values in currencies.values() for u in values}),
        "source_hash": fingerprint(sources), "raw_rows": raw_rows, "row_numbers": row_numbers, "observations": observations,
    }

    return suggested_period(workbook, proposals(workbook))


def session_source(key):
    return DEFINITIONS.get(key, {}).get("calculation", {}).get("source") == "sessions"


def suggested_period(book, rules):
    quality = book["quality"]
    dates = quality["dates"]
    fields = {rule.get("time_field") or ("会话时间" if session_source(key) else
              DEFINITIONS.get(key, {}).get("review", {}).get("time"))
              for key, rule in rules.items() if isinstance(rule, dict)}
    detail = {m for field in fields for m in dates.get(field, {}).get("values", ())}
    report = set(book["period"]["report"])
    suggested = detail | report
    period = {"detail": sorted(detail), "report": sorted(report),
              "detail_only": sorted(detail - report), "report_only": sorted(report - detail),
              "suggested": sorted(suggested), "available": sorted(set(quality["months"]) | report),
              "source": "报表与归月字段并集" if report and detail else "来自报表" if report else "明细推断"}
    warnings = [w for w in quality["warnings"] if w != quality.get("auxiliary_warning")]
    outside = [f"{field}（{'、'.join(extra)}）" for field, data in dates.items()
               if field not in fields and (extra := sorted(set(data["values"]) - suggested))]
    warning = ""
    if outside:
        warning = "辅助日期超出建议期间，未用于扩展稽核月份。" + "、".join(outside)
        warnings.append(warning)
    return {**book, "months": period["suggested"], "period": period,
            "quality": {**quality, "warnings": warnings, "auxiliary_warning": warning}}


def select_period(book, months):
    period = book["period"]
    if (not isinstance(months, list) or not months or not all(isinstance(m, str) for m in months)
            or len(set(months)) != len(months) or set(months) - set(period.get("available", period["suggested"]))):
        raise ValueError("请在已识别的月份中勾选并确认本次稽核期间。")
    selected = sorted(months)
    reports = book["reports"].copy()
    if "07" in reports:
        report = reports["07"]
        excluded = {layout.location(report["name"], n) for n, row in report["rows"] if valid_month(row.get("月份")) and row["月份"] not in selected}
        if excluded:
            reports["07"] = {**report, "rows": [(n, r) for n, r in report["rows"] if layout.location(report["name"], n) not in excluded],
                             "problems": [i for i in report.get("problems", []) if (i["sheet"], i["row"]) not in excluded]}
    return {**book, "months": selected, "reports": reports, "period": {
        **period, "selected": selected, "excluded": sorted(set(period["detail"]) - set(selected)),
        "source": period["source"] + ("（已确认）" if selected == period["suggested"] else "（手动收窄）")}}


TIME_LABELS = {"snapshot": "数据快照", "refund": "退款截止", "status": "状态时点", "timezone": "时区"}


def time_context(data):
    if not isinstance(data, dict) or data.keys() - TIME_LABELS.keys():
        raise ValueError("时点信息格式有误。")
    result = {}
    for key, label in TIME_LABELS.items():
        value = data.get(key, "")
        if not isinstance(value, str) or len(value) > 64:
            raise ValueError(f"请检查{label}。")
        if value and key != "timezone":
            try:
                datetime.fromisoformat(value)
            except ValueError as error:
                raise ValueError(f"请检查{label}的日期时间。") from error
        result[key] = value.strip() or "未提供"
    return result


def measure_source(spec):
    calc = spec.get("calculation")
    if not calc:
        return None
    first, *other = config.parts(calc)
    if first["type"] == "sum" and (not other or other[0]["type"] == "distinct"):
        return config.ROLES[calc["source"]], first["field"]


def uses_gmv_basis(metric):
    calc = DEFINITIONS[metric].get("calculation", {})
    return calc.get("dedup_scope") == "eligible" and calc["numerator"].get("adjust")


def unit_info(book, metric):
    if uses_gmv_basis(metric):
        info = unit_info(book, "gmv")
        reported = book.get("units", {}).get("07", {}).get(DEFINITIONS[metric]["column"])
        if reported and reported != info["unit"]:
            info["unit_conflict"] = True
        return info
    spec = DEFINITIONS[metric]
    units = book.get("units", {})
    reported = units.get(spec["report"], {}).get(spec["column"])
    source = measure_source(spec)
    monetary = source is not None and source[1] != "数量"
    detail = units.get(source[0], {}).get(source[1]) if source else None
    document, names = None, set()
    if source == ("03", "商品金额"):
        text = book["documents"].get("GMV", {}).get("text", "")
        names = {layout.UNIT_NAMES.get(u.upper(), u.upper()) for u in re.findall(
            r"(?:单位|币种)\s*(?:为|是|[：:])?\s*(英镑|美元|欧元|人民币|元|[A-Za-z]{3}\b)", text)}
        if len(names) == 1:
            document = next(iter(names))
    confirmed = book.get("gmv_unit") if monetary else None
    currency_set = book.get("currency_set", []) if monetary else []
    currency = currency_set[0] if len(currency_set) == 1 else None
    choices = [("本次确认", confirmed), ("报表列", reported), ("明细列", detail), ("口径文档", document),
               ("订单币种", currency), ("指标配置", metric_unit(metric, spec))]
    origin, unit = next(((k, v) for k, v in choices if v), ("未提供", ""))
    conflict = len({v for _, v in choices[:-1] if v}) > 1 or len(names) > 1
    return {"unit": unit, "unit_source": origin, "unit_conflict": conflict}


def unit_warning(book, metric, rule):
    info = unit_info(book, metric)
    if info["unit_conflict"]:
        return "明细、报表或文档单位冲突，请核对单位。工作台不做换算。"
    if uses_gmv_basis(metric):
        return unit_warning(book, "gmv", rule)
    spec = DEFINITIONS[metric]
    src = measure_source(spec)
    if src and src[1] != "数量":
        label = "GMV" if metric == "gmv" else spec["label"]
        if book.get("currencies"):
            columns = list(SOURCES["03"][1])
            pos, status = columns.index(rule["time_field"]), columns.index("订单状态")
            for n, row in zip(book["row_numbers"]["03"], book["sources"]["orders"]):
                if (spec["calculation"]["filter"] != "all" and row[status] not in rule["states"]) or str(row[pos])[:7] not in book["months"]:
                    continue
                if any(u != info["unit"] for u in book["currencies"].get(n, [])):
                    sheet, line = layout.location(book["layout"]["03"]["sheet"], n)
                    return f"订单主表「{sheet}」第 {line} 行币种与 {label} 单位 {info['unit']} 不一致，无法跨币种合计。"
        for role, names in required_fields(book, metric, rule).items():
            for name in names:
                unit = book["units"].get(role, {}).get(name)
                if unit and name in {"商品金额", "优惠金额", "运费", "退款金额"} and unit != info["unit"]:
                    return f"{name}使用 {unit}，{label} 使用 {info['unit']}，工作台不做换算。"


def period_text(run):
    period = run.get("period", {})
    months = "、".join(run.get("months", [])) or "未记录"
    excluded = "、".join(period.get("excluded", [])) or "无"
    report = "、".join(period.get("excluded_report", [])) or "无"
    return f"稽核期间 {months} · {period.get('source', '来源未记录')} · 排除明细月份 {excluded} · 排除报表月份 {report}"


def format_labels(run):
    options = {"dot": "点号小数", "comma": "逗号小数", "dmy": "日/月/年", "mdy": "月/日/年"}
    for record in run.get("quality", {}).get("date_formats", []):
        yield record["label"]
    for role, setting in run.get("formats", {}).items():
        labels = [options[setting[k]] for k in ("decimal", "date_order") if k in setting]
        if labels:
            yield layout.LABELS[role] + " · " + "、".join(labels)


def valid_month(value):
    return bool(re.fullmatch(r"(?!0000)\d{4}-(0[1-9]|1[0-2])", str(value)))


def read_header(raw_path, sheet, row):
    with open_sources(source_paths(raw_path), accelerate=False) as book:
        return layout.peek_header(book, sheet, row)


def load_baseline(raw_path, workbook, rules, *, allow_different_period=False, standard=None, mapping=None):
    """Use only the selected report tabs, with the current workbook's source and period."""
    path = excel_path(raw_path)
    wanted = {}
    for metric in rules:
        if metric not in METRICS:
            raise ValueError("选择了不支持的指标。")
        _, _, prefix, column, _, _ = METRICS[metric]
        wanted.setdefault(prefix, set()).add(column)
    reports = {}
    units = {k: v for k, v in workbook["units"].items() if k not in REPORTS}
    baseline_months = None
    source = {"name": path.name, "size": path.stat().st_size, "sheets": []}
    warnings = []
    with open_workbook(path) as book:
        catalog = layout.available_sheets(book)
        if mapping is not None:
            import baseline_mapping
            found = baseline_mapping.resolve(book, catalog, mapping, standard or "exact")
        else:
            if standard:
                import standards
                catalog = standards.catalog(catalog, standard)
            found = layout.infer(catalog, REPORTS)
        for prefix, columns in wanted.items():
            if prefix not in found and allow_different_period:
                continue
            if prefix not in found:
                raise ValueError(f"基线 Excel 无法唯一识别{layout.LABELS[prefix]}，请核对工作表和表头。")
            key = REPORTS[prefix][0]
            item = found[prefix]
            headers = layout.peek_header(book, item["sheet"], item["header"])
            if standard == "interval" and mapping is None:
                standards.add_upper_columns(item, headers, columns)
            units[prefix] = layout.mapped_units(headers, item)
            report = report_data(book, prefix, item)
            if not allow_different_period:
                require_fields(report["name"], report["columns"], {*columns, key})
            if prefix == "07":
                months = {str(row.get(key)) for _, row in report["rows"]}
                baseline_months = sorted(months)
                if not allow_different_period and all(map(valid_month, months)) and months != set(workbook["months"]):
                    expected = "、".join(workbook["months"])
                    raise ValueError(f"基线月报的月份必须与当前工作簿一致（{expected}）。")
            reports[prefix] = report
            sheet = book[item["sheet"]]
            summary = {"name": sheet.title, "rows": len(report["rows"]), "role": "基线 · " + layout.LABELS[prefix]}
            dates = f"月份 {min(months)} 至 {max(months)}" if prefix == "07" and months else ""
            source["sheets"].append(source_manifest.mapped_sheet(
                sheet, path, item, report["rows"], (i for i, _ in report["rows"]), summary, dates, warnings))
        if baseline_months is None and "07" in found:
            monthly = report_data(book, "07", found["07"])
            baseline_months = sorted({str(r.get("月份")) for _, r in monthly["rows"]})
    if wanted and not any(columns.intersection(reports.get(role, {}).get("columns", {}))
                          for role, columns in wanted.items()):
        raise ValueError(f"基线文件「{path.name}」未识别到所选指标列。请核对月度或品类工作表及表头。")
    return {**workbook, "name": path.name, "reports": reports, "units": units,
            "baseline_mapping": found, "baseline_source": source, "baseline_warnings": warnings,
            "baseline_months": baseline_months, "report_file": path.name}


def require_fields(sheet, headers, needed):
    missing = set(needed) - set(headers)
    if missing:
        raise ValueError(f"{sheet} 缺少字段 {'、'.join(sorted(missing))}。")


def evidence(workbook, metric):
    _, document, _, _, _, extra = METRICS[metric]
    if metric not in BUILTINS:
        spec = DEFINITIONS[metric]
        if "calculation" in spec:
            return {document: {"cell": f"已审批定义 v{spec['revision']}", "text": spec["description"]}}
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
            if key == "states" and document:
                shared = definition_checks.extract("orders", evidence(workbook, "orders"), setting["document"])["states"]
                if shared["state"] != "未识别":
                    defaults[key] = shared["value"]
                    continue
            choices = matches or [v for v in values if v.casefold() in setting["fallback"]]
            defaults[key] = choices if FIELDS[key]["type"] == "list" else next(iter(choices), None)
        elif key == "category_source":
            defaults[key] = next((name for name, required in setting.items()
                                  if has_columns(workbook, required)), None)
        elif "present" in setting:
            defaults[key] = has_columns(workbook, setting["present"])
    draft = {}
    for metric, spec in DEFINITIONS.items():
        if "defaults" in spec:
            draft[metric] = {k: v.copy() if isinstance(v, list) else v for k, v in spec["defaults"].items()}
            continue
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


KEY_FIELDS = {"states", "time_field", "refund_cutoff", "success", "category_source"}


def missing_evidence(book, rules):
    defaults = proposals(book)
    gaps = []
    for key, rule in rules.items():
        if key not in DEFINITIONS or not isinstance(rule, dict):
            raise ValueError("请核对已选指标及口径。")
        fields = definition_checks.extract(key, evidence(book, key), DEFINITIONS[key]["document"])
        for field, item in fields.items():
            value = rule.get(field)
            if field not in KEY_FIELDS or (item["state"] == "已识别" and item["value"] == value):
                continue
            source = "待填写" if value in (None, "", []) else (
                "默认值" if value == defaults[key].get(field) else "本次填写或载入的值")
            gaps.append({"metric": key, "field": field, "label": FIELDS[field]["label"],
                         "value": value, "source": source, "state": "与原文不符" if item["state"] == "已识别" else item["state"]})
    return gaps


def map_statuses(book, mapping):
    if not isinstance(mapping, dict) or len(mapping) > 256:
        raise ValueError("状态映射应为原值与规范值的对应表，最多 256 项。")
    if not mapping:
        return book
    if not fields_present(book, "03", ["订单状态"]):
        raise ValueError("请先映射订单状态列。")

    def key(value):
        return unicodedata.normalize("NFKC", value).strip().casefold()

    normalized = {}
    for raw, target in mapping.items():
        if any(not isinstance(v, str) or not v.strip() or len(v) > 100 for v in (raw, target)):
            raise ValueError("状态原值和规范值须为非空文本，最多 100 字。")
        if key(raw) in normalized:
            raise ValueError("状态原值在大小写或全半角归一后重复，请核对。")
        normalized[key(raw)] = target.strip()
    before, after, orders = Counter(), Counter(), []
    pos = list(SOURCES["03"][1]).index("订单状态")
    for source in book["sources"]["orders"]:
        row = source.copy()
        value = row[pos]
        if value:
            row[pos] = normalized.get(key(value), value)
        before[value or "（空）"] += 1
        after[row[pos] or "（空）"] += 1
        orders.append(row)
    return {**book, "sources": {**book["sources"], "orders": orders},
            "state_mapping": {"mapping": mapping, "before": dict(before), "after": dict(after),
                              "version": fingerprint(normalized)}}


def check_confirmed_states(book, rules, confirmed):
    if not isinstance(confirmed, dict):
        raise ValueError("请重新确认明细中不存在的状态。")
    if not fields_present(book, "03", ["订单状态"]):
        return
    counts = book.get("state_mapping", {}).get("after", book["quality"]["statuses"])
    for metric, rule in rules.items():
        states = rule.get("states") if isinstance(rule, dict) else None
        if not isinstance(states, list) or not all(isinstance(s, str) for s in states):
            continue
        missing = [s for s in states if s not in counts]
        if not missing:
            continue
        actual = "，".join(f"{s}（{n} 行）" for s, n in counts.items()) or "无记录"
        warning = f"{METRICS[metric][0]} · 状态 {'、'.join(missing)} 在明细中不存在，明细实际状态为：{actual}。"
        if confirmed.get(metric) != states:
            raise ValueError(warning + "请修改状态或勾选「我确认」后继续。")
        book["quality"]["warnings"].append(warning + "已明确确认继续运行。")


def prepare_run(book, payload):
    rules = payload["rules"]
    book = select_period(suggested_period(book, rules), payload.get("months"))
    if not isinstance(payload.get("thresholds", {}), dict):
        raise ValueError("容差与重要性阈值格式有误。")
    book["thresholds"] = metric_thresholds(payload.get("thresholds", {}), rules)
    book = map_statuses(book, payload.get("state_mapping", {}))
    if unit := payload.get("gmv_unit"):
        if not isinstance(unit, str) or unit not in {"元", "GBP", "USD", "EUR", "HKD", "JPY"}:
            raise ValueError("请核对本次 GMV 单位。")
        book["gmv_unit"] = unit
    dates = book["quality"]["dates"]
    selected_dates = {k: r.get("time_field") or ("会话时间" if session_source(k) else None)
                      for k, r in rules.items() if isinstance(r, dict)}
    scopes = {}
    for k, field in selected_dates.items():
        if field:
            months = dates.get(field, {}).get("values", [])
            report = book["period"]["report"] if DEFINITIONS.get(k, {}).get("grain") == "月份" else []
            scopes[k] = {"field": field, "detail": months, "report": report,
                         "detail_only": sorted(set(months)-set(report)), "report_only": sorted(set(report)-set(months))}
    book["period"]["metrics"] = scopes
    book["period"]["excluded_report"] = sorted(set(book["period"]["report"]) - set(book["months"]))
    book["timing"] = time_context(payload.get("timing", {}))
    threshold = payload.get("refund_threshold", 5)
    if type(threshold) not in (float, int) or not 0 <= threshold <= 100:
        raise ValueError("跨期退款提醒阈值应为 0 到 100 之间的百分数。")
    book["refund_threshold"] = threshold
    strict = payload.get("strict_evidence", False)
    confirmations = payload.get("confirmed_fields", {})
    if type(strict) is not bool or not isinstance(confirmations, dict):
        raise ValueError("请检查依据确认选项。")
    gaps = missing_evidence(book, rules)
    missing = []
    origins = payload.get("field_sources", {})
    if not isinstance(origins, dict) or not all(isinstance(v, dict) for v in origins.values()):
        raise ValueError("请核对口径字段来源。")
    for gap in gaps:
        origin = origins.get(gap["metric"], {}).get(gap["field"])
        if origin in ("历史确认", "模型建议", "手动填写"):
            gap["source"] = origin
        key, field = gap["metric"], gap["field"]
        checked = confirmations.get(key, {})
        if not strict and (not isinstance(checked, dict) or field not in checked or checked[field] != gap["value"]):
            missing.append(METRICS[key][0] + "的" + gap["label"])
    excluded = {g["metric"] for g in gaps} if strict else set()
    check_confirmed_states(book, {k: r for k, r in rules.items() if k not in excluded},
                           payload.get("confirmed_missing_states", {}))
    if missing:
        raise ValueError("请逐项确认无文档依据的字段，或开启无依据即阻断。" + "、".join(missing))
    book["item_policy"] = item_policy(payload.get("item_policy", {}), rules)
    book["formats"] = {k: {f: item[f] for f in ("decimal", "date_order", "date_orders") if f in item}
                       for k, item in book["layout"].items() if "decimal" in item or "date_order" in item or item.get("date_orders")}
    for key, rule in rules.items():
        if strict and any(g["metric"] == key for g in gaps):
            continue
        required = required_fields(book, key, rule)
        spec = DEFINITIONS[key]
        if payload.get("mode") == "excel" and payload.get("standard", "exact") == "exact":
            required[spec["report"]] = [spec["grain"], spec["column"]]
        for role, names in required.items():
            for field, issue in book["format_risks"].get(role, {}).items():
                if field in names:
                    raise ValueError(issue_message(issue) + f"影响{METRICS[key][0]}，请在工作表与列映射中指定数字或日期格式并应用。")
    book["gaps"] = gaps
    book["strict_evidence"] = strict
    book["excluded_metrics"] = excluded
    return book


def active_rules(book, rules):
    return {k: r for k, r in rules.items() if k not in book.get("excluded_metrics", ())}


def validate_rules(metric, rule):
    validate_fields(DEFINITIONS[metric], rule)


def validate_fields(spec, rule):
    if (spec.get("calculation", {}).get("numerator", {}).get("event")
            and isinstance(rule, dict) and rule.get("deduplicate") is False):
        raise ValueError("按月末正额退款事件统计的退款率须按订单号去重。")
    if not isinstance(rule, dict) or rule.keys() != set(spec["rule_fields"]):
        raise ValueError(f"{spec['label']} 的口径字段不完整。")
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


def item_policy(data, rules):
    if not isinstance(data, dict) or data.keys() - {"gmv", "units", "classes"}:
        raise ValueError("请检查明细分类设置。")
    custom = data.get("classes", {})
    if not isinstance(custom, dict) or len(custom) > 100 or any(
            not isinstance(k, str) or not k.strip() or len(k) > 100 or "\0" in k or v not in profile.CLASSES
            for k, v in custom.items()):
        raise ValueError("自定义分类最多 100 个编码，每个编码限 100 字。")
    policy = {}
    for key in ("gmv", "units"):
        skip = data.get(key, [])
        if not isinstance(skip, list) or any(v not in profile.CLASSES for v in skip):
            raise ValueError("请选择要排除的明细类别。")
        if key in rules and skip:
            policy[key] = {"exclude": sorted(set(skip)), "classes": dict(sorted(custom.items()))}
    return policy


def excluded_sql(policy):
    # Match profile.classify. User-specified codes have exact, case-sensitive precedence.
    skipped = policy["exclude"]
    def literals(values):
        return ", ".join(map(quote, values))

    clauses = []
    for exclude in (True, False):
        codes = [k for k, v in policy["classes"].items() if (v in skipped) == exclude]
        if codes:
            clauses.append(f"WHEN i.product_id IN ({literals(codes)}) THEN {int(exclude)}")
    # Only alphabetic prefixes can match the built-in catalogue. Most SKUs start with a digit.
    initials = sorted({key[0] for key in (*profile.EXACT, *profile.PREFIX)})
    clauses.append(f"WHEN upper(substr(i.product_id,1,1)) NOT IN ({literals(initials)}) THEN {int('商品' in skipped)}")
    exact = " ".join(f"WHEN {quote(k)} THEN {int(v in skipped)}" for k, v in profile.EXACT.items())
    prefixes = " ".join(f"WHEN upper(substr(i.product_id,1,{len(k)}))={quote(k)} THEN {int(v in skipped)}"
                        for k, v in profile.PREFIX.items())
    return ("CASE " + " ".join(clauses) + " ELSE CASE upper(i.product_id) " + exact +
            " ELSE CASE " + prefixes + f" ELSE {int('商品' in skipped)} END END END")


def compile_query(metric, rule, months, additional_success=(), *, detail=False, policy=None, lineage=False, count_items=False):
    validate_rules(metric, rule)
    if "calculation" in DEFINITIONS[metric]:
        return configured_query(DEFINITIONS[metric], rule, months, additional_success, detail=detail, policy=policy,
                                lineage=lineage, count_items=count_items)
    if detail or lineage:
        raise ValueError("自定义 SQL 没有通用逐笔查询。")
    return DEFINITIONS[metric]["sql"]


def configured_query(spec, rule, months, additional_success=(), *, detail=False, policy=None, lineage=False, count_items=False):
    calc = spec["calculation"]
    config.validate(calc, spec["grain"], REGISTRY["sources"])
    date_list = ", ".join(map(quote, months))
    distinct = rule["deduplicate"]
    if calc["source"] == "sessions":
        identity = "DISTINCT session_id" if distinct else "session_id"
        hit = "1"
        expressions = ["session_id"] * len(config.parts(calc))
        if calc["filter"] == "numerator":
            success = ", ".join(map(quote, [rule["success"], *additional_success]))
            hit = f"CASE WHEN 会话结果 IN ({success}) THEN 1 ELSE 0 END"
            expressions[0] = f"CASE WHEN 会话结果 IN ({success}) THEN session_id END"
        numerator = ("DISTINCT " if distinct else "") + expressions[0]
        if lineage:
            # COUNT(DISTINCT CASE ...) credits one successful row per session when any attempt succeeds.
            rank = ("ROW_NUMBER() OVER (PARTITION BY bucket, session_id ORDER BY hit DESC, source_row)"
                    if rule["deduplicate"] else "1")
            credit = "1.0 * hit / COUNT(*) OVER (PARTITION BY bucket)" if calc["type"] == "ratio" else "hit"
            return f"""WITH events AS (
 SELECT substr(会话时间,1,7) AS bucket, session_id, rowid AS source_row,
        {hit} AS hit
 FROM sessions WHERE substr(会话时间,1,7) IN ({date_list}) AND session_id IS NOT NULL
), ranked AS (SELECT *, {rank} AS rn FROM events)
SELECT bucket, source_row, NULL, {credit} FROM ranked WHERE rn=1"""
        if detail and calc["type"] == "distinct":
            return f"""SELECT substr(会话时间, 1, 7) AS bucket, session_id AS entity, COUNT({identity}) AS value
FROM sessions WHERE substr(会话时间, 1, 7) IN ({date_list}) GROUP BY bucket, session_id"""
        if detail:
            return f"""SELECT substr(会话时间, 1, 7) AS bucket, session_id AS entity,
       1.0 * COUNT({numerator}) / SUM(COUNT({identity})) OVER (PARTITION BY substr(会话时间, 1, 7)) AS value
FROM sessions WHERE substr(会话时间, 1, 7) IN ({date_list})
GROUP BY bucket, session_id"""
        return f"""SELECT substr(会话时间, 1, 7) AS bucket,
       {config.value_sql(calc, expressions, distinct)} AS value
FROM sessions WHERE substr(会话时间, 1, 7) IN ({date_list})
GROUP BY bucket"""
    if rule["time_field"] not in ("下单时间", "支付时间"):
        raise ValueError("订单归月字段无效。")
    components = config.parts(calc)
    by_order = calc["source"] == "orders" and calc["type"] == "distinct" and calc["key"] == "order_id"
    # Order rows are deduplicated before eligibility, including when joined to many items.
    projection = (lineage or detail) and not by_order and (calc["type"] != "sum" or calc["filter"] == "numerator")
    ordering = "ROW_NUMBER() OVER (PARTITION BY order_id ORDER BY rowid) AS rn"
    pick = f"SELECT * FROM (SELECT *, {ordering} FROM orders) WHERE rn = 1" if rule["deduplicate"] else "SELECT * FROM orders"
    states = ", ".join(map(quote, rule.get("states", ())))
    predicate = f"订单状态 IN ({states}) AND " if calc["filter"] == "states" else ""
    if lineage or projection:
        pick = (f"SELECT * FROM (SELECT rowid AS source_row, *, {ordering} FROM orders) WHERE rn = 1"
                if rule["deduplicate"] else "SELECT rowid AS source_row, * FROM orders")
    cte = f"""WITH eligible AS (
    SELECT *, substr("{rule['time_field']}", 1, 7) AS month
    FROM ({pick})
    WHERE {predicate}substr("{rule['time_field']}", 1, 7) IN ({date_list})
)"""
    if calc.get("dedup_scope") == "eligible":
        cte = config.eligible_orders(calc, rule, date_list, states, projection)
        # The filtered projection already implements DISTINCT. Count every retained row.
        distinct = False
    if by_order:
        if count_items:
            joined = " FROM eligible o JOIN items i ON i.order_id = o.order_id"
            if lineage:
                # Attribute each order's line count to its original order row for contribution exports.
                return cte + "\nSELECT o.month, o.source_row, NULL, COUNT(*)" + joined + " GROUP BY o.month, o.source_row"
            columns = ", o.order_id AS entity" if detail else ""
            group = ", o.order_id" if detail else ""
            return cte + f"\nSELECT o.month AS bucket{columns}, COUNT(*) AS value{joined} GROUP BY o.month{group}"
        if lineage:
            return cte + "\nSELECT month, source_row, NULL, 1 FROM eligible"
        if detail:
            return cte + "\nSELECT month AS bucket, order_id AS entity, COUNT(*) AS value FROM eligible GROUP BY month, order_id"
        return cte + "\nSELECT month AS bucket, COUNT(*) AS value FROM eligible GROUP BY month"
    bucket, source = "month", "FROM eligible o"
    row, parent = "o.source_row", "NULL"
    if calc["source"] == "items":
        source = "FROM items i JOIN eligible o ON o.order_id = i.order_id\n"
        row, parent = "i.rowid", "o.source_row"
        if spec["grain"] == "品类":
            category = "i.品类"
            if rule["category_source"] == "products":
                category = "p.品类"
                source += "LEFT JOIN products p ON p.product_id = i.product_id"
            bucket = f"COALESCE({category}, '未映射品类')"
        if policy:
            source += " WHERE NOT (" + excluded_sql(policy) + ")"

    expressions = []
    for part in components:
        field = part.get("field") or part.get("key")
        if part.get("event") == "positive_refund_month_end":
            expr = ("CASE WHEN EXISTS (SELECT 1 FROM refunds r WHERE r.order_id=o.order_id "
                    "AND r.退款金额>0 AND date(r.退款时间)<date(o.month || '-01','+1 month')) "
                    "THEN o.order_id END")
        elif part.get("adjust"):
            expr = gmv_amount(rule, policy)
        else:
            expr = ("i." if calc["source"] == "items" else "o.") + field
        expressions.append(expr)
    if calc["filter"] == "numerator":
        fallback = " ELSE 0" if components[0]["type"] == "sum" else ""
        expressions[0] = f"CASE WHEN o.订单状态 IN ({states}) THEN {expressions[0]}{fallback} END"
    if projection:
        return config.projection(cte, source, bucket, "o.order_id", row, parent, calc, expressions, distinct, lineage)
    if lineage:
        return cte + f"\nSELECT {bucket}, {row}, {parent}, {expressions[0]} {source}"
    entity = "o.order_id AS entity, " if detail else ""
    grouping = ", o.order_id" if detail else ""
    value = config.value_sql(calc, expressions, distinct)
    if bucket == "month":
        return cte + f"\nSELECT month AS bucket, {entity}{value} AS value {source} GROUP BY month{grouping}"
    return cte + f"\nSELECT {bucket} AS bucket, {entity}{value} AS value\n{source}\nGROUP BY bucket{grouping}"


def gmv_amount(rule, policy=None):
    amount = "商品金额" + (" - 优惠金额" if rule["deduct_discount"] else "")
    if policy:
        amount += f" - COALESCE((SELECT SUM(i.行金额) FROM items i WHERE i.order_id=o.order_id AND {excluded_sql(policy)}), 0)"
    if rule["include_shipping"]:
        amount += " + 运费"
    if rule["refund_cutoff"] != "none":
        cutoff = " AND date(r.退款时间) < date(o.month || '-01', '+1 month')" if rule["refund_cutoff"] == "month_end" else ""
        amount += f" - COALESCE((SELECT SUM(r.退款金额) FROM refunds r WHERE r.order_id = o.order_id{cutoff}), 0)"
    return amount


def make_db(workbook):
    db = sqlite3.connect(":memory:")
    try:
        for table, columns in SOURCES.values():
            definition = ", ".join(f'"{field}" {kind}' for field, kind in columns.items())
            db.execute(f"CREATE TABLE {table} ({definition})")
            marks = ", ".join("?" for _ in columns)
            records = workbook["sources"].get(table, [])
            for start in range(0, len(records), 8192):
                operations.check()
                db.executemany(f"INSERT INTO {table} VALUES ({marks})", records[start:start+8192])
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


@contextmanager
def guarded_cursor(db, sql, *, reads=None):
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
        return int(budget <= 0 or operations.cancelled())

    db.set_authorizer(authorize)
    db.set_progress_handler(progress, 1000)
    try:
        with closing(db.execute(sql)) as cursor:
            yield cursor
    finally:
        db.set_authorizer(None)
        db.set_progress_handler(None, 0)
        operations.check()


def query(db, sql, *, reads=None, months=None):
    with guarded_cursor(db, sql, reads=reads) as cursor:
        if cursor.description is None or [column[0] for column in cursor.description] != ["bucket", "value"]:
            raise ValueError("查询必须返回 bucket 和 value 两列。")
        result = {}
        for key, value in cursor:
            if key is None or str(key) in result or len(result) >= 10_000:
                raise ValueError("校验 SQL 返回了空键、重复键或过多分组。")
            if value is not None and (type(value) not in (int, float) or not Decimal(str(value)).is_finite()):
                raise ValueError("校验 SQL 的 value 必须是有限数字或空值。")
            if months is not None and str(key) not in months:
                raise ValueError("自定义指标返回了所选期间外的月份。")
            result[str(key)] = value
        return result


def report_values(workbook, metric):
    _, _, prefix, column, _, _ = METRICS[metric]
    key_field = DEFINITIONS[metric]["grain"]
    values, duplicates, cells = {}, set(), {}
    report = workbook["reports"].get(prefix)
    if report is None or not {column, key_field} <= report["columns"].keys():
        raise ValueError(f"请在工作表映射中提供{layout.LABELS[prefix]}的「{key_field}」和「{column}」。")
    letter = get_column_letter(report["columns"][column])
    for index, row in report["rows"]:
        sheet, index = layout.location(report["name"], index)
        key = str(row.get(key_field) or "").strip()
        if not key:
            raise ValueError(f"{sheet} 第 {index} 行缺少 {key_field}。")
        if prefix == "07" and not valid_month(key):
            raise ValueError(f"{sheet} 第 {index} 行的月份「{key}」无法识别。请使用日期或 YYYY-MM。")
        if prefix == "07" and "baseline_months" not in workbook and key not in workbook["months"]:
            continue
        if key in values:
            duplicates.add(key)
        values[key] = row.get(column)
        cells.setdefault(key, []).append(f"{sheet}!{letter}{index}")
    return values, duplicates, cells


def metric_snapshot(key, result, thresholds, book, rule):
    # The run already retains the evaluated rules, evidence and executed SQL.
    spec = DEFINITIONS[key]
    sql = result.get("sql") or spec.get("sql")
    definition = {name: spec[name] for name in (
        "label", "grain", "column", "precision", "excel_format", "next_check", "evidence_hint",
        "description", "review", "rule_fields", "report", "calculation", "defaults", "owner", "frequency", "required", "formula", "special", "source_rule"
    ) if name in spec}
    definition.update(
        key=key, **unit_info(book, key), revision=spec.get("revision", 1),
        tolerance={k: str(v) for k, v in thresholds["tolerance"].items()},
        materiality=str(thresholds["materiality"]), sql_hash=fingerprint(sql) if sql else None,
    )
    if book.get("standard"):
        definition["standard"] = {"type": book["standard"], "bounds_hash": fingerprint(book["bounds"][key])}
    if sql and "sql" not in result:
        definition["approved_sql"] = sql
    policy = book.get("item_policy", {}).get(key)
    if policy:
        definition["item_policy"] = policy
    formats = {r: opts for r, opts in book.get("formats", {}).items()
               if r in required_fields(book, key, rule) or r == spec["report"]}
    if formats:
        definition["formats"] = formats
    if book.get("state_mapping") and "03" in spec["required"]:
        definition["state_mapping_version"] = book["state_mapping"]["version"]
    # Period literals and equivalent generated SQL must not change the business definition.
    version = {**definition, "rule": dict(rule) if isinstance(rule, dict) else {}}
    if "calculation" in spec:
        version.pop("sql_hash")
    version.pop("unit_source")
    if isinstance(version["rule"].get("states"), list):
        version["rule"]["states"] = sorted(set(map(str, version["rule"]["states"])))
    if "calculation" in spec and "sql" in result:
        # Hash canonical SQL with a fixed period to detect formula changes independently of the data.
        version["template"] = fingerprint(compile_query(key, version["rule"], ["2000-01"], policy=policy))
    if "calculation" in spec and "template" in version:
        definition["calculation_version"] = fingerprint({k: version.get(k) for k in (
            "key", "grain", "precision", "unit", "rule", "template", "item_policy", "formats", "state_mapping_version")})
    return {**definition, "version": fingerprint(version)}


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


def metric_thresholds(overrides=None, rules=None):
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
    if overrides is not None:
        if not isinstance(overrides, dict) or overrides.keys() - (rules or {}).keys():
            raise ValueError("只能为已选指标设置容差与重要性阈值。")
        for key, fields in overrides.items():
            if not isinstance(fields, dict) or fields.keys() != {"absolute", "relative", "materiality"}:
                raise ValueError("请填写绝对容差、相对容差和重要性阈值。")
            values = {}
            for field, raw in fields.items():
                text = str(raw).strip()
                if not re.fullmatch(r"(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]{1,3})?", text) or len(text) > 80:
                    raise ValueError(f"{METRICS[key][0]} 的容差与重要性阈值须为有限非负数。")
                values[field] = Decimal(text)
            config[key] = {"materiality": values.pop("materiality"), "tolerance": values}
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
            if within:
                status, severity = "通过", "正常"
            else:
                severity = "提示" if delta < materiality else "重要"
        else:
            severity = "正常" if status == "通过" else "阻断"
        result.append({"bucket": key, "expected": left, "reported": right, "difference": difference,
                       "status": status, "severity": severity})
    return result


def fields_present(workbook, role, fields):
    return set(fields) <= workbook["layout"].get(role, {}).get("fields", {}).keys()


ITEM_NOTES = {"负数量", "零或空单价"}


def source_issues(workbook, specs, rule, item_notes=None):
    """Use the same eligibility filter for the full list and candidate SQL checks."""
    eligible = set()
    for role in sorted(specs, key=lambda key: key != "03"):
        table, columns = SOURCES[role]
        names = list(columns)
        item = workbook["layout"].get(role, {})
        mapped = item.get("fields", {})
        positions = [(names.index(field), field, columns[field] != "TEXT")
                     for field in specs[role] if field in mapped]
        numbers = workbook["row_numbers"].get(role, [])
        time_field = rule.get("time_field") if role == "03" else "会话时间" if role == "06" else None
        date_index = names.index(time_field) if time_field in mapped else None
        for seq, (index, row) in enumerate(zip(numbers, workbook["sources"].get(table, []))):
            if seq % 4096 == 0:
                operations.check()
            if date_index is not None and (stamp := row[date_index]):
                if not parse_problem(time_field, stamp, False) and stamp[:7] not in workbook["months"]:
                    continue
            if "states" in rule and role == "03":
                state = row[names.index("订单状态")]
                if not state:
                    if "订单状态" in mapped:
                        yield role, cell_info(item, index, "订单状态", state, "空值")
                    continue
                if state not in rule["states"]:
                    continue
                eligible.add(row[names.index("order_id")])
            if "states" in rule and role in {"04", "05"} and row[names.index("order_id")] not in eligible:
                continue
            if role == "04" and item_notes is not None:
                for issue in item_notes.get(layout.location(item["sheet"], index), ()):
                    yield role, issue
            for position, field, numeric_field in positions:
                value = row[position]
                if problem := parse_problem(field, value, numeric_field):
                    yield role, cell_info(item, index, field, value, problem)


def issue_message(issue):
    return (f"{issue['sheet']}!{issue['cell']} 的「{issue['field']}」{issue['problem']}，"
            f"原值为「{issue['raw'] if issue['raw'] is not None else '空'}」。")


def source_value_problem(workbook, specs, rule):
    first = next(source_issues(workbook, specs, rule), None)
    return issue_message(first[1]) if first else None


def row_issues(workbook, rules, mode):
    found = {}
    used, reports = set(), set()
    item_notes = {}
    for issue in workbook["observations"].get("04", []):
        if issue["problem"] in ITEM_NOTES:
            item_notes.setdefault((issue["sheet"], issue["row"]), []).append(issue)
    known = KNOWN_STATES.copy()

    def add(role, issue, severity, metric=None):
        key = role, issue["sheet"], issue["row"], issue["field"]
        if key not in found:
            found[key] = {**issue, "role": role, "severity": severity, "metrics": []}
        if metric and metric not in found[key]["metrics"]:
            found[key]["metrics"].append(metric)

    for metric, rule in rules.items():
        if metric not in METRICS:
            raise ValueError("选择了不支持的指标。")
        try:
            validate_rules(metric, rule)
        except ValueError:
            continue  # run_audit reports invalid rules separately.
        specs = required_fields(workbook, metric, rule)
        used.update(specs)
        known.update(v.casefold() for v in rule.get("states", []))
        spec = DEFINITIONS[metric]
        source_rule = eligibility(spec, rule) if "calculation" in spec else spec.get("source_rule", rule)
        for role, issue in source_issues(workbook, specs, source_rule, item_notes):
            add(role, issue, "提示" if issue["problem"] in ITEM_NOTES else "阻断", metric)
        if mode in {"excel", "custom_base"}:
            spec = DEFINITIONS[metric]
            role = spec["report"]
            reports.add(role)
            for issue in workbook["reports"].get(role, {}).get("problems", []):
                if issue["field"] in (spec["grain"], spec["column"]):
                    add(role, issue, "阻断", metric)
    if "03" in used and fields_present(workbook, "03", ["订单状态"]):
        position = list(SOURCES["03"][1]).index("订单状态")
        for index, row in zip(workbook["row_numbers"]["03"], workbook["sources"]["orders"]):
            value = row[position]
            if value and value.casefold() not in known:
                add("03", cell_info(workbook["layout"]["03"], index, "订单状态", value, "状态不在已知清单"), "警告")
    for role in sorted(reports):
        for issue in workbook["reports"].get(role, {}).get("problems", []):
            if issue["problem"] != "空值":
                add(role, issue, "警告")
    for role in sorted(used):
        for issue in workbook["observations"].get(role, []):
            key = role, issue["sheet"], issue["row"], issue["field"]
            if key in found:
                found[key]["raw"] = issue["raw"]
            elif issue["problem"] not in ITEM_NOTES:
                add(role, issue, "警告")
    actions = {"阻断": "修正映射或原值，或确认隔离", "警告": "核实该值及适用口径", "提示": "核对是否保留该行"}
    for issue in found.values():
        issue["action"] = actions[issue["severity"]]
        issue["condition"] = " · ".join(issue[k] for k in ("severity", "sheet", "field", "problem"))
    return list(found.values())


def isolate_rows(workbook, issues, conditions):
    if not isinstance(conditions, list) or not all(isinstance(c, str) for c in conditions):
        raise ValueError("请明确选择要隔离的问题类型。")
    selected = set(conditions)
    if selected - {key for i in issues for key in (i["condition"], i["condition"] + " · " + i["cell"])}:
        raise ValueError("问题清单已变化，请重新确认隔离条件。")
    excluded = {(i["sheet"], i["row"]) for i in issues
                if i["condition"] in selected or i["condition"] + " · " + i["cell"] in selected}
    fields = set()
    for issue in issues:
        issue["isolated"] = (issue["sheet"], issue["row"]) in excluded
        if issue["isolated"]:
            fields.add(issue["field"])
    summary = {"count": len(excluded), "conditions": sorted(selected), "fields": sorted(fields)}
    if not excluded:
        return workbook, summary
    # Copy only containers that change. The server can reuse the original workbook.
    filtered = {**workbook, **{key: workbook[key].copy() for key in ("sources", "row_numbers", "reports", "observations")}}
    for role, (table, _) in SOURCES.items():
        if table not in workbook["sources"]:
            continue
        sheet = workbook["layout"][role]["sheet"]
        numbers = workbook["row_numbers"][role]
        filtered["sources"][table] = [row for n, row in zip(numbers, workbook["sources"][table])
                                      if layout.location(sheet, n) not in excluded]
        filtered["row_numbers"][role] = [n for n in numbers if layout.location(sheet, n) not in excluded]
        filtered["observations"][role] = [i for i in workbook["observations"][role] if (i["sheet"], i["row"]) not in excluded]
    for role, report in workbook["reports"].items():
        sheet = report["name"]
        filtered["reports"][role] = {
            **report, "rows": [(n, row) for n, row in report["rows"] if layout.location(sheet, n) not in excluded],
            "problems": [i for i in report.get("problems", []) if (i["sheet"], i["row"]) not in excluded],
        }
    return filtered, summary


def isolation_notice(run):
    summary = run.get("isolation", {})
    if not summary.get("count"):
        return ""
    return (f"已隔离 {summary['count']} 行，结果仅代表保留行。条件为{'、'.join(summary['conditions'])}。"
            f"影响字段为{'、'.join(summary['fields'])}。")


ORDER_CONFLICT = "同一订单存在不同取数值"


def data_risks(db, workbook):
    # Deduplication precedes the period filter. Keep all versions of each ID
    # together, then count it once for each time field touching the audit period.
    checks = (
        ("订单号重复", "SELECT COUNT(*) FROM (SELECT order_id FROM orders GROUP BY order_id HAVING COUNT(*) > 1)"),
        (ORDER_CONFLICT, """SELECT COUNT(*), SUM(下单月命中), SUM(支付月命中) FROM (
            SELECT order_id,
                MAX(substr(下单时间,1,7) IN (SELECT month FROM audit_periods)) AS 下单月命中,
                MAX(substr(支付时间,1,7) IN (SELECT month FROM audit_periods)) AS 支付月命中
            FROM (SELECT DISTINCT order_id, 下单时间, 支付时间, 订单状态, 商品金额, 优惠金额, 运费 FROM orders)
            GROUP BY order_id HAVING COUNT(*) > 1)"""),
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
    risks = {}
    for (title, sql), spec in zip(checks, fields):
        if not has_columns(workbook, spec):
            continue
        if title == ORDER_CONFLICT and "订单号重复" not in risks:
            continue
        count, *hits = db.execute(sql).fetchone()
        if not count:
            continue
        risk = {"title": title, "count": count, "sql": sql}
        if title == ORDER_CONFLICT:
            counts = {field: n or 0 for field, n in zip(("下单时间", "支付时间"), hits)
                      if fields_present(workbook, "03", [field])}
            risk["period_counts"] = counts
            if counts:
                detail = "，".join(f"按{field}涉及 {n} 个" for field, n in counts.items())
                risk["scope"] = f"订单主表保留的记录中共有 {count} 个冲突订单号。所选月份内，{detail}。"
        risks[title] = risk
    return list(risks.values())


def order_conflict_reason(conflict, metric, rule):
    spec = DEFINITIONS[metric]
    if not conflict or "03" not in spec["required"]:
        return ""
    field = rule.get("time_field") or spec.get("review", {}).get("time")
    count = conflict["period_counts"].get(field)
    if count is None:
        return "订单号重复且取数值相互冲突，无法确认归属月份。"
    if count:
        return f"订单号重复且取数值相互冲突。按{field}，所选月份涉及 {count} 个订单号，请核对这些订单的全部记录。"
    return ""


def reconciled_items(db, book, rule):
    states = rule["states"]
    months = book["months"]
    field = rule["time_field"]  # validated by validate_rules
    sql = f"""SELECT 1 FROM orders o LEFT JOIN
        (SELECT order_id, SUM(行金额) AS total FROM items GROUP BY order_id) i USING(order_id)
        WHERE o.订单状态 IN ({','.join('?' for _ in states)})
          AND substr(o."{field}",1,7) IN ({','.join('?' for _ in months)})
          AND (i.total IS NULL OR ROUND(o.商品金额,2) <> ROUND(i.total,2)) LIMIT 1"""
    return db.execute(sql, [*states, *months]).fetchone() is None


def required_fields(workbook, metric, rule):
    return definition_fields(workbook, DEFINITIONS[metric], rule, metric)


def definition_fields(workbook, definition, rule, metric=None):
    rule = rule or {}
    specs = {role: list(fields) for role, fields in definition["required"].items()}
    if "time_field" in definition["rule_fields"]:
        role = DEFAULTS["time_field"]["role"]
        options = FIELDS["time_field"]["options"]
        if date := rule.get("time_field"):
            specs[role].append(date)
        elif not any(fields_present(workbook, role, [field]) for field in options):
            specs[role].append("或".join(options))
    for key, choices in definition.get("conditional_required", {}).items():
        choice = str(rule.get(key)).lower()
        if key == "category_source" and not rule.get(key):
            # Readiness needs the join key on both sides. The proposal only checks the lookup table.
            choice = next((name for name, required in choices.items() if has_columns(workbook, required)),
                          next(reversed(choices)))
        for role, fields in choices.get(choice, {}).items():
            specs.setdefault(role, []).extend(fields)
    if metric in workbook.get("item_policy", {}):
        fields = specs.setdefault("04", [])
        for field in ["order_id", "product_id"] + (["行金额"] if "refund_cutoff" in definition["rule_fields"] else []):
            if field not in fields:
                fields.append(field)
    return specs


def preflight(path, mapping=None, *, confirmed=False):
    if not confirmed:
        sources = source_paths(path)
        if len(sources) != 1 or sources[0].suffix.lower() in {".csv", ".tsv"}:
            raise ValueError(f"未确认预览时仅支持 Excel。请先预览并确认「{sources[0].name}」等来源。")
    book = load_input(path, mapping)
    risks = []
    for role in sorted(book["layout"]):
        problems = book["observations"].get(role, book["reports"].get(role, {}).get("problems", []))
        for issue in problems:
            if len(risks) == 10:
                break
            if issue["problem"] in {"日期无法识别", "数字无法识别", "月份无法识别"}:
                risks.append(issue)
    result = {"layout": book["layout"], "ambiguous": {}, "unrecognized": {},
              "parse_risks": risks, "missing": {}}
    layout.infer(book["catalog"], ROLE_FIELDS, result)
    if book["format_risks"]:
        result["format_risks"] = book["format_risks"]
    if book["units"]:
        result["units"] = book["units"]
    for role in mapping or {}:
        for key in ("ambiguous", "unrecognized"):
            result[key].pop(role, None)
    for sheet in book["catalog"]:
        for number, headers in enumerate(sheet["headers"], 1):
            if not any(layout.columns_for(headers, fields) for fields in ROLE_FIELDS.values()):
                continue
            seen = {}
            for column, raw in enumerate(headers, 1):
                if raw and (name := layout.header_key(raw)):
                    if name in seen:
                        result.setdefault("header_risks", []).append({
                            "sheet": sheet["name"], "row": number, "raw": raw,
                            "cells": [f"{get_column_letter(c)}{number}" for c in (seen[name], column)],
                            "problem": "重复列名，请手动确认映射",
                        })
                    seen[name] = column
    drafts = proposals(book)
    for metric, spec in DEFINITIONS.items():
        required = required_fields(book, metric, drafts[metric])
        required[spec["report"]] = [spec["grain"], spec["column"]]
        result["missing"][metric] = {
            role: sorted(missing) for role, fields in required.items()
            if (missing := set(fields) - book["layout"].get(role, {}).get("fields", {}).keys())
        }
    return result


def eligibility(spec, rule):
    # A numerator filter must never hide invalid rows in the denominator.
    if rule and spec.get("calculation", {}).get("filter") == "numerator":
        return {k: v for k, v in rule.items() if k != "states"}
    return rule


def preview_definition(spec, workbook):
    required, fields = config.validate(spec["calculation"], spec["grain"], REGISTRY["sources"])
    if required != spec["required"] or fields != spec["rule_fields"]:
        raise ValueError("指标来源字段或口径与定义不一致。")
    rule = spec["defaults"]
    validate_fields(spec, rule)
    config.thresholds(spec["tolerance"], spec["materiality"])
    needed = definition_fields(workbook, spec, rule)
    for role, names in needed.items():
        if role == "05" and not workbook["layout"].get(role, {}).get("fields"):
            raise ValueError(f"缺少{layout.LABELS[role]}，可在工作表映射中指定。")
        missing = [name for name in names if not fields_present(workbook, role, [name])]
        if missing:
            raise ValueError(f"{layout.LABELS[role]}缺少字段 {'、'.join(missing)}。")
    if not workbook["months"]:
        raise ValueError("请先导入有有效期间的工作簿。")
    if problem := source_value_problem(workbook, needed, eligibility(spec, rule)):
        raise ValueError(problem)
    sql = configured_query(spec, rule, workbook["months"])
    try:
        with closing(make_db(workbook)) as db:
            values = query(db, sql, months=workbook["months"] if spec["grain"] == "月份" else None)
    except sqlite3.Error as exc:
        raise ValueError(f"定义试算失败：{exc}") from exc
    config.check_ratio(spec["calculation"], values)
    if spec["calculation"]["type"] == "ratio" and spec["grain"] == "月份":
        field = rule.get("time_field", "会话时间")
        observed = workbook["quality"]["dates"].get(field, {}).get("values", [])
        empty = (set(observed) & set(workbook["months"])) - values.keys()
        if empty:
            raise ValueError("以下月份筛选后没有分母记录，请核对状态或期间 " + "、".join(sorted(empty)[:10]) + "。")
    return {"count": len(values), "sample": sorted(values.items())[:10]}


def source_requirements(workbook, metric, rule, *, check_values=True):
    if "user_id" in DEFINITIONS[metric]["required"].get("03", []) and "calculation" in DEFINITIONS[metric]:
        if rule and rule.get("deduplicate") and workbook["quality"]["checks"].get("同一订单多客户", {}).get("count"):
            return "同一订单关联多个用户 ID，无法确认去重用户。"
    if DEFINITIONS[metric].get("special") == "repurchase_rate":
        if not fields_present(workbook, "03", ["user_id"]):
            return "缺字段不可算：订单主表缺少用户 ID（user_id）。"
        if workbook["quality"]["checks"].get("同一订单多客户", {}).get("count"):
            return "同一订单关联多个用户 ID，无法确认复购用户。"
    specs = required_fields(workbook, metric, rule)
    time_role = DEFAULTS["time_field"]["role"]
    alternatives = "或".join(FIELDS["time_field"]["options"])
    if alternatives in specs.get(time_role, ()):
        return f"{layout.LABELS[time_role]}缺少{alternatives}。"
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
    return source_value_problem(workbook, specs, eligibility(DEFINITIONS[metric], rule)) if check_values and rule is not None else None


def aov_requirements(workbook, rules, basis):
    if "gmv" in workbook.get("item_policy", {}):
        return "本次 GMV 排除了明细，无法沿用客单价的已审批基准。"
    for parent in ("gmv", "orders"):
        if parent not in rules:
            continue
        try:
            validate_rules(parent, rules[parent])
        except ValueError:
            return "请先核对 GMV 和有效订单数的计算规则。"
        for key, value in rules[parent].items():
            same = set(value) == set(basis[key]) if key == "states" else value == basis[key]
            if not same:
                return "客单价的已审批规则与本次 GMV 或有效订单数不同，请核对并修订。"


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


MAX_TRIALS = 12
ITEM_COUNT = "按明细行计数"


def item_count_evidence(row):
    return (f"报表可能按明细行数计数，未对订单号去重。"
            f"同一月份、状态范围内有 {int(row['reported']):,} 行明细、{int(row['expected']):,} 个订单。")


def state_candidates(workbook, metric, rule):
    if "states" not in rule:
        return []
    position = list(SOURCES["03"][1]).index("订单状态")
    observed = sorted({r[position] for r in workbook["sources"]["orders"] if r[position]})
    confirmed = set(rule["states"])
    options = {}

    def add(title, states):
        if not states or set(states) == confirmed or len(states) > 128:
            return
        selection = tuple(sorted(states))
        if selection in options:
            options[selection]["title"] += " / " + title
        elif len(options) < MAX_TRIALS:
            options[selection] = {"title": title, "changes": {"states": list(selection)}, "additional_success": []}

    add("全部状态", observed)
    for state in sorted(set(observed) - confirmed)[:MAX_TRIALS]:
        add("已确认状态+" + state, confirmed | {state})
    for state in observed[:MAX_TRIALS]:
        add("排除状态「" + state + "」", set(observed) - {state})
    return list(options.values())


MULTIPLE_CAUSES = "多个可能原因都能复现，需人工区分"


def trial_advice(title, changes):
    if "states" in changes:
        return "核对报表订单清单中新增或排除的订单号及其订单状态。"
    if "time_field" in changes:
        return "核对下单时间与支付时间跨月的订单号，确认实际归月字段。"
    if title == ITEM_COUNT:
        return "逐单核对明细行数，检查统计前是否按订单号去重。"
    if "deduplicate" in changes:
        return "核对主表中重复出现的编号及去重方式。"
    return f"对照「{title}」的试算 SQL 与报表取数条件，核查差异明细。"


def possible_causes(db, workbook, metric, rule, months, actual, rows, detail_trials=None, log=None, conflict=None):
    precision = METRICS[metric][4]
    deviations = {r["bucket"]: r for r in rows if r["status"] in {"数值偏差", "重算缺行"}}
    findings = []
    priorities = {}
    options = {}
    passed = {r["bucket"] for r in rows if r["status"] == "通过"}
    candidates = DEFINITIONS[metric]["candidates"] + state_candidates(workbook, metric, rule)
    calc = DEFINITIONS[metric].get("calculation", {})
    if (calc.get("key") == "order_id" and calc["source"] == "orders" and rule["deduplicate"]
            and fields_present(workbook, "04", ["order_id"])
            and workbook["sources"].get("items")):
        candidates.insert(len(DEFINITIONS[metric]["candidates"]),
                          {"title": ITEM_COUNT, "changes": {}, "additional_success": []})
    if "refund_cutoff" in rule and workbook["sources"].get("refunds"):
        candidates.append({"title": "退款事件按快照扣除" if rule["refund_cutoff"] != "snapshot" else "不扣退款事件",
                           "changes": {"refund_cutoff": "snapshot" if rule["refund_cutoff"] != "snapshot" else "none"},
                           "additional_success": []})
    # Within one metric and period, a state-only subset cannot introduce new source rows.
    # Reuse only successful value checks. Keep all SQL trials and other validations independent.
    validated_states = []
    for candidate in candidates[:MAX_TRIALS]:
        operations.stage("候选试算 · " + METRICS[metric][0] + " · " + candidate["title"])
        title, changes, extra = candidate["title"], candidate["changes"], candidate["additional_success"]
        alternative = {**rule, **changes}
        if alternative == rule and not extra and title != ITEM_COUNT:
            continue
        check = {"title": title, "matched": [], "closer": [], "reductions": {}, "state": "排查线索"}
        if log is not None:
            log.append(check)
        states = set(changes["states"]) if changes.keys() == {"states"} else None
        reuse = states is not None and any(states <= prior for prior in validated_states)
        if reason := (source_requirements(workbook, metric, alternative, check_values=not reuse)
                      or order_conflict_reason(conflict, metric, alternative)
                      or unit_warning(workbook, metric, alternative)):
            check["skipped"] = reason
            continue
        if states is not None and not reuse:
            validated_states.append(states)
        try:
            if "refund_cutoff" in rule and workbook.get("item_policy", {}).get(metric) and not reconciled_items(db, workbook, alternative):
                check["skipped"] = "候选范围内订单与明细金额无法核平。"
                continue
            sql = compile_query(metric, alternative, months, extra, policy=workbook.get("item_policy", {}).get(metric),
                                count_items=title == ITEM_COUNT)
            values = query(db, sql)
            if calc.get("type") == "ratio" and metric not in BUILTINS:
                config.check_ratio(calc, values)
        except (sqlite3.Error, ValueError):
            check["skipped"] = "未能在只读查询限制内完成试算。"
            continue
        tested = 0
        trials = compare(values, actual, precision, **workbook.get("thresholds", {}).get(metric, {}))
        check["regressions"] = sorted(passed - {r["bucket"] for r in trials if r["status"] == "通过"})
        # For equal residuals, prefer explicit filtering changes over coincidental month shifts.
        family = 0 if "states" in changes else 2 if "time_field" in changes else 1
        priorities[title] = (family, len(check["regressions"]))
        check["advice"] = trial_advice(title, changes)
        check["residuals"] = {r["bucket"]: r["difference"] for r in trials if r["bucket"] in deviations}
        for trial in trials:
            bucket = trial["bucket"]
            if bucket not in deviations or trial["difference"] is None:
                continue
            tested += 1
            previous = deviations[bucket]["difference"]
            residual = abs(Decimal(trial["difference"]))
            if previous is not None:
                decrease = abs(Decimal(previous)) - residual
                check["reductions"][bucket] = format(decrease, "f")
                if decrease > 0 and residual:
                    check["closer"].append(bucket)
            # A candidate must reproduce the report at metric precision, even with broad acceptance tolerances.
            if not residual:
                check["matched"].append(bucket)
            if detail_trials is not None and (previous is None or residual < abs(Decimal(previous))):
                options.setdefault(bucket, []).append((title, alternative, extra, trial["difference"]))
        if check["matched"]:
            check["state"] = "可复现"
            findings.append({"title": title, "matched": check["matched"], "sql": sql})
        if check["closer"]:
            findings.append({"title": title, "closer": check["closer"], "tested": tested, "sql": sql})
    if log is not None:
        log.sort(key=lambda t: (not t["matched"], priorities.get(t["title"], (3, 0))))
    findings.sort(key=lambda f: ("matched" not in f, priorities[f["title"]]))
    for bucket, trials in options.items():
        trials.sort(key=lambda t: (abs(Decimal(t[3])), priorities[t[0]]))
        exact = [t for t in trials if not Decimal(t[3])]
        detail_trials[bucket] = trials[0]
        if len(exact) > 1:
            deviations[bucket]["alternatives"] = [{"trial": t} for t in exact[1:]]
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
        return "差额在本次容差内。" if Decimal(row["difference"]) else ""
    if status != "数值偏差":
        return {
            "报表缺行": "重算存在该分组，报表缺少对应行。",
            "重算缺行": "报表存在该分组，按已确认口径重算后没有对应行。",
            "报表分组键重复": "多条报表行使用同一分组键，无法确定采用哪个值。",
            "数值为空": "报表值或重算值为空，需要检查源值或分母。",
            "数值格式错误": "该分组的值不符合指标的数字格式或整数精度。",
        }.get(status, status)
    candidates = [item["title"] for item in result.get("hypotheses", []) if row["bucket"] in item.get("matched", [])]
    if len(candidates) > 1:
        return MULTIPLE_CAUSES + "。" + "、".join(candidates) + "。"
    if candidates == [ITEM_COUNT]:
        return item_count_evidence(row)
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
    amount = "ROUND(SUM(value), 2)" if DEFINITIONS[metric]["precision"] == 2 else "SUM(value)"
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


def add_drilldowns(db, metric, rule, months, result, trials, top_n, budget, policy=None):
    local = result["sql"] == compile_query(metric, rule, months, policy=policy)
    base = compile_query(metric, rule, months, detail=True, policy=policy)
    cache = {}
    def attach(row, trial, target):
        bucket = row["bucket"]
        items = []
        measure = "重算构成"
        if not local:
            note = "自定义 SQL 无法可靠拆分到明细。"
        elif row.get("unit_warning"):
            note = "请先核对转化率的量纲。"
        elif trial or row["expected"] is not None:
            title = None
            if trial:
                title, alternative, extra, residual = trial
                measure = "试算减重算" if row["expected"] is not None else "试算构成"
                kind = "可复现" if not Decimal(residual) else "分组试算"
                note = f"{kind} · {title}。报表减完整试算为 {residual}。"
            else:
                note = "仅展示重算构成，缺少可归因的报表明细。"
            if title not in cache:
                try:
                    candidate = compile_query(metric, alternative, months, extra, detail=True, policy=policy,
                                              count_items=title == ITEM_COUNT) if trial else None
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
        target["drilldown"] = detail
        budget["bytes"] -= size
        budget["rows"] -= len(items)

    for row in result["rows"]:
        if row["status"] in {"数值偏差", "重算缺行", "报表缺行"}:
            attach(row, trials.get(row["bucket"]), row)
            if result.get("drilldown_limited"):
                return
    for row in result["rows"]:
        for option in row.get("alternatives", []):
            attach(row, option["trial"], option)
            if result.get("drilldown_limited"):
                return


def check_sql(db, sql, expected, precision, actual=None, duplicates=(), *, months=None):
    """Compare in the same read-only database and keep bounded examples for known groups."""
    result = {"fingerprint": fingerprint(sql)[:12]}
    try:
        output = query(db, sql)
        if months is not None:
            output = {k: v for k, v in output.items() if k in months or not valid_month(k)}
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


def cross_period_refunds(book, rules):
    if not book["sources"].get("refunds"):
        return None
    field = next((rules[k].get("time_field") for k in ("gmv", "orders", "units") if k in rules and rules[k].get("time_field")),
                 "下单时间" if fields_present(book, "03", ["下单时间"]) else "支付时间")
    if (field not in ("下单时间", "支付时间") or not fields_present(book, "03", ["order_id", field])
            or not fields_present(book, "05", ["order_id", "退款时间", "退款金额"])):
        return {"threshold": book.get("refund_threshold", 5), "warning": "跨期退款无法核算，请补全订单号、归月时间和退款字段。"}
    position = list(SOURCES["03"][1]).index(field)
    months = {}
    for order in book["sources"]["orders"]:
        key, value = order[0], order[position]
        month = None if parse_problem(field, value, False) else value[:7]
        if key:
            months[key] = month if months.get(key, month) == month else None
    total = cross = missing = 0
    amount = Decimal(0)
    for _, order, stamp, value in book["sources"]["refunds"]:
        month = months.get(order)
        if not month or parse_problem("退款时间", stamp, False):
            missing += 1
            continue
        if month not in book["months"]:
            continue
        total += 1
        if stamp[:7] != month:
            cross += 1
            if parse_problem("退款金额", value, True):
                amount = None
            elif amount is not None:
                amount += Decimal(str(value))
    limit = book.get("refund_threshold", 5)
    above = total > 0 and cross * 100 > Decimal(str(limit)) * total
    unit = book["units"].get("05", {}).get("退款金额")
    gmv = unit_info(book, "gmv")
    if len(book.get("currency_set", [])) > 1 or gmv["unit_conflict"]:
        amount = None
    value = f"{amount:,.2f} {unit or gmv['unit']}" if amount is not None else "无法核定，请核对金额或币种"
    warning = (f"跨期退款金额 {value}。按{field}归月，所选订单期间内可关联的退款中有 {cross}/{total} 笔跨月，"
               f"占 {cross/total:.2%}，超过 {limit}% 提醒阈值。" if above else "")
    if missing:
        warning += f"有 {missing} 笔退款缺少唯一订单月份或有效退款日期，未计入占比。"
    return {"field": field, "threshold": limit, "total": total, "count": cross, "unmatched": missing,
            "amount": str(amount) if amount is not None else None, "warning": warning}


def provenance_lines(run):
    source = run.get("provenance") or run.get("baseline_info", {}).get("provenance")
    if source:
        for key, label in (("provider", "基线提供方"), ("version", "版本或日期"), ("note", "基线备注"), ("digest", "基线指纹")):
            yield label, source[key]
        for item in source["mapping"].values():
            fields = "、".join(f"{name} 第 {pos} 列" for name, pos in item["fields"].items())
            yield "基线映射", f'{item["sheet"]} · 表头第 {item["header"]} 行 · {fields}'


def check_run_memory(workbook):
    # 缓存命中和直接调用也要在生成行级问题、复制数据或建库前检查。
    rows = cells = 0
    for role, (table, columns) in SOURCES.items():
        count = len(workbook["sources"].get(table, ()))
        raw = workbook.get("raw_rows", {}).get(role, {})
        width = len(next(iter(raw.values()), columns))
        rows += count
        cells += count * width
    for report in workbook["reports"].values():
        count = len(report["rows"])
        rows += count
        cells += count * len(report["columns"])
    layout.check_memory(rows, cells)


def run_audit(workbook, rules, mode, sql_generator=None, reference=None, *, top_n=20, report_sql=None, isolate=None, business_values=None, preview=False, baseline_query=None, allow_missing_report=False):
    if mode not in {"excel", "source", "custom_base"} or rules.keys() - METRICS.keys():
        raise ValueError("校验模式或指标有误。")
    if not rules:
        raise ValueError("至少确认一项口径后才可执行。")
    # Older saved selections use {} because the approved rule used to live only in the SQL.
    rules = {k: DEFINITIONS[k]["defaults"] if r == {} and "source_rule" in DEFINITIONS[k]
             and "defaults" in DEFINITIONS[k] else r for k, r in rules.items()}
    check_run_memory(workbook)
    if report_sql is None:
        report_sql = {}
    if (not isinstance(report_sql, dict) or report_sql.keys() - rules.keys() or (report_sql and mode != "excel")
            or any(not isinstance(s, str) or not s.strip() or len(s) > 15000 for s in report_sql.values())):
        raise ValueError("报表 SQL 仅适用于已选择的 Excel 指标，每项限 15,000 字。")
    if type(top_n) is not int or not 1 <= top_n <= 50:
        raise ValueError("每组下钻条数必须是 1–50 的整数。")
    # Reserve space for a possible drilldown_limited flag on each metric.
    budget = {"bytes": MAX_DETAIL_BYTES - 32 * len(METRICS), "rows": MAX_DETAIL_ROWS}
    thresholds = workbook.get("thresholds") or metric_thresholds()
    workbook = {**workbook, "thresholds": thresholds}
    operations.stage("核对隔离条件与行级问题")
    standard = workbook.get("standard")
    issues = row_issues(workbook, active_rules(workbook, rules), "source" if standard else mode)
    original = workbook
    workbook, isolation = isolate_rows(workbook, issues, [] if isolate is None else isolate)
    results = {}
    operations.stage("重算 · 准备已确认数据")
    with closing(make_db(workbook)) as db:
        risks = data_risks(db, workbook)
        by_title = {risk["title"]: risk for risk in risks}
        conflict = by_title.get(ORDER_CONFLICT)
        for metric, (_, _, _, _, precision, _) in METRICS.items():
            proof = evidence(workbook, metric)
            if metric not in rules:
                results[metric] = {"evidence": proof, "blocked": source_requirements(workbook, metric, None) or "待确认口径"}
                continue
            operations.stage("重算 · " + METRICS[metric][0])
            rule = rules[metric]
            if metric in workbook.get("excluded_metrics", ()):
                names = "、".join(g["label"] for g in workbook["gaps"] if g["metric"] == metric)
                results[metric] = {"evidence": proof, "blocked": "无依据即阻断，以下字段缺少明确文档依据：" + names}
                continue
            try:
                validate_rules(metric, rule)
            except ValueError as error:
                results[metric] = {"evidence": proof, "blocked": str(error)}
                continue
            # Keep malformed report numbers in compare() so its per-group verdict is preserved.
            problem = next((i for i in issues if i["severity"] == "阻断" and metric in i["metrics"] and not i["isolated"]
                            and (i["role"] in SOURCES or i["field"] == DEFINITIONS[metric]["grain"])), None)
            blocked = issue_message(problem) if problem else source_requirements(workbook, metric, rule, check_values=False)
            if uses_gmv_basis(metric):
                blocked = blocked or aov_requirements(workbook, rules, rule)
            report_missing = report_requirements(workbook, metric) if mode in {"excel", "custom_base"} else None
            # A newly approved definition can be recomputed before its report column exists.
            # compare() still records every missing report value as blocked.
            if report_missing and not (baseline_query or allow_missing_report or standard or "defaults" in DEFINITIONS[metric]):
                blocked = blocked or report_missing
            if blocked:
                results[metric] = {"evidence": proof, "blocked": blocked}
                continue
            if reason := order_conflict_reason(conflict, metric, rule):
                results[metric] = {"evidence": proof, "blocked": reason}
                continue
            if ("商品 ID 重复" in by_title and (
                    rule.get("category_source") == "products"
                    or (metric not in BUILTINS and "02" in DEFINITIONS[metric]["required"]))):
                results[metric] = {"evidence": proof, "blocked": "商品 ID 重复，无法唯一映射品类"}
                continue
            if warning := unit_warning(workbook, metric, rule):
                results[metric] = {"evidence": proof, "blocked": warning}
                continue
            policy = workbook.get("item_policy", {}).get(metric)
            if policy and "refund_cutoff" in rule:
                if not reconciled_items(db, workbook, rule):
                    results[metric] = {"evidence": proof, "blocked": "所选订单的商品金额与明细合计不符或缺明细，无法安全扣除。"}
                    continue
                amounts = {workbook["units"].get(role, {}).get(field) for role, field in (("03", "商品金额"), ("04", "行金额"))}
                if len(amounts - {None, ""}) > 1:
                    results[metric] = {"evidence": proof, "blocked": "商品金额与行金额的单位不一致，无法扣除明细。"}
                    continue
            compiled_sql = sql = compile_query(metric, rule, workbook["months"], policy=policy)
            checks = {}
            expected = None
            detail_trials, trials = {}, []
            try:
                if reference is not None:
                    verified = reference["metrics"][metric]
                    if "rows" not in verified:
                        results[metric] = {"evidence": proof, "blocked": "当前报表的同一校验没有产出，无法建立可比基线"}
                        continue
                    sql = verified["sql"]
                elif metric in BUILTINS and sql_generator and mode == "excel" and not policy:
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
                    monthly_custom = metric not in BUILTINS and DEFINITIONS[metric]["grain"] == "月份"
                    expected = query(db, sql, months=workbook["months"] if monthly_custom else None)
                if "calculation" in DEFINITIONS[metric] and metric not in BUILTINS:
                    config.check_ratio(DEFINITIONS[metric]["calculation"], expected)
                actual, duplicates, cells = {}, (), {}
                if mode in {"excel", "custom_base"} and not report_missing and (not standard or metric in report_sql):
                    actual, duplicates, cells = report_values(workbook, metric)
                if metric in report_sql:
                    checks["business"], output = check_sql(
                        db, report_sql[metric], expected, precision, actual, duplicates,
                        months=workbook["months"] if DEFINITIONS[metric]["grain"] == "月份" else None)
                    if output is not None and business_values is not None:
                        business_values[metric] = output
                required = workbook["months"] if DEFINITIONS[metric]["grain"] == "月份" else ()
                if standard:
                    import standards
                    rows = standards.evaluate(expected, workbook["bounds"][metric], required, precision,
                                              thresholds[metric]["materiality"])
                else:
                    # A month selected for another metric does not imply a missing report row.
                    scope = workbook["period"].get("metrics", {}).get(metric)
                    if scope:
                        required = [m for m in required if m in scope["detail"] or m in scope["report"]]
                    rows = compare(expected, actual, precision, duplicates, required, **thresholds[metric])
                for row in rows:
                    row["cells"] = [] if standard else cells.get(row["bucket"], [])
                    if DEFINITIONS[metric]["grain"] == "品类":
                        row["months"] = workbook["months"]
                hypotheses = possible_causes(
                    db, workbook, metric, rule, workbook["months"], actual, rows, detail_trials, trials, conflict=conflict
                ) if (
                    not standard and not preview and mode in {"excel", "custom_base"} and any(row["status"] in {"数值偏差", "重算缺行"} for row in rows)
                ) else []
                aliases = category_alias_evidence(db, rows) if rule.get("category_source") == "products" else None
            except (sqlite3.Error, ValueError) as error:
                results[metric] = {"evidence": proof, "blocked": f"查询或对账失败：{error}", "sql": sql}
                if sql != compiled_sql:
                    results[metric]["compiled_sql"] = compiled_sql
                continue
            results[metric] = {
                "evidence": proof, "sql": sql, "rows": rows, "trials": trials, "hypotheses": hypotheses, "aliases": aliases,
                "sql_checks": checks,
            }
            if sql != compiled_sql:
                results[metric]["compiled_sql"] = compiled_sql
            for row in rows:
                if standard:
                    continue
                row["reason"] = report_missing or row_reason(row, results[metric])
                if DEFINITIONS[metric].get("unit") == "%" and row["status"] == "数值偏差":
                    reported, expected_rate = row["reported"], row["expected"]
                    if 1 < reported <= 100 or (0 < reported <= 1 and isclose(reported, expected_rate * 100, rel_tol=0.01)):
                        row["unit_warning"] = f"报表值疑似以百分数存储，请核对 0–100 与 0–1 的量纲。指标单位为 {unit_info(workbook, metric)['unit']}，对账保留原值。"
                        row["reason"] += " " + row["unit_warning"]
            if "calculation" in DEFINITIONS[metric] and not preview:
                add_drilldowns(db, metric, rule, workbook["months"], results[metric], detail_trials, top_n, budget, policy)
            if not preview:
                results[metric]["group_trials"] = {k: v for k, v in detail_trials.items() if not Decimal(v[3])}
        if baseline_query:
            baseline_query(db, workbook, rules, results, isolation)
        if not preview:
            import contributions
            for key, result in results.items():
                if "rows" in result:
                    contributions.attach(db, workbook, key, rules[key], result)
    operations.stage("生成报告 · 核对分组证据")
    diagnostic_data = {}
    if not preview:
        import diagnostics
        before = run_audit(original, rules, mode, reference=reference, preview=True,
                           allow_missing_report=allow_missing_report or bool(baseline_query)) if isolation["count"] else None
        diagnostic_data = diagnostics.build(original, workbook, rules, results, issues, before)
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
    quality = workbook.get("quality", {})
    if quality.get("files") and not quality["files"][0].get("imported"):
        quality = source_manifest.stamp(quality)
    # Keep the full SKU catalogue in the import cache only, not in every history record.
    quality = {k: v for k, v in quality.items() if k not in {"anchor", "codeSheet", "codes"}}
    quality["special_codes"] = {k: v for k, v in workbook.get("quality", {}).get("codes", {}).items() if v[0] != "商品"}
    return {
        "refund_timing": cross_period_refunds(workbook, rules) if not preview else None,
        "workbook_key": fingerprint(workbook["path"].casefold()),
        "name": workbook["name"], "source_hash": workbook["source_hash"], "months": workbook["months"],
        "document_hash": document_hash(workbook), "reports_hash": fingerprint(workbook["reports"]),
        "period": workbook["period"], "units": workbook["units"], "timing": workbook.get("timing", time_context({})),
        "item_policy": workbook.get("item_policy", {}), "state_mapping": workbook.get("state_mapping", {}),
        "formats": workbook.get("formats", {}),
        "rules": rules, "prompt": codex_prompt(workbook["months"], rules), "rule_hash": fingerprint({"rules": rules, **({"status": workbook["state_mapping"]["version"]} if workbook.get("state_mapping") else {}), **({"item_policy": workbook["item_policy"]} if workbook.get("item_policy") else {}), "evidence": {
            metric: evidence(workbook, metric) for metric in rules
        }}), "mode": mode, "engine": reference["engine"] if reference else (
            "含分类口径 · 本地规则 SQL" if workbook.get("item_policy") else "模型校验异常 · 含本地回退" if fallback else "模型 SQL" if sql_generator and mode == "excel" and BUILTINS.intersection(rules) else "本地规则 SQL"
        ),
        "gaps": workbook["gaps"] if "gaps" in workbook else missing_evidence(workbook, rules),
        "strict_evidence": workbook.get("strict_evidence", False),
        "quality": quality,
        "unselected": {k: METRICS[k][0] for k in METRICS if k not in rules},
        "diagnostics": diagnostic_data, "metrics": results, "risks": risks, "issues": issues, "isolation": isolation,
        "metric_snapshot": [metric_snapshot(k, results[k], thresholds[k], workbook, rules[k]) for k in METRICS if k in rules],
    }
