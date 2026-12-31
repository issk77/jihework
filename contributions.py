"""将订单状态、品类、日期等维度贡献与分组重算值对账，并支持导出命中分组的全量来源行。"""
from collections import defaultdict
from contextlib import closing
from decimal import Decimal, ROUND_HALF_UP
import re
import sqlite3
from uuid import uuid4

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell

import audit
import operations
from workbook_layout import location


class NonAdditive(ValueError):
    """Membership is known, but the aggregate has no supported per-row projection."""


def custom_query(metric, *, membership=False):
    # Approved templates have one FROM, one GROUP BY, and no nested SELECT.
    spec = audit.DEFINITIONS[metric]
    sql = spec["sql"].strip().removesuffix(";")
    masked = re.sub(r"'(?:[^']|'')*'", lambda m: "_" * len(m[0]), sql)
    if len(re.findall(r"\bselect\b", masked, re.I)) != 1 or re.match(r"with\b", masked, re.I):
        raise ValueError("嵌套查询无法唯一定位贡献行，请核对已审核的 SQL 和分组重算值。")
    match = re.fullmatch(r"\s*select\s+(.+?)\s+as\s+bucket\s*,\s*(.+?)"
                         r"\s+as\s+value\s+from\s+(.+?)\s+group\s+by\s+bucket\s*", masked, re.I | re.S)
    if not match:
        raise ValueError("无法识别已审核的分组查询。")
    bucket, source = (sql[slice(*match.span(k))] for k in (1, 3))
    items = bool(re.search(r"\bjoin\s+items\b", match[3], re.I))
    alias = "i" if items else source.split()[1]
    role = {"i": "04", "s": "06", "r": "05", "o": "03"}.get(alias.lower())
    if not role or "time" not in spec.get("review", {}):
        raise ValueError("自定义口径缺少已确认的时间字段或来源。")
    expr = "NULL"
    if not membership:
        agg = re.fullmatch(r"(sum|count|avg)\s*\((.+)\)", match[2], re.I | re.S)
        if not agg or re.search(r"\b(distinct|sum|count|avg|min|max)\b", agg[2], re.I):
            raise NonAdditive("此自定义公式无法安全分摊至源行，可导出参与汇总的来源行。")
        start = match.start(2)
        expr = sql[start+agg.start(2):start+agg.end(2)]
        if agg[1].lower() == "count":
            expr = "1" if expr.strip() == "*" else f"CASE WHEN ({expr}) IS NULL THEN 0 ELSE 1 END"
        elif agg[1].lower() == "avg":
            expr = f"1.0 * ({expr}) / COUNT({expr}) OVER (PARTITION BY {bucket})"
    parent = "o.rowid" if items else "NULL"
    return role, spec["review"]["time"], f"SELECT {bucket}, {alias}.rowid, {parent}, {expr} FROM {source}"


def projection(book, metric, rule, extra=(), *, count_items=False):
    calc = audit.DEFINITIONS[metric].get("calculation")
    if calc:
        role = audit.config.ROLES[calc["source"]]
    else:
        return custom_query(metric)
    sql = audit.compile_query(metric, rule, book["months"], extra, lineage=True, count_items=count_items,
                              policy=book.get("item_policy", {}).get(metric))
    return role, rule.get("time_field", "会话时间"), sql


def source(book, role, pos):
    index = book["row_numbers"][role][pos-1]
    table, fields = audit.SOURCES[role]
    return {**book["raw_rows"][role][index], **dict(zip(fields, book["sources"][table][pos-1]))}


def categories(book):
    result = {}
    products = dict(book["sources"].get("products", []))
    for i, (order, product, category, *_) in enumerate(book["sources"].get("items", [])):
        if i % 4096 == 0:
            operations.check()
        label = category or products.get(product)
        if label:
            result[order] = label if result.get(order, label) == label else "多品类"
    return result


def dimensions(book, role, pos, parent, time, labels, bucket, grain):
    record = source(book, role, pos)
    order = source(book, "03", parent) if parent else record
    result = {}
    if "订单状态" in order:
        result["订单状态"] = order["订单状态"]
    if role == "06":
        result["会话结果"] = record["会话结果"]
    result["日期"] = str(order.get(time) or "")[:10]
    for name in audit.CATEGORIES:
        own = name in book["layout"][role]["fields"]
        inherited = parent and name in book["layout"]["03"]["fields"]
        if own or inherited:
            result[name] = record.get(name) if own else order.get(name)
    if grain == "品类":
        result["品类"] = bucket
    elif role == "03" and labels:
        result["品类"] = record.get("品类") or labels.get(record["order_id"])
    return result


def reconcile(value, expected, precision):
    quantum = Decimal(1).scaleb(-precision)
    def rounded(x):
        return Decimal(str(x)).quantize(quantum, rounding=ROUND_HALF_UP)
    if expected is None or rounded(value) != rounded(expected):
        raise ValueError("逐行贡献与本次重算值不一致，请核对口径并重新运行。")


def summarize(groups, row, trial, precision):
    output = {}
    for name, values in groups.items():
        if len(values) == 1 and "（空）" in values:
            continue
        ordered = sorted(values.items(), key=lambda item: (-abs(item[1][0]), item[0]))
        total = sum(v[0] for v in values.values())
        reconcile(total, row["expected"], precision)
        if trial:
            reconcile(sum(v[2] for v in values.values()), row["reported"], precision)
        peak, nums = max(ordered, key=lambda item: abs(item[1][2]-item[1][0]))
        lines = ordered[:20]
        if len(ordered) > 20:
            lines.append((f"其余 {len(ordered)-20} 项合计", [sum(col) for col in zip(*(v for _, v in ordered[20:]))]))
        output[name] = {
            "largest": {"label": peak, "delta": float(nums[2]-nums[0])} if trial else None,
            "values": [{"label": key, "value": float(v), "count": n, "share": float(v/total) if total else None,
                        "candidate": float(w) if trial else None, "candidate_count": m if trial else None,
                        "delta": float(w-v) if trial else None} for key, (v, n, w, m) in lines]}
    return {"dimensions": output, "trial": trial[0] if trial else None}


def attach(db, book, metric, rule, result):
    rows = {r["bucket"]: r for r in result["rows"] if r["status"] == "数值偏差"}
    if not rows:
        return
    operations.stage("核对维度贡献 · " + audit.METRICS[metric][0])
    trials = result.get("group_trials", {})
    plans = {None: set(rows)}
    for bucket in rows.keys() & trials.keys():
        plans.setdefault(trials[bucket][0], set()).add(bucket)
    groups = {key: defaultdict(lambda: defaultdict(lambda: [Decimal(0), 0, Decimal(0), 0])) for key in rows}
    labels = categories(book) if audit.DEFINITIONS[metric].get("calculation", {}).get("source") == "orders" else {}
    for title, keys in plans.items():
        _, alternative, extra, _ = trials[next(iter(keys))] if title else (None, rule, (), None)
        idx = 2 if title else 0
        try:
            role, time, sql = projection(book, metric, alternative, extra, count_items=title == audit.ITEM_COUNT)
            with audit.guarded_cursor(db, sql) as cursor:
                for bucket, pos, parent, value in cursor:
                    key = str(bucket)
                    if key not in keys:
                        continue
                    fields = dimensions(book, role, pos, parent, time, labels, key, audit.DEFINITIONS[metric]["grain"])
                    for name, label in fields.items():
                        nums = groups[key][name][str(label or "（空）")]
                        nums[idx] += Decimal(str(value or 0))
                        nums[idx+1] += 1
        except (sqlite3.Error, ValueError, ArithmeticError) as error:
            operations.check()
            for key in keys:
                rows[key]["distribution_error"] = "无法核对逐行贡献。" + str(error)
    for key, row in rows.items():
        if "distribution_error" not in row:
            try:
                row["distribution"] = summarize(groups[key], row, trials.get(key), audit.METRICS[metric][4])
            except (ValueError, ArithmeticError) as error:
                row["distribution_error"] = str(error)



def collect(db, book, metric, rule, bucket, expected, extra=(), *, count_items=False):
    role, time, sql = projection(book, metric, rule, extra, count_items=count_items)
    amounts = defaultdict(Decimal)
    with audit.guarded_cursor(db, sql) as cursor:
        for key, pos, _, amount in cursor:
            if str(key) == bucket:
                amounts[book["row_numbers"][role][pos-1]] += Decimal(str(amount or 0))
    if expected is not None or amounts:
        reconcile(sum(amounts.values()), expected, audit.METRICS[metric][4])
    return role, time, amounts


def group_rows(base, book, metric, rule, bucket, role, time, included, candidate):
    """Use source identity, never business ID alone, to decide membership."""
    table, fields = audit.SOURCES[role]
    grain = audit.DEFINITIONS[metric]["grain"]
    live = set(book["row_numbers"][role])
    products = dict(base["sources"].get("products", []))
    orders, original = {}, {}
    if role in ("03", "04"):
        for idx, data in zip(base["row_numbers"]["03"], base["sources"]["orders"]):
            original.setdefault(data[0], (idx, dict(zip(audit.SOURCES["03"][1], data))))
        for idx, data in zip(book["row_numbers"]["03"], book["sources"]["orders"]):
            orders.setdefault(data[0], (idx, dict(zip(audit.SOURCES["03"][1], data))))
    policy = book.get("item_policy", {}).get(metric)
    for seq, (index, data) in enumerate(zip(base["row_numbers"][role], base["sources"][table])):
        if seq % 4096 == 0:
            operations.stage(f"整理本组来源 · 已检查 {seq:,} 行")
        record = dict(zip(fields, data))
        order_id = record.get("order_id")
        parent, order = orders.get(order_id, original.get(order_id, (None, {})))
        if role != "04":
            order = record
        month = (order.get(time) or "")[:7]
        if index not in included and index not in candidate:
            if grain == "月份" and month != bucket and month in book["months"]:
                continue
            if grain == "品类":
                by_product = rule.get("category_source") == "products" or (
                    metric not in audit.BUILTINS and "02" in audit.DEFINITIONS[metric]["required"])
                label = products.get(record["product_id"]) if by_product else record["品类"]
                if (label or "未映射品类") != bucket:
                    continue
        if index in included:
            reason = ""
        elif index not in live or (role == "04" and order_id in original and order_id not in orders):
            reason = "隔离"
        elif role == "04" and parent is None:
            reason = "未关联订单"
        elif role == "03" and rule.get("deduplicate") and index != parent:
            reason = "去重"
        elif month not in book["months"] or (grain == "月份" and month != bucket):
            reason = "期间外"
        elif "states" in rule and order.get("订单状态") not in rule["states"]:
            reason = "订单状态不符"
        elif role == "06" and rule.get("deduplicate"):
            reason = "去重"
        elif role == "04" and policy:
            reason = "明细分类排除"
        else:
            reason = "未满足口径筛选或关联条件"
        sheet, number = location(base["layout"][role]["sheet"], index)
        filename = base["sheet_files"].get(sheet, base["name"])
        values = [filename, sheet.removeprefix(filename + " / "), number, reason, included.get(index), candidate.get(index)]
        if role == "04":
            ref, line = location(base["layout"]["03"]["sheet"], parent) if parent is not None else ("", None)
            raw = base["raw_rows"]["03"].get(parent, {})
            values.extend([ref, line, raw.get("订单状态"), raw.get(time)])
        yield reason, values, base["raw_rows"][role][index]


def safe_cell(sheet, value):
    if isinstance(value, str):
        cell = WriteOnlyCell(sheet, value=value)
        cell.data_type = "s"
        return cell
    return value


def export(directory, base, run, metric, bucket, candidate_index=0):
    result = run["metrics"].get(metric, {})
    row = next((r for r in result.get("rows", []) if r["bucket"] == bucket), None)
    if not row or metric not in audit.METRICS:
        raise ValueError("找不到可导出的对账组。")
    base = audit.map_statuses(audit.select_period(base, run["months"]), run.get("state_mapping", {}).get("mapping", {}))
    base["item_policy"] = run.get("item_policy", {})
    rule = run["rules"][metric]
    book, _ = audit.isolate_rows(base, run["issues"], run["isolation"]["conditions"])
    if (base["source_hash"] != run["source_hash"] or
            (metric not in audit.BUILTINS and result["sql"] != audit.compile_query(metric, rule, run["months"]))):
        raise ValueError("源数据已变化，请重新运行。")
    alternatives = row.get("alternatives", [])
    if type(candidate_index) is not int or not 0 <= candidate_index <= len(alternatives):
        raise ValueError("请选择本组已复现的候选。")
    trial = (alternatives[candidate_index - 1]["trial"] if candidate_index
             else result.get("group_trials", {}).get(bucket))
    operations.stage("核对分组与候选贡献")
    note = ""
    with closing(audit.make_db(book)) as db:
        try:
            role, time, included = collect(db, book, metric, rule, bucket, row["expected"])
        except NonAdditive:
            # Preserve the exact JOIN/WHERE. Never present an invented allocation as a contribution.
            if audit.query(db, result["sql"]).get(bucket) != row["expected"]:
                raise ValueError("原口径复算结果已变化，请重新运行。")
            role, time, sql = custom_query(metric, membership=True)
            with audit.guarded_cursor(db, sql) as cursor:
                included = {book["row_numbers"][role][pos-1]: None for key, pos, _, _ in cursor if str(key) == bucket}
            note = "此自定义公式无法逐行分摊。纳入行按原 SQL 筛选，贡献列留空，请核对组重算值。"
        candidate = collect(db, book, metric, trial[1], bucket, row["reported"], trial[2],
                            count_items=trial[0] == audit.ITEM_COUNT)[2] if trial else {}
    mapping = base["layout"][role]["fields"]
    fields = sorted(mapping, key=mapping.get)
    if role == "04" and "单价" in next(iter(base["raw_rows"][role].values()), {}):
        fields.append("单价")
    headers = ["原始文件", "工作表", "行号", "排除原因", "重算贡献", "候选贡献"]
    if role == "04":
        headers.extend(["订单来源表", "订单行号", "订单状态（原值）", time + "（订单原值）"])
    headers.extend(f + "（原值）" for f in fields)
    directory.mkdir(parents=True, exist_ok=True)
    path = directory / f"分组对账-{run['id']}-{uuid4().hex[:10]}.xlsx"
    temp = path.with_suffix(".part")
    output = Workbook(write_only=True)
    summary = output.create_sheet("对账说明")
    counts, reasons, sheets = {"纳入行": 0, "排除行": 0}, defaultdict(int), {}

    def new_sheet(name, part=0):
        sheet = sheets[name] = output.create_sheet(name + (str(part+1) if part else ""))
        sheet.freeze_panes = "D2"
        for column in "ABCDEF":
            sheet.column_dimensions[column].width = 22
        sheet.append(headers)

    operations.stage(f"生成 Excel · 本组纳入 {len(included):,} 行", seal=True)
    try:
        for name in counts:
            new_sheet(name)
        for reason, values, raw in group_rows(base, book, metric, rule, bucket, role, time, included, candidate):
            name = "排除行" if reason else "纳入行"
            if reason:
                reasons[reason] += 1
            if counts[name] and counts[name] % 1048575 == 0:
                new_sheet(name, counts[name] // 1048575)
            sheet = sheets[name]
            for field in fields:
                value = raw.get(field)
                if field.endswith("_id") and type(value) in (int, float):
                    value = str(value)
                values.append(value)
            sheet.append([safe_cell(sheet, v) for v in values])
            counts[name] += 1
        summary.column_dimensions["A"].width = 28
        summary.column_dimensions["B"].width = 72
        for label, value in [("运行", run["id"]), ("指标", audit.METRICS[metric][0]), ("分组", bucket),
                             ("期间", "、".join(run["months"])), ("重算值", row["expected"]),
                             ("纳入合计", sum(included.values()) if included and not note else None),
                             ("命中候选", trial[0] if trial else "无"), ("候选合计", sum(candidate.values()) if trial else None),
                             ("说明", note or "贡献分布，不证明错误来源。候选贡献仅作试算。"),
                             *counts.items(), *reasons.items()]:
            summary.append([label, safe_cell(summary, value)])
        output.save(temp)
        temp.replace(path)
    finally:
        output.close()
        temp.unlink(missing_ok=True)
    return {"path": str(path), "included": counts["纳入行"], "excluded": counts["排除行"], "reasons": dict(reasons), "note": note}
