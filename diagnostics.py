"""计算排除行影响和单元格级偏差定位，并统一报告与看板共用的诊断表格。"""
from collections import defaultdict
from decimal import Decimal

from openpyxl.utils import get_column_letter

import audit
from audit_summary import measure


def filename(book, sheet, report=False):
    if report and book.get("report_file"):
        return book["report_file"]
    return book.get("sheet_files", {}).get(sheet, book["name"])


def isolation_context(key, selected):
    rows = {(i["role"], (i["sheet"], i["row"])) for i in selected}
    prefix = f'{selected[0]["cell"]} 所在行' if len(rows) == 1 else "隔离行"
    blocked = next((i for i in selected if i["severity"] == "阻断" and key in i["metrics"]), None)
    return prefix, {role for role, _ in rows}, blocked


def isolation_reason(spec, key, field, context, direction, delta, prior, current):
    prefix, roles, issue = context
    if prior.get("blocked") or current.get("blocked"):
        if prior.get("blocked") and issue:
            return f'{issue["cell"]} 的{issue["field"]}{issue["problem"]}，隔离前无法计算。'
        return "隔离后缺少可用数据，无法比较。" if current.get("blocked") else "隔离前无法计算差额。"
    if direction == "分组消失":
        return f"{prefix}移除后，该组没有剩余记录。"
    if direction == "新增分组":
        return "隔离后该组首次出现。"
    if delta is None:
        return "隔离前后有一侧缺少有效数值。"
    amount = measure(key, spec, abs(Decimal(delta)), True).lstrip("+")
    change = "增加" if Decimal(delta) > 0 else "减少"
    if field == "reported":
        return f"移除报表行后，报表值{change} {amount}。"
    if key == "units":
        if Decimal(delta) > 0:
            return f"{prefix}原先抵减了 {amount}，移除后销量回升。"
        return f"{prefix}原先计入 {amount}，移除后销量减少。"
    if key == "orders":
        return f"隔离后，符合口径的订单{change} {amount}。"
    if key == "gmv" and roles == {"05"}:
        return f"移除退款记录后，退款{'少扣' if change == '增加' else '多扣'} {amount}。"
    if key == "gmv":
        return f"{prefix}原先{'抵减' if change == '增加' else '贡献'}了 {amount}，移除后 GMV {change}。"
    if key == "conversion":
        return f"隔离后，成功会话占比{change} {amount}。"
    return f"移除相关记录后，重算值{change} {amount}。"


def isolation_changes(original, rules, results, before, issues):
    changes = []
    for key, rule in rules.items():
        spec = audit.DEFINITIONS[key]
        if not isinstance(rule, dict):
            continue
        roles = set(audit.required_fields(original, key, rule)) | {spec["report"]}
        selected = [i for i in issues if i["isolated"] and i["role"] in roles]
        if not selected:
            continue
        prior, current = before["metrics"][key], results[key]
        left = {r["bucket"]: r for r in prior.get("rows", [])}
        right = {r["bucket"]: r for r in current.get("rows", [])}
        by_field = {field: [i for i in selected if (i["role"] in audit.REPORTS) == (field == "reported")]
                    for field in ("expected", "reported")}
        contexts = {field: isolation_context(key, items or selected) for field, items in by_field.items()}
        spec = {**spec, **audit.unit_info(original, key)}
        for bucket in sorted(left.keys() | right.keys() or {"全部"}):
            a, b = left.get(bucket, {}), right.get(bucket, {})
            old = prior.get("blocked") or a.get("status", "无分组")
            new = current.get("blocked") or b.get("status", "无分组")
            for field, label in (("expected", "重算值"), ("reported", "报表值")):
                prev, now = a.get(field), b.get(field)
                if field == "reported" and (prior.get("blocked") or current.get("blocked")):
                    continue
                delta = None
                if prev is not None and now is not None:
                    delta = audit.compare({bucket: prev}, {bucket: now}, spec["precision"])[0]["difference"]
                if delta is not None:
                    change = Decimal(delta)
                    if not change:
                        continue
                    direction = "上升" if change > 0 else "下降"
                elif prev == now and old == new and not prior.get("blocked"):
                    continue
                elif prior.get("blocked") or current.get("blocked"):
                    direction = "不可量化"
                elif prev == now:
                    continue
                elif not a or not b or ("报表缺行" if field == "reported" else "重算缺行") in (old, new):
                    direction = "新增分组" if now is not None else "分组消失"
                else:
                    direction = "不可量化"
                reason = isolation_reason(spec, key, field, contexts[field], direction, delta, prior, current)
                changes.append({"metric": key, "bucket": bucket, "field": label, "before": prev, "after": now,
                                "direction": direction, "delta": delta, "basis": reason})
    return changes


def source_index(book, key, rows, rule):
    # Only index entities already selected by the ranked, bounded drilldown query.
    wanted = {item["id"] for row in rows for item in row.get("drilldown", {}).get("items", [])}
    found = defaultdict(list)
    if not wanted:
        return found
    calc = audit.DEFINITIONS[key].get("calculation", {})
    roles = {"orders": ["03"], "items": ["04", "03"], "sessions": ["06"]}.get(calc.get("source"), [])
    if "refund_cutoff" in rule:
        roles.append("05")
        if book.get("item_policy", {}).get(key):
            roles.append("04")
    for role in roles:
        table, columns = audit.SOURCES[role]
        if table not in book["sources"]:
            continue
        identity = list(columns).index("session_id" if role == "06" else "order_id")
        mapping = book["layout"][role]
        for n, row in zip(book["row_numbers"][role], book["sources"][table]):
            entity = str(row[identity])
            if entity in wanted and len(found[entity]) < 12:
                sheet, number = audit.layout.location(mapping["sheet"], n)
                found[entity].append((role, {**mapping, "sheet": sheet}, number, dict(zip(columns, row))))
    if rule.get("category_source") == "products":
        products = defaultdict(list)
        for entity, entries in found.items():
            for role, _, _, values in entries:
                if role == "04":
                    products[str(values["product_id"])].append((entity, values))
        for n, (pid, category) in zip(book["row_numbers"]["02"], book["sources"]["products"]):
            for entity, values in products.get(str(pid), []):
                values["标准品类"] = category
                mapping = book["layout"]["02"]
                sheet, number = audit.layout.location(mapping["sheet"], n)
                found[entity].append(("02", {**mapping, "sheet": sheet}, number, {"品类": category}))
    return found


def deviation_locations(book, rules, results):
    traces = []
    for key, rule in rules.items():
        spec = audit.DEFINITIONS[key]
        rows = [r for r in results[key].get("rows", []) if r["status"] == "数值偏差"]
        index = source_index(book, key, rows, rule)
        for row in rows:
            bucket = row["bucket"]
            for location in row["cells"]:
                sheet, cell = location.rsplit("!", 1)
                traces.append({"metric": key, "bucket": bucket, "kind": "报表偏差",
                               "file": filename(book, sheet, True), "sheet": sheet, "cell": cell,
                               "row": int(cell.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ")),
                               "field": spec["column"], "value": row["reported"],
                               "basis": f'重算 {row["expected"]}，报表减重算 {row["difference"]}。{row["reason"]}'})
            drill = row.get("drilldown", {})
            for item in drill.get("items", []):
                if len(traces) >= audit.MAX_DETAIL_ROWS:
                    break
                for role, mapping, n, values in index[item["id"]]:
                    if role == "06" and str(values["会话时间"])[:7] != bucket:
                        continue
                    if role in ("02", "04") and spec["grain"] == "品类":
                        categories = {values.get("标准品类") or "未映射品类"}
                        if role == "02" or rule["category_source"] == "items":
                            categories = {values.get("品类") or "未映射品类"}
                        elif drill["measure"] == "试算减重算":
                            categories.add(values.get("品类"))
                        if bucket not in categories:
                            continue
                    fields = {"02": ["品类"], "03": ["订单状态", rule.get("time_field"), "支付时间"],
                              "04": ["品类", "数量"] if key == "units" else ["行金额"],
                              "05": ["退款时间", "退款金额"], "06": ["会话结果", "会话时间"]}[role]
                    if key not in audit.BUILTINS and role in ("03", "04"):
                        fields = (fields if role == "03" else ["品类"]) + spec["required"].get(role, [])
                    if "refund_cutoff" in rule and role == "03":
                        fields.extend(["商品金额", "优惠金额", "运费"])
                    names = [f for f in dict.fromkeys(fields) if f in mapping["fields"] and values.get(f) is not None]
                    if not names:
                        continue
                    cells = [get_column_letter(mapping["fields"][f]) + str(n) for f in names]
                    sheet = mapping["sheet"]
                    traces.append({"metric": key, "bucket": bucket, "kind": "关联明细",
                                   "file": filename(book, sheet), "sheet": sheet, "row": n,
                                   "cell": "、".join(cells), "field": "、".join(names),
                                   "value": "、".join(str(values[f]) for f in names),
                                   "basis": f'按{"会话" if role == "06" else "订单及商品" if role == "02" else "订单"}关联，'
                                            f'该 ID 的{drill["measure"]}为 {item["value"]}。{drill["note"]}'})
    return traces


def build(original, book, rules, results, issues, before):
    impact = isolation_changes(original, rules, results, before, issues) if before else []
    locations = deviation_locations(book, rules, results)
    effects = {(i["metric"], i["bucket"]): i for i in impact if i["delta"] is not None}
    for trace in locations:
        effect = effects.get((trace["metric"], trace["bucket"]))
        if effect and trace["kind"] == "报表偏差":
            trace["basis"] += " " + effect["basis"]
    return {"impact": impact, "locations": locations}


def tables(run, selection=None):
    """Share display units and scope across the dashboard and portable reports."""
    info = run.get("diagnostics", {})
    specs = audit.run_definitions(run)
    result = []
    if run.get("isolation", {}).get("count") and info:
        rows = []
        for item in info["impact"]:
            key = item["metric"]
            values = [measure(key, specs[key], item[k], k == "delta") for k in ("before", "after", "delta")]
            rows.append([specs[key]["label"], item["bucket"], item["field"], *values[:2],
                         item["direction"], values[2], item["basis"]])
        result.append({"title": "隔离影响", "note": "变化幅度 = 隔离后 − 未隔离。" if rows else "隔离前后未观察到指标变化。",
                       "headers": ["指标", "分组", "比较项", "未隔离", "隔离后", "方向", "变化幅度", "定位依据"], "rows": rows})
    rows = [[specs[i["metric"]]["label"], i["bucket"], i["kind"], i["file"], i["sheet"], i["row"],
             i["cell"], i["field"], i["value"], i["basis"]] for i in info.get("locations", [])
            if selection is None or (i["metric"], i["bucket"]) in selection]
    if rows:
        result.append({"title": "偏差定位", "note": "报表单元格可直接核对。关联明细按下钻贡献选取，同一 ID 的贡献不可重复相加。试算吻合仍需核实业务取数逻辑。",
                       "headers": ["指标", "分组", "证据", "文件", "工作表", "行号", "单元格", "字段", "数据值", "定位依据"], "rows": rows})
    return result
