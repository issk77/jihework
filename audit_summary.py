"""从已保存的稽核结果派生展示值、偏差分级、量价拆解与管理层结论，只读不改写记录。"""
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP
from math import isfinite, ulp

import audit
import evidence
import reproduction


def display(field, value):
    if value is None:
        return "未明确"
    if isinstance(value, list):
        return "、".join(map(str, value))
    options = audit.FIELDS.get(field, {}).get("options", {})
    return options.get(str(value).lower(), str(value))


def change_text(change):
    field = change.get("field")
    label = audit.FIELDS[field]["label"] if field else change["document"] + "原文"
    return f'{label} · {display(field, change["before"])} → {display(field, change["after"])}'


def findings(run):
    items = []

    def add(metric, category, message):
        items.append({"metric": metric, "category": category, "message": message})

    for metric in audit.run_definitions(run):
        result = run["metrics"][metric]
        if result.get("blocked"):
            add(metric, "未完成", result["blocked"])
            continue
        if not result.get("rows"):
            add(metric, "未完成", "没有可比较的分组，请检查期间和过滤条件。")
        for issue in result.get("document_issues", []):
            if issue.get("state") == "未识别":
                continue  # Listed together with the effective values in the field table.
            key = issue.get("field")
            message = issue["message"]
            if key:
                message += (f' · {audit.FIELDS[key]["label"]}，文档为{display(key, issue["value"])}，'
                            f'确认值为{display(key, issue["confirmed"])}。{issue["cell"]}「{issue["quote"]}」')
            add(metric, "文档核对", message)
        for kind, check in result.get("sql_checks", {}).items():
            model = kind == "model"
            name = "模型 SQL" if model else "报表 SQL"
            if "error" in check:
                add(metric, name, "未完成核验。" + check["error"] + (" 已使用本地 SQL。" if model else ""))
                continue
            rule, report = check["rule"], check.get("report", {})
            mismatch = rule["different"] or report.get("different")
            message = f'与确认口径不一致 {rule["different"]}/{rule["total"]} 组'
            if report:
                message += f'，与 Excel 不一致 {report["different"]}/{report["total"]} 组'
            if mismatch:
                examples = rule["examples"] or report["examples"]
                message += "。请核对 " + ("、".join(examples) or "SQL 额外返回的分组")
                if model:
                    message += "。已使用本地 SQL"
            else:
                message += "。仅说明本批数据结果一致"
            add(metric, name, message + "。")
    return items


def measure(key, spec, value, delta=False):
    if value is None:
        return "—"
    if isinstance(value, bool) or not isinstance(value, (int, float, Decimal, str)):
        return str(value)
    try:
        number = Decimal(str(value))
        if not number.is_finite():
            return str(value)
    except ArithmeticError:
        return str(value)
    unit = spec.get("unit") or ""
    precision = spec["precision"]
    if unit == "%":
        number *= 100
        unit = "个百分点" if delta else "%"
        precision = 4
    if precision:
        number = round_display(number, precision)
    sign = "+" if delta and number > 0 else ""
    return (sign + f"{number:,f}" + (" " if unit and unit != "%" else "") + unit)


def round_display(number, precision):
    try:
        return number.quantize(Decimal(1).scaleb(-precision), rounding=ROUND_HALF_UP)
    except ArithmeticError:
        return number


def severity(row):
    return row.get("severity") or ("正常" if row["status"] == "通过" else
                                   "重要" if row["status"] == "数值偏差" else "阻断")


def row_priority(row):
    # Magnitudes are comparable only within a metric.
    delta = row.get("difference")
    return (("阻断", "重要", "提示", "正常").index(severity(row)),
            -abs(Decimal(str(delta))) if delta is not None else 0, row["bucket"])


def examples(values):
    values = list(dict.fromkeys(values))
    return "、".join(values[:3]) + (f" 等 {len(values)} 项" if len(values) > 3 else "")


def rounding_note(rows):
    # Report the stored value only. A rounding boundary is a clue, not a diagnosis.
    for row in rows:
        if abs(Decimal(row["difference"])) != Decimal("0.01"):
            continue
        for field, label in (("expected", "重算"), ("reported", "报表")):
            value = row.get(field)
            if not isinstance(value, float):
                continue
            cents = abs(value) * 100
            if isfinite(cents) and abs(cents % 1 - 0.5) <= min(2 * ulp(cents), 1e-6):
                return (f'GMV · {row["bucket"]} 相差 0.01，{label}原值 {value} 接近半分舍入边界。'
                        '请核对原始精度，以及逐笔舍入与汇总后舍入的差别。')
    return ""


def review_notes(run, spec, result, wrong):
    label = spec["label"]
    business = result.get("sql_checks", {}).get("business", {})
    if "error" in business:
        yield f"{label} 的业务 SQL 未能完成核验，请查看 SQL 检查详情。"
    elif business:
        conflicts = []
        for key, source in (("rule", "确认口径"), ("report", "Excel")):
            check = business.get(key, {})
            if check.get("different"):
                conflicts.append(f'与{source}有 {check["different"]}/{check["total"]} 组不一致')
        if conflicts:
            yield f"{label} 的业务 SQL " + "，".join(conflicts) + "。请核对 SQL 的筛选和分组条件。"
    if (result.get("cloud_baseline") or {}).get("findings"):
        yield f"{label} 的模型 SQL 与本地重算有差异，请核对首次检查的规则和 SQL。"
    period = run.get("period", {})
    if (run["mode"] == "excel" and spec.get("grain") == "品类"
            and (period.get("excluded") or period.get("excluded_report"))):
        yield f'{label} 仅重算了 {examples(run["months"])}。品类报表没有月份列，请确认合计覆盖相同期间。'
    if spec["key"] == "gmv" and spec["precision"] == 2 and (note := rounding_note(wrong)):
        yield note


def price_volume(row, orders, precision):
    """以同月重算值为基期，先按对账精度取金额，客单价不提前舍入。"""
    if not orders or orders["status"] not in ("通过", "数值偏差") or "bounds" in orders:
        return {"reason": "缺少同月可比的有效订单数。"}
    try:
        q0, q1 = (Decimal(str(orders[k])) for k in ("expected", "reported"))
        if not all(q.is_finite() and q > 0 and q == q.to_integral_value() for q in (q0, q1)):
            return {"reason": "两侧有效订单数都须为正整数。"}
        amount = [round_display(Decimal(str(row[k])), precision) for k in ("expected", "reported")]
        total = Decimal(str(row["difference"]))
        if not total.is_finite() or amount[1] - amount[0] != total:
            return {"reason": "两侧金额与已记录差额不一致。"}
        p0, p1 = amount[0] / q0, amount[1] / q1
        volume = round_display((q1 - q0) * amount[0] / q0, precision)
        price = round_display((q0 * amount[1] - q1 * amount[0]) / q1, precision)
        # Δ量 × Δ价，显示时吸收两项分别舍入的尾差。
        interaction = total - volume - price
        return {"expected_orders": str(q0), "reported_orders": str(q1),
                "expected_price": str(round_display(p0, precision)),
                "reported_price": str(round_display(p1, precision)),
                "volume": str(volume), "price": str(price), "interaction": str(interaction)}
    except (ArithmeticError, KeyError):
        return {"reason": "缺少有效的金额或订单数。"}


def group_analysis(key, spec, row, orders):
    """只汇总已核对的候选贡献。每个维度独立解释同一差额。"""
    if "bounds" in row:
        return {"advice": "核对该组的标准上下限、适用期间和计量单位。"}
    if row["status"] != "数值偏差":
        return {"advice": f"检查{spec.get('grain', '分组')}列和{spec.get('column', spec['label'])}列的缺行、重复或空值。"}
    advice = {
        "orders": "核对订单状态的纳入范围和 order_id 去重规则。",
        "gmv": "核对商品金额、优惠金额及退款时间是否按约定的截止日汇总。",
        "units": "核对品类映射和数量列，逐笔检查有效订单是否漏计明细。",
        "conversion": "核对会话结果中的成功标记和 session_id 去重范围。",
    }
    item = {"advice": advice.get(key, "核对已审核 SQL 的分组字段和过滤条件。")}
    if key == "gmv":
        item["factors"] = price_volume(row, orders.get(row["bucket"]), spec["precision"])
    data = row.get("distribution") or {}
    if not data.get("trial") or row.get("distribution_error"):
        return item
    if key == "gmv" and "退款" in data["trial"]:
        item["advice"] = "核对同一 order_id 下的退款时间和退款金额，确认截止日之后的退款是否计入本月。"
    dimensions = []
    for name in ("订单状态", "品类", "日期", "会话结果"):
        group = data["dimensions"].get(name)
        if not group or not group.get("largest"):
            continue
        # values 包括「其余」合计，largest 保留折叠前的单项峰值。
        total = sum(Decimal(str(v["delta"])) for v in group["values"])
        total = round_display(total, spec["precision"])
        if total != Decimal(str(row["difference"])):
            continue
        dimensions.append({"name": name, "total": str(total), **group["largest"]})
    if dimensions:
        peak = max(abs(d["delta"]) for d in dimensions)
        item["dimensions"] = dimensions
        item["leaders"] = [d["name"] for d in dimensions if abs(d["delta"]) == peak]
        state = next((d for d in dimensions if d["name"] == "订单状态"), None)
        if state and "状态" in data["trial"] and state["delta"]:
            item["advice"] = {
                "gmv": "核对月报汇总时纳入的订单金额，检查正负号和抵扣方式。",
                "orders": "核对有效订单清单，按订单号比对状态和去重结果。",
                "units": "核对该品类的明细数量，检查汇总前是否按订单状态筛选。",
            }.get(key, item["advice"])
    return item


def trial_cause(key, spec, row, title, analysis):
    """仅在单一状态的纳入或排除能核回整组差额时，说明该状态的影响。"""
    if title == audit.ITEM_COUNT:
        return audit.item_count_evidence(row)
    reported = measure(key, spec, row["reported"])
    fallback = f"采用「{title}」时，{spec['label']}的试算结果为 {reported}，与报表一致。"
    data = row.get("distribution") or {}
    state = next((d for d in analysis.get("dimensions", []) if d["name"] == "订单状态"), None)
    if not state or data.get("trial") != title or "状态" not in title:
        return fallback
    changes = [v for v in data["dimensions"]["订单状态"]["values"] if v["delta"]]
    if len(changes) != 1 or changes[0]["label"] != state["label"]:
        return fallback
    before, after = changes[0].get("count"), changes[0].get("candidate_count")
    if before is None or after is None or bool(before) == bool(after):
        return fallback
    action = "计入" if after else "排除"
    count = after or before
    label = f"「{state['label']}」"
    delta = Decimal(str(row["difference"]))
    change = ("净增" if delta > 0 else "净减") + " " + measure(key, spec, abs(delta))
    if key == "gmv":
        return f"若{action} {count:,} 条{label}订单记录，当月 GMV 将{change}。"
    if key == "orders":
        expected = measure(key, spec, row["expected"])
        return f"试算{action}{label}订单后，有效订单数从 {expected}变为 {reported}。"
    if key == "units":
        return f"{label}订单涉及该品类 {count:,} 行明细，试算{action}后销量{change}。"
    return fallback


def conclusion(run, proofs=None):
    definitions = audit.run_definitions(run)
    covered, blocked, missing, top, policies = [], [], [], [], []
    totals, metrics = Counter(), []
    awaiting = 0
    gaps = defaultdict(list)
    unfinished, problems = [], []
    notes = []
    candidates = defaultdict(list)
    orders = {r["bucket"]: r for r in run["metrics"].get("orders", {}).get("rows", [])}
    analysis = {}
    if proofs is None:
        proofs = evidence.for_report(run)
    by_group = defaultdict(list)
    for item in proofs:
        for bucket in item["buckets"]:
            by_group[item["metric"], bucket].append(item)
    for key, spec in definitions.items():
        result = run["metrics"][key]
        label = spec["label"]
        rows = result.get("rows", [])
        analysis[key] = {r["bucket"]: group_analysis(key, spec, r, orders)
                         for r in rows if r["status"] != "通过"}
        if policy := spec.get("item_policy"):
            custom = "、".join(f"{k}→{v}" for k, v in policy["classes"].items())
            policies.append(label + " 排除" + "、".join(policy["exclude"]) +
                            ("，从商品金额扣除相应行金额" if key == "gmv" else "") +
                            ("。自定义分类 " + custom if custom else ""))
        counts = Counter(map(severity, rows))
        totals.update(counts)
        awaiting += sum(r.get("retest", {}).get("status") == "待复验" for r in rows)
        investigate = [r for r in rows if r.get("judgment", {}).get("verdict") != "误报"
                       and r.get("retest", {}).get("status") not in ("待复验", "已复验")]
        wrong = [r for r in rows if r["status"] == "数值偏差" and r.get("difference") is not None]
        peak = max(wrong, key=lambda r: abs(Decimal(r["difference"])), default=None)
        reason = "" if rows else result.get("blocked") or "无可比分组，请核对期间和过滤条件"
        metrics.append({"key": key, "label": label, "passed": counts["正常"], "blocked": counts["阻断"],
                        "deviations": len(wrong), "important": counts["重要"], "reason": reason,
                        "peak": peak["bucket"] if peak else "",
                        "delta": measure(key, spec, peak["difference"], True) if peak else "—"})
        if not rows:
            blocked.append(label + " · " + reason)
            unfinished.append(f"核对{label}，{reason}")
            continue
        covered.append(f"{label} {len(rows)} 组")
        notes.extend(review_notes(run, spec, result, wrong))
        if not result.get("sql_checks", {}).get("business", {}).get("rule"):
            missing.append(label)
        aliases = {link["alias"]: link["standard"] for link in (result.get("aliases") or {}).get("links", [])}
        for row in investigate:
            if severity(row) != "阻断":
                continue
            name = row["bucket"]
            if row["status"] == "重算缺行" and name in aliases:
                gaps["品类映射"].append(f"{name} → {aliases[name]}")
            elif row["status"] == "报表缺行":
                gaps[f"{name} 报表缺行"].append(label)
            else:
                gaps[label + " · " + row["status"]].append(name)
        # 人工标注只影响待办，不改变摘要覆盖的偏差组。
        for row in sorted(wrong, key=row_priority)[:3]:
            bucket = row["bucket"]
            exact = [p["title"] for p in by_group[key, bucket] if p["state"] == "可复现"]
            proof = next(iter(by_group[key, bucket]), {})
            state = proof.get("state", "待定位")
            title = proof.get("title", spec["evidence_hint"])
            cause = "证据不足，原因待核实"
            if len(exact) > 1:
                title = "、".join(exact)
                cause = audit.MULTIPLE_CAUSES + "。" + title + "。"
                if audit.ITEM_COUNT in exact:
                    cause += audit.item_count_evidence(row)
                checks = {t["title"]: t for t in result.get("trials", [])}
                analysis[key][bucket]["advice"] = " ".join(
                    f"「{name}」使原通过的 {len(checks[name]['regressions'])} 组转差。{checks[name]['advice']}"
                    for name in exact if checks.get(name, {}).get("advice"))
            elif state == "可复现":
                cause = trial_cause(key, spec, row, title, analysis[key][bucket])
            elif state != "待定位":
                cause = f"{state} · {title}，原因待核实"
            direction = row.get("outcome") or ("报表偏高" if Decimal(str(row["difference"])) > 0 else "报表偏低")
            top.append((row_priority(row)[0], {
                "key": key, "label": label, "bucket": bucket, "direction": direction,
                "delta": measure(key, spec, row["difference"], True), "state": state, "title": title,
                "cause": cause, "advice": analysis[key][bucket]["advice"],
                "verdict": row.get("judgment", {}).get("verdict", "")}))
        pending = [r for r in investigate if r["status"] == "数值偏差" and r.get("difference") is not None]
        matched = Counter()
        ambiguous = []
        for row in sorted(pending, key=row_priority):
            bucket = row["bucket"]
            exact = [p["title"] for p in by_group[key, bucket] if p["state"] == "可复现"]
            if len(exact) > 1:
                ambiguous.append(f"{label} · {bucket}，{audit.MULTIPLE_CAUSES}。{'、'.join(exact)}。")
                continue
            proof = next(iter(by_group[key, bucket]), None)
            state, title = (proof["state"], proof["title"]) if proof else ("待定位", spec["evidence_hint"])
            if state == "可复现":
                matched[title] += 1
        if ambiguous:
            problems.append((min(row_priority(r)[0] for r in pending), ambiguous[0]))
        if matched:
            title, n = matched.most_common(1)[0]
            trial = next((t for t in result.get("trials", []) if t["title"] == title), {})
            candidates[title].append((label, n, trial.get("regressions")))
        elif pending and not ambiguous:
            problems.append((min(row_priority(r)[0] for r in pending), f"{label} · {spec['next_check']}"))
    groups = sum(totals.values())
    passed, stopped = totals["正常"], totals["阻断"]
    deviations = totals["重要"] + totals["提示"]
    status = ("无法完成" if not groups or stopped == groups else "存在阻断" if blocked or stopped
              else "存在偏差" if deviations else "数值通过")
    coverage = list(unfinished)
    for kind, items in gaps.items():
        if kind.endswith(" 报表缺行"):
            coverage.append(f"核对 {kind.removesuffix(' 报表缺行')} 的报表是否缺少{examples(items)}。")
        else:
            coverage.append(f"核对{kind}，{examples(items)}。")
    actions = []
    if run.get("unverifiable"):
        actions.append("核对无法复验的原报告、分组和口径。")
    if awaiting:
        actions.append(f"{awaiting} 组已标记修复，请按原口径和期间复跑，确认原分组通过。")
    for title, entries in sorted(candidates.items(), key=lambda pair: -sum(n for _, n, _ in pair[1])):
        count = sum(n for _, n, _ in entries)
        impact = sum(len(changes or []) for _, _, changes in entries)
        warning = f"。原通过组中有 {impact} 组会转差" if impact else ""
        if any(changes is None for _, _, changes in entries):
            warning += "。历史记录缺少完整的转差统计"
        names = examples(label for label, _, _ in entries)
        actions.append(f"核对{names}的取数逻辑。「{title}」可复现 {count} 组差额，原因待核实{warning}。")
    for _, text in sorted(problems, key=lambda pair: pair[0]):
        # Keep missing months next to the numeric checks for the same metric.
        label = text.split(" · ", 1)[0]
        related = [note for note in coverage if label in note]
        actions.append(text + "".join(related))
        coverage = [note for note in coverage if note not in related]
    actions.extend(coverage)
    if not actions and (deviations or stopped):
        actions.append("核对人工判定与复验记录。")
    if not actions:
        actions.append("请先核实以上提示，再确认本次结论。" if notes else "核对覆盖范围与依据，保存本次结果。")
    uncovered = sorted(run["metrics"].keys() - definitions.keys())
    scope = "覆盖 " + ("、".join(covered) or "无可比分组") + "。"
    if uncovered:
        scope += "未选指标 " + "、".join(run.get("unselected", {}).get(k, k) for k in uncovered) + "。"
    if run.get("baseline_info", {}).get("standard"):
        scope += "按逐组边界判定，绝对与相对容差不扩大边界。仅按重要性阈值划分越界级别。"
    if run["mode"] != "excel":
        scope += "本次为非业务报表来源，未核验生产报表。"
    elif missing:
        scope += "未核验业务 SQL 的指标包括 " + "、".join(missing) + "。"
    scope += "未覆盖所选期间之外的数据及生产任务的实际执行过程。"
    if run.get("isolation", {}).get("count"):
        scope += f"已隔离 {run['isolation']['count']} 行，仅覆盖保留行。"
    rate = f"{passed/groups:.1%}" if groups else "—"
    snapshot = "订单状态为导入时点快照，跨期退款或状态回滚可能影响归月。"
    highlights = [v for _, v in sorted(top, key=lambda v: v[0])[:3]]
    return {"snapshot": snapshot, "analysis": analysis, "highlights": highlights, "queries": reproduction.queries(run),
            "refund_warning": (run.get("refund_timing") or {}).get("warning", ""),
            "period": audit.period_text(run), "scope": scope, "policies": policies, "status": status,
            "groups": groups, "rate": rate, "passed": passed, "stopped": stopped, "important": totals["重要"],
            "awaiting": awaiting, "notices": totals["提示"], "deviations": deviations, "metrics": metrics, "missing_sql": missing,
            "summary": f"{status} · 覆盖 {groups} 组，通过 {passed} 组，通过率 {rate}。偏差 {deviations} 组，阻断 {stopped} 组，未完成 {len(blocked)} 项指标。",
            "blocked": blocked, "top": [[v[k] for k in ("label", "bucket", "delta", "state", "title")] for v in highlights],
            "ranking": "先列重要偏差，同级按指标顺序列示，同一指标内按绝对差额排序。试算吻合仅说明数值一致，实际原因仍需核实。",
            "review_notes": notes, "actions": actions[:3], "action": " ".join(actions[:3]),
            "retest": "标记已修复后，按原工作簿路径、报表模式、期间、业务时点、字段映射、指标口径、判定边界、容差和隔离条件复跑。原分组须再次出现且状态为通过，以两次报告为证。"}
