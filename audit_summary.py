"""Shared decisions and display values. Never modify the recorded audit."""
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP
from math import isfinite, ulp

import audit
import evidence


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
    if key == "conversion" and unit == "%":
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


def conclusion(run, proofs=None):
    definitions = audit.run_definitions(run)
    covered, blocked, missing, top, policies = [], [], [], [], []
    totals, metrics = Counter(), []
    awaiting = 0
    gaps = defaultdict(list)
    unfinished, problems = [], []
    notes = []
    candidates = defaultdict(list)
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
        pending = [r for r in investigate if r["status"] == "数值偏差" and r.get("difference") is not None]
        matched = Counter()
        for row in sorted(pending, key=row_priority):
            bucket = row["bucket"]
            proof = next(iter(by_group[key, bucket]), None)
            state, title = (proof["state"], proof["title"]) if proof else ("待定位", spec["evidence_hint"])
            if state == "可复现":
                matched[title] += 1
            top.append((row_priority(row)[0], [label, bucket, measure(key, spec, row["difference"], True), state, title]))
        if matched:
            title, n = matched.most_common(1)[0]
            trial = next((t for t in result.get("trials", []) if t["title"] == title), {})
            candidates[title].append((label, n, trial.get("regressions")))
        elif pending:
            problems.append((min(row_priority(r)[0] for r in pending), f"{label} · {spec['next_check']}"))
    groups = sum(totals.values())
    passed, stopped = totals["正常"], totals["阻断"]
    deviations = totals["重要"] + totals["提示"]
    status = ("无法完成" if not groups or stopped == groups else "存在阻断" if blocked or stopped
              else "存在偏差" if deviations else "数值通过")
    actions = list(unfinished)
    for kind, items in gaps.items():
        if kind.endswith(" 报表缺行"):
            actions.append(f"核对 {kind.removesuffix(' 报表缺行')} 的报表是否缺少{examples(items)}。")
        else:
            actions.append(f"核对{kind}，{examples(items)}。")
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
    actions.extend(text for _, text in sorted(problems, key=lambda pair: pair[0]))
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
    return {"snapshot": snapshot, "refund_warning": (run.get("refund_timing") or {}).get("warning", ""),
            "period": audit.period_text(run), "scope": scope, "policies": policies, "status": status,
            "groups": groups, "rate": rate, "passed": passed, "stopped": stopped, "important": totals["重要"],
            "awaiting": awaiting, "notices": totals["提示"], "deviations": deviations, "metrics": metrics, "missing_sql": missing,
            "summary": f"{status} · 覆盖 {groups} 组，通过 {passed} 组，通过率 {rate}。偏差 {deviations} 组，阻断 {stopped} 组，未完成 {len(blocked)} 项指标。",
            "blocked": blocked, "top": [v for _, v in sorted(top, key=lambda v: v[0])[:3]],
            "ranking": "优先列重要偏差，同一指标内按绝对差额排序。可复现仅表示数值吻合。",
            "review_notes": notes, "actions": actions[:3], "action": " ".join(actions[:3]),
            "retest": "标记已修复后，按原工作簿路径、报表模式、期间、业务时点、字段映射、指标口径、判定边界、容差和隔离条件复跑。原分组须再次出现且状态为通过，以两次报告为证。"}
