"""Analyst review queue and a portable, aggregate-only Markdown report."""

from decimal import Decimal
from html import escape
import re

import audit
import agent_review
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


def clean(value):
    text = "—" if value is None else str(value)
    return re.sub(r"([\\|\x60*_\[\]#!])", r"\\\1", escape(" ".join(text.split()), quote=False))


def conclusion(run):
    definitions = audit.run_definitions(run)
    covered, blocked, missing, actions, top, policies = [], [], [], [], [], []
    groups = passed = stopped = 0
    proof = {}
    for item in evidence.collect(run):
        priority = {"已确认": 3, "可复现": 3, "排查线索": 2, "源表证据": 2}.get(item["state"], 1)
        for bucket in item["buckets"]:
            key = item["metric"], bucket
            if priority > proof.get(key, (0,))[0]:
                proof[key] = (priority, item["title"])
    for key, spec in definitions.items():
        result = run["metrics"][key]
        label = spec["label"]
        rows = result.get("rows", [])
        if policy := spec.get("item_policy"):
            custom = "、".join(f"{k}→{v}" for k, v in policy["classes"].items())
            policies.append(label + " 排除" + "、".join(policy["exclude"]) +
                            ("，从商品金额扣除相应行金额" if key == "gmv" else "") +
                            ("。自定义分类 " + custom if custom else ""))
        if not rows:
            blocked.append(label + " · " + (result.get("blocked") or "无可比分组"))
            continue
        covered.append(f"{label} {len(rows)} 组")
        if not result.get("sql_checks", {}).get("business", {}).get("rule"):
            missing.append(label)
        if any(r["status"] != "通过" for r in rows):
            actions.append(spec["next_check"])
        for row in rows:
            groups += 1
            passed += row["status"] == "通过"
            stopped += row.get("severity") == "阻断"
            if row["status"] != "数值偏差" or row.get("difference") is None:
                continue
            bucket = row["bucket"]
            grade, reason = proof.get((key, bucket), (1, "检查报表取数逻辑"))
            state = {3: "已复现", 2: "排查线索", 1: "未复现"}[grade]
            delta = Decimal(str(row["difference"]))
            expected = Decimal(str(row["expected"]))
            rank = (row.get("severity") == "重要", abs(delta/expected) if expected else Decimal("Infinity"))
            top.append((rank, [label, bucket, f"{delta:+f} {spec.get('unit', '')}", state, reason]))
    if blocked or stopped:
        actions.insert(0, "先处理阻断项，补齐缺失字段和分组，核实重复键与格式。")
    uncovered = sorted(run["metrics"].keys() - definitions.keys())
    scope = "覆盖 " + ("、".join(covered) or "无可比分组") + "。"
    if uncovered:
        scope += "未选指标 " + "、".join(run.get("unselected", {}).get(k, k) for k in uncovered) + "。"
    if run["mode"] != "excel":
        scope += "本次为模拟或自选基线，未核验生产报表。"
    elif missing:
        scope += "未核验业务 SQL 的指标包括 " + "、".join(missing) + "。"
    scope += "未覆盖所选期间之外的数据及生产任务的实际执行过程。"
    if run.get("isolation", {}).get("count"):
        scope += f"已隔离 {run['isolation']['count']} 行，仅覆盖保留行。"
    rate = f"{passed/groups:.1%}" if groups else "无可比分组"
    return {"period": audit.period_text(run), "scope": scope, "policies": policies,
            "summary": f"覆盖 {groups} 组，通过 {passed} 组，通过率 {rate}。阻断 {stopped} 组，未完成 {len(blocked)} 项指标。",
            "blocked": blocked, "top": [v for _, v in sorted(top, key=lambda v: v[0], reverse=True)[:3]],
            "ranking": "Top 3 偏差优先列重要组，再按相对偏差绝对值排序，重算值为零的组优先。复现仅说明数值吻合。",
            "action": " ".join(actions) or "保存本次结果，核对未覆盖范围及数据质量提示。",
            "retest": "标记已修复后，在同一工作簿路径、报表模式、期间、指标口径和隔离条件下复跑。原分组须再次出现且状态为通过，以两次报告为证。"}


def render(run, review=None, base_url=""):
    definitions = audit.run_definitions(run)
    metrics = [(k, run["metrics"][k]) for k in definitions]
    label = {k: spec["label"] for k, spec in definitions.items()}
    lines = [f'# 指标口径稽核报告 · #{run["id"]} · {clean(audit.period_text(run))}', "",
             f'{clean(run["name"])} · {run["created"]} · {clean(run["engine"])}', "",
             "报表差额按报表值减重算值计算。各指标使用各自单位，转化率以小数表示。", ""]

    def table(headers, rows):
        lines.extend(["| " + " | ".join(headers) + " |", "|" + "---|" * len(headers)])
        lines.extend("| " + " | ".join(clean(v) for v in row) + " |" for row in rows)
        lines.append("")

    card = run.get("conclusion") or conclusion(run)
    lines.extend(["## 稽核结论", "", clean(card["period"]), "", clean(card["summary"]), "", clean(card["scope"]), ""])
    for line in card["blocked"] + card["policies"]:
        lines.extend(["- " + clean(line), ""])
    if card["top"]:
        lines.extend([clean(card["ranking"]), ""])
        table(["指标", "分组", "差额", "归因状态", "依据"], card["top"])
    lines.extend(["**建议动作** " + clean(card["action"]), "", "**复验条件** " + clean(card["retest"]), ""])
    retests = [(label[k], r) for k, m in metrics for r in m.get("rows", []) if r.get("retest")]
    if retests:
        lines.extend(["### 修复复验", ""])
        for title, row in retests:
            test = row["retest"]
            links = " · ".join(f"[报告 #{n}]({base_url}/#run-{n})" if base_url else f"[报告 #{n}](audit-{n}.md)"
                               for n in (test["original"], test["run_id"]) if n)
            lines.append(f'- {clean(title)} · {clean(row["bucket"])} · {test["status"]} · {links}')
        lines.append("")
    lines.extend([" · ".join(f"{title} {clean(run.get('timing', {}).get(key, '未提供'))}"
                             for key, title in audit.TIME_LABELS.items()), ""])
    for fmt in audit.format_labels(run):
        lines.extend(["解析格式 · " + clean(fmt), ""])
    for gap in run.get("unverifiable", []):
        lines.extend([f"无法复验 · #{gap['original']} · {clean(label[gap['metric']])} · {clean(gap['bucket'])} · {gap['reason']}", ""])
    if state := run.get("state_mapping"):
        lines.extend(["### 订单状态映射", "", "版本 " + state["version"], ""])
        table(["原值", "规范值"], state["mapping"].items())
        for name, key in (("映射前", "before"), ("映射后", "after")):
            table([name, "行数"], state[key].items())
    for key, scope in run.get("period", {}).get("metrics", {}).items():
        lines.extend([f"{clean(label[key])} · {scope['field']} · 明细月份 " + "、".join(scope["detail"]), ""])
    if gaps := run.get("gaps"):
        status = "相关指标已阻断" if run["strict_evidence"] else "已逐项确认，通过仅表示与本次确认口径一致"
        lines.extend([f"**本次有 {len(gaps)} 项口径无文档依据，{status}。**", ""])
        table(["指标", "字段", "本次取值", "来源", "文档状态"],
              [(label[g["metric"]], g["label"], display(g["field"], g["value"]), g["source"], g["state"]) for g in gaps])
    table(["指标", "单位", "单位依据"], [(v["label"], v.get("unit"), v.get("unit_source")) for v in definitions.values()])
    if notice := audit.isolation_notice(run):
        lines.extend([f"**{clean(notice)}**", ""])
    lines.extend(["## 稽核结果", ""])
    summary = []
    for key, metric in metrics:
        rows = metric.get("rows", [])
        wrong = [r for r in rows if r["status"] != "通过"]
        largest = max((r for r in wrong if r.get("difference") is not None),
                      key=lambda r: abs(float(r["difference"])), default=None)
        summary.append((label[key], len(rows), len(wrong), metric.get("blocked") or
                        (largest["bucket"] + " · " + largest["difference"] if largest else "—")))
    table(["指标", "分组", "异常组", "最大绝对偏差所在组及有符号差额 / 未完成原因"], summary)
    if accepted := agent_review.approved(review):
        lines.extend(["## Agent 结论", ""])
        table(["指标", "人工复核后"], [(label[key], text) for key, text in accepted.items()])
    lines.extend(["## 文档与代码核对", ""])
    fields = [(label[key], audit.FIELDS[field]["label"], item["state"],
               display(field, run["rules"][key].get(field)),
               (item["cell"] + "「" + item["quote"] + "」") if item.get("cell") else
               ("文档未明确" if item["has_document"] else "缺少本指标原文") +
               ("，当前与本地默认值一致" if item.get("matches_default") else "，请核实本次取值"))
              for key, metric in metrics for field, item in metric.get("document_fields", {}).items()]
    if fields:
        lines.extend(["### 文档核对", ""])
        table(["指标", "字段", "解析状态", "本次取值", "原文依据或待核实项"],
              sorted(fields, key=lambda row: row[2] != "未识别"))
    checks = findings(run)
    if checks:
        lines.extend(["### 差异与 SQL 核验", ""])
        table(["指标", "检查项", "结果与下一步"], [(label[i["metric"]], i["category"], i["message"]) for i in checks])
    if run["mode"] == "excel":
        missing = [label[k] for k, m in metrics if "business" not in m.get("sql_checks", {})]
        if missing:
            lines.extend(["未核验业务 SQL 的指标包括 " + "、".join(map(clean, missing)) + "。仅凭静态报表不能确认取数逻辑。", ""])
    else:
        lines.extend(["此报告使用模拟或自选基线，不能视为生产报表的执行记录。", ""])
    lines.extend(["## 口径变更与数值漂移", ""])
    for c in run.get("rule_changes", []):
        lines.append(f'- {clean(label[c["metric"]])} · 对比 #{c["baseline_id"]} · {clean(change_text(c))}')
    if info := run.get("baseline_info"):
        lines.extend([clean(info["source"]) + " · " + clean("、".join(info.get("months") or []) or "期间不可验证"), ""])
        if info.get("version_note"):
            lines.extend([clean(info["version_note"]), ""])
        table(["指标", "基线版本", "覆盖分组数", "不可比原因"],
              [(label[k], v["version"], v["coverage"], v["reason"]) for k, v in info["metrics"].items()])
    if links := run.get("group_baselines"):
        table(["指标", "分组", "基线来源", "基线报表值", "可比性"],
              [(label[k], bucket, v["source"], v.get("reported"), v["reason"] or "可比")
               for k, groups in links.items() for bucket, v in groups.items()])
    if run.get("baseline_info"):
        lines.append("请按逐组可比性核对漂移。")
    elif not run.get("baseline"):
        lines.append("没有可比数值基线。")
    else:
        ids = run.get("baseline_ids") or [run["baseline"]]
        lines.append("数值基线 " + "、".join("#" + str(i) for i in ids) + "。")
        if not run["drift"]:
            lines.append("已比较的分组未发现变化。")
    for key in run.get("uncompared", []):
        groups = run.get("uncompared_groups", {}).get(key, [])
        lines.append(f'- {clean(label[key])} 未比较' + (f' {len(groups)} 组' if groups else ""))
    lines.append("")
    if run["drift"]:
        table(["指标", "分组", "基线", "前次重算", "本次重算", "前次差额", "本次差额", "变化"],
              [(label[d["metric"]], d["bucket"], d.get("baseline_id", run["baseline"]), d.get("before_expected"),
                d.get("after_expected"), d["before_delta"], d["after_delta"], d["before"] + " → " + d["after"])
               for d in run["drift"]])
    if issues := run.get("issues"):
        lines.extend(["## 行级问题", ""])
        table(["级别", "工作表", "单元格", "字段", "原值", "问题", "建议动作", "已隔离"],
              [(i["severity"], i["sheet"], i["cell"], i["field"], i["raw"], i["problem"],
                i["action"], "是" if i["isolated"] else "否") for i in issues])
    lines.extend(["## 风险清单", ""])
    lines.extend(f'- {clean(r["title"])} · {r["count"]} 处' for r in run["risks"])
    if quality := run.get("quality"):
        lines.extend(["", "导入时全量检查，含隔离前记录。以下提示需另行核实。", ""])
        table(["检查项", "数量", "样例位置"], [(k, v["count"], "、".join(i["sheet"]+"!"+i["cell"] for i in v["samples"]))
              for k, v in quality["checks"].items()])
    if not run["risks"] and not run.get("quality", {}).get("checks"):
        lines.append("当前可执行的源表检查未发现风险。")
    lines.append("")
    proof = evidence.collect(run)
    if proof:
        table(["指标", "证据等级", "涉及分组", "排查依据"], [(label[p["metric"]], p["state"],
              "、".join(p["buckets"]), p["title"] + "。" + p["note"]) for p in proof])
    for key, metric in metrics:
        lines.extend(["## " + clean(label[key]), ""])
        spec = definitions[key]
        if spec.get("legacy"):
            lines.extend(["旧版记录未保存完整指标配置，名称和格式按可用信息还原。", ""])
        else:
            tolerance = spec["tolerance"]
            lines.extend([f'口径版本 {spec["version"][:12]} · 绝对容差 {tolerance["absolute"]} · '
                          f'相对容差 {tolerance["relative"]} · 重要性阈值 {spec["materiality"]}', ""])
        for name, doc in metric.get("evidence", {}).items():
            lines.append(f'- {clean(name)} · {clean(doc["cell"])} · {clean(doc["text"])}')
        lines.append("")
        business = metric.get("sql_checks", {}).get("business", {})
        if business.get("fingerprint"):
            lines.extend([f'业务 SQL 指纹 {clean(business["fingerprint"])} · 原文仅存本机', ""])
        if business.get("examples"):
            lines.extend(["业务 SQL 差异样例", ""])
            table(["分组", "Excel", "业务 SQL", "确认口径重算", "SQL 对口径", "SQL 对报表"],
                  [(s["bucket"], s["reported"], s["sql"], s["expected"], s["rule_check"], s["report_check"])
                   for s in business["examples"]])
        rows = [r for r in metric.get("rows", []) if r["status"] != "通过" or r.get("judgment")]
        rows.sort(key=lambda r: abs(float(r["difference"])) if r["difference"] is not None else -1, reverse=True)
        if rows:
            table(["分组", "状态", "级别", "报表值", "重算值", "差额", "报表单元格", "本次人工判定", "量纲提示"],
                  [(r["bucket"], r["status"], r.get("severity"), r["reported"], r["expected"], r["difference"],
                    "、".join(r["cells"]), r.get("judgment", {}).get("verdict"), r.get("unit_warning")) for r in rows])
        if trials := metric.get("trials"):
            lines.extend(["### 候选试算", "", "可复现仅限数值命中的分组，实际取数逻辑待核实。负数表示差距扩大。", ""])
            table(["候选", "证据", "命中分组", "原通过组转差数", "剩余差额", "各组绝对差额缩小量或未试算原因"],
                  [(t["title"], "未试算" if t.get("skipped") else t["state"], "、".join(t["matched"]),
                    len(t["regressions"]) if "regressions" in t else "—",
                    "、".join(f"{b} {n if n is not None else '缺组'}" for b, n in t.get("residuals", {}).items()),
                    t.get("skipped") or "、".join(f"{b} {n}" for b, n in t["reductions"].items())) for t in trials])
        if metric.get("sql"):
            lines.extend(["### 校验 SQL", "", *("    " + line for line in metric["sql"].splitlines()), ""])
    return "\n".join(lines) + "\n"
