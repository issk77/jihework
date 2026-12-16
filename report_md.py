"""Analyst review queue and a portable, aggregate-only Markdown report."""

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


def render(run, review=None):
    definitions = audit.run_definitions(run)
    metrics = [(k, run["metrics"][k]) for k in definitions]
    label = {k: spec["label"] for k, spec in definitions.items()}
    lines = [f'# 指标口径稽核报告 · #{run["id"]}', "",
             f'{clean(run["name"])} · {run["created"]} · {clean(run["engine"])}', "",
             "报表差额按报表值减重算值计算。各指标使用各自单位，转化率以小数表示。", ""]

    def table(headers, rows):
        lines.extend(["| " + " | ".join(headers) + " |", "|" + "---|" * len(headers)])
        lines.extend("| " + " | ".join(clean(v) for v in row) + " |" for row in rows)
        lines.append("")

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
    if not run.get("baseline"):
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
    lines.extend(["## 风险清单", ""])
    lines.extend(f'- {clean(r["title"])} · {r["count"]} 处' for r in run["risks"])
    if not run["risks"]:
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
        if metric.get("sql"):
            lines.extend(["### 校验 SQL", "", *("    " + line for line in metric["sql"].splitlines()), ""])
    return "\n".join(lines) + "\n"
