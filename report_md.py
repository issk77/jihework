"""Analyst review queue and a portable, Markdown report."""

from collections import Counter
from html import escape
import re

import audit
import agent_review
import evidence
import diagnostics
from audit_summary import change_text, conclusion, display, findings, measure, row_priority


def clean(value):
    text = "—" if value is None else str(value)
    return re.sub(r"([\\|\x60*_\[\]#!])", r"\\\1", escape(" ".join(text.split()), quote=False))


def render(run, review=None, base_url=""):
    definitions = audit.run_definitions(run)
    metrics = [(k, run["metrics"][k]) for k in definitions]
    label = {k: spec["label"] for k, spec in definitions.items()}
    lines = [f'# 指标口径稽核报告 · #{run["id"]} · {clean(audit.period_text(run))}', "",
             f'{clean(run["name"])} · {run["created"]} · {clean(run["engine"])}', "",
             "报表差额按报表值减重算值计算。各指标使用各自单位，转化率差额使用百分点。", ""]

    def table(headers, rows):
        lines.extend(["| " + " | ".join(headers) + " |", "|" + "---|" * len(headers)])
        lines.extend("| " + " | ".join(clean(v) for v in row) + " |" for row in rows)
        lines.append("")

    card = run.get("conclusion") or conclusion(run)
    mode = "业务报表" if run["mode"] == "excel" else "非业务报表来源，未核验生产报表"
    lines.extend(["## 稽核结论", "", f"**{mode} · {clean(card['summary'])}**", ""])
    for line in card["blocked"]:
        lines.extend(["- " + clean(line), ""])
    table(["指标", "通过", "偏差", "阻断", "最大偏差组", "差额"],
          [(m["label"], m["passed"], m["deviations"], m["blocked"], m["peak"] or "—",
            m["reason"] or m["delta"]) for m in card["metrics"]])
    if card["top"]:
        lines.extend(["### 主要偏差", "", clean(card["ranking"]), ""])
        table(["指标", "分组", "差额", "证据状态", "依据"], card["top"])
    lines.extend(["### 建议动作", "", *("- " + clean(action) for action in card["actions"]), ""])
    for section in diagnostics.tables(run):
        lines.extend(["### " + section["title"], "", section["note"], ""])
        if section["rows"]:
            table(section["headers"], section["rows"])
    lines.extend(["### 覆盖范围与限制", "", clean(card["scope"]), ""])
    for line in card["policies"]:
        lines.extend(["- " + clean(line), ""])
    if run.get("gaps"):
        lines.extend([f"**{len(run['gaps'])} 项口径无文档依据。**", ""])
    if run.get("unverifiable"):
        lines.extend([f"**{len(run['unverifiable'])} 项无法复验，详见附录。**", ""])
    if accepted := agent_review.approved(review):
        lines.extend(["## AI 建议（人工采纳）", ""])
        table(["指标", "人工复核后"], [(label[key], text) for key, text in accepted.items()])
    lines.extend(["<details><summary>附录 · 复验记录、口径、数据质量与分组证据</summary>", ""])
    lines.extend(["**复验条件** " + clean(card["retest"]), ""])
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
        lines.extend(["此报告使用非业务报表来源，不能视为生产报表的执行记录。", ""])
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
              [(label[k], bucket, v["source"], measure(k, definitions[k], v.get("reported")), v["reason"] or "可比")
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
              [(label[d["metric"]], d["bucket"], d.get("baseline_id", run["baseline"]), measure(d["metric"], definitions[d["metric"]], d.get("before_expected")),
                measure(d["metric"], definitions[d["metric"]], d.get("after_expected")), measure(d["metric"], definitions[d["metric"]], d["before_delta"], True), measure(d["metric"], definitions[d["metric"]], d["after_delta"], True), d["before"] + " → " + d["after"])
               for d in run["drift"]])
    if issues := run.get("issues"):
        lines.extend([f"## 行级问题 · 共 {len(issues)} 项", "", "按类型汇总，完整记录见筛查 Excel。", ""])
        counts = Counter((i["severity"], i["problem"]) for i in issues)
        samples = {}
        for issue in issues:
            group = (issue["severity"], issue["problem"])
            samples.setdefault(group, [])
            if len(samples[group]) < 3:
                samples[group].append(f'{issue["sheet"]}!{issue["cell"]}')
        table(["级别", "问题", "数量", "位置样例"],
              [(level, title, count, "、".join(samples[level, title])) for (level, title), count in counts.items()])
    lines.extend(["## 风险清单", ""])
    lines.extend(f'- {clean(r["title"])} · {r["count"]} 处' for r in run["risks"])
    if quality := run.get("quality"):
        lines.extend(["", "导入时全量检查，含隔离前记录。以下提示需另行核实。", ""])
        table(["检查项", "数量", "样例位置"], [(k, v["count"], "、".join(i["sheet"]+"!"+i["cell"] for i in v["samples"]))
              for k, v in quality["checks"].items()])
    if not run["risks"] and not run.get("quality", {}).get("checks"):
        lines.append("当前可执行的源表检查未发现风险。")
    lines.append("")
    proof = run["proofs"] if "proofs" in run else evidence.for_report(run)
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
                  [(s["bucket"], measure(key, spec, s["reported"]), measure(key, spec, s["sql"]), measure(key, spec, s["expected"]), s["rule_check"], s["report_check"])
                   for s in business["examples"]])
        rows = [r for r in metric.get("rows", []) if r["status"] != "通过" or r.get("judgment")]
        rows.sort(key=row_priority)
        if rows:
            table(["分组", "状态", "级别", "报表值", "重算值", "差额", "报表单元格", "本次人工判定", "量纲提示"],
                  [(r["bucket"], r["status"], r.get("severity"), measure(key, spec, r["reported"]),
                    measure(key, spec, r["expected"]), measure(key, spec, r["difference"], True),
                    "、".join(r["cells"]), r.get("judgment", {}).get("verdict"), r.get("unit_warning")) for r in rows])
        if trials := metric.get("trials"):
            lines.extend(["### 候选试算", "", "可复现仅限数值命中的分组，实际取数逻辑待核实。负数表示差距扩大。", ""])
            table(["候选", "证据", "命中分组", "原通过组转差数", "剩余差额", "各组绝对差额缩小量或未试算原因"],
                  [(t["title"], "未试算" if t.get("skipped") else t["state"], "、".join(t["matched"]),
                    len(t["regressions"]) if "regressions" in t else "—",
                    "、".join(f"{b} {measure(key, spec, n, True) if n is not None else '缺组'}" for b, n in t.get("residuals", {}).items()),
                    t.get("skipped") or "、".join(f"{b} {measure(key, spec, n, True)}" for b, n in t["reductions"].items())) for t in trials])
        if metric.get("sql"):
            lines.extend(["### 校验 SQL", "", *("    " + line for line in metric["sql"].splitlines()), ""])
    lines.append("</details>")
    return "\n".join(lines) + "\n"
