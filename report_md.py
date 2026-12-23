"""Analyst review queue and a portable, Markdown report."""

from collections import Counter
from decimal import Decimal
from html import escape
import re

import audit
import agent_review
import evidence
import diagnostics
import source_manifest
from audit_summary import change_text, conclusion, display, findings, measure, row_priority


def plain(text):
    """Translate generated descriptions only, preserving evidence, SQL and source names."""
    if not isinstance(text, str):
        return text
    return (text.replace("基线值", "标准值").replace("基线", "标准值").replace("口径", "计算规则")
            .replace("重要性阈值", "多大差额算重要").replace("容差", "允许误差")
            .replace("数值偏差", "对不上").replace("无依据即阻断", "缺少依据时不计算")
            .replace("阻断", "算不了").replace("原通过组", "原本对得上的组")
            .replace("通过率", "对得上的占比").replace("数值通过", "对得上").replace("通过", "对得上")
            .replace("未隔离", "未排除行").replace("隔离", "排除")
            .replace("候选试算", "可能原因试算").replace("下钻贡献", "明细行贡献").replace("下钻", "查看明细行")
            .replace("重算值", "按规则算出的值").replace("报表值", "报表上的值"))


def clean(value):
    text = "—" if value is None else str(value)
    return re.sub(r"([\\|\x60*_\[\]#!])", r"\\\1", escape(" ".join(text.split()), quote=False))


def render(run, review=None, base_url=""):
    definitions = audit.run_definitions(run)
    metrics = [(k, run["metrics"][k]) for k in definitions]
    label = {k: spec["label"] for k, spec in definitions.items()}
    standard = run.get("baseline_info", {}).get("standard")
    reference_label = {"interval":"标准范围", "minimum":"标准下限", "maximum":"标准上限"}.get(standard, "标准值")
    lines = [f'# 指标稽核报告 · #{run["id"]} · {clean(audit.period_text(run))}', "",
             f'{clean(run["name"])} · {run["created"]} · {clean(plain(run["engine"]))}', "",
             reference_label + " · " + plain(run["baseline_info"]["version_note"]) if standard else
             "差额 = 报表上的值 − 按规则算出的值。各指标使用各自单位，转化率差额使用百分点。", ""]

    def table(headers, rows):
        lines.extend(["| " + " | ".join(headers) + " |", "|" + "---|" * len(headers)])
        lines.extend("| " + " | ".join(clean(v) for v in row) + " |" for row in rows)
        lines.append("")

    card = run.get("conclusion") or conclusion(run)
    mode = "业务标准判定" if run.get("baseline_info", {}).get("standard") else "业务报表" if run["mode"] == "excel" else "非业务报表来源，未核验生产报表"
    rows = [(k, r) for k, m in metrics for r in m.get("rows", [])]
    pending = sum(1 for _, r in rows if r["status"] != "通过" and not r.get("judgment"))
    headline = f"{card['passed']}/{card['groups']} 对得上"
    if not card["groups"]:
        headline = "没有可核对的分组"
    elif card["groups"] == card["passed"] and not card["blocked"]:
        headline = f"{card['groups']} 组全部对得上"
    for count, text in ((card["deviations"], "对不上"), (card["stopped"], "算不了")):
        if count:
            headline += f"，{count} 组{text}"
    lines.extend([f"## 稽核结论 · {headline}", "", f"{mode} · 对不上 {card['deviations']} 组 · 算不了 {card['stopped']} 组 · 待标注 {pending} 组", ""])
    if card["blocked"]:
        lines.extend([f"另有 {len(card['blocked'])} 项指标算不了，未计入组数。", ""])
    wrong = [(k, r) for k, r in rows if r["status"] == "数值偏差" and r.get("difference") is not None]
    for key, row in sorted(wrong, key=lambda item: -abs(Decimal(str(item[1]["difference"]))))[:3]:
        spec = definitions[key]
        bucket = row["bucket"]
        data = row.get("distribution") or {}
        hits = [t for t in run["metrics"][key].get("trials", []) if not t.get("skipped")
                and t["state"] == "可复现" and bucket in t["matched"]]
        trial = next((t for t in hits if t["title"] == data.get("trial")), hits[0] if hits else None)
        group = data.get("dimensions", {}).get("订单状态", {})
        peak = group.get("largest") or {}
        added = next((v for v in group.get("values", []) if v["label"] == peak.get("label")
                      and not v["count"] and v.get("candidate_count")), None)
        cause, suggestion = "原因还没定位到，先看维度分解", "核对明细行和报表的取数规则"
        if trial:
            cause = f"可能与「{trial['title']}」有关，试算能对上"
            suggestion = "核对报表是否使用了这条规则"
            if (trial["title"] == data.get("trial") and "状态" in trial["title"] and added
                    and Decimal(str(peak["delta"])) == Decimal(str(row["difference"]))):
                amount = measure(key, spec, row["difference"]) if key == "orders" else "金额" if key == "gmv" else "数量"
                cause = f"报表可能把「{peak['label']}」的{amount}也算进去了"
                suggestion = f"核对报表是否排除了「{peak['label']}」"
            if trial.get("regressions"):
                suggestion += f"。若全用此规则，另有 {len(trial['regressions'])} 组会对不上"
        reference = (row.get("bounds") or {}).get("label") or "报表 " + measure(key, spec, row["reported"])
        lines.extend([f"### {clean(label[key])} · {clean(bucket)} · {clean(measure(key, spec, row['difference'], True))}", "",
                      clean(plain(cause)) + "。", "", clean(reference) + " · 按规则 " + clean(measure(key, spec, row["expected"])),
                      "", "建议" + clean(suggestion) + "。", ""])
    lines.extend(["<details><summary>指标结果与核对建议</summary>", "", clean(plain(card["summary"])), ""])
    lines.extend([card["snapshot"], ""])
    if card["refund_warning"]:
        lines.extend([clean(card["refund_warning"]), ""])
    for note in card.get("review_notes", []):
        lines.extend(["- **需核对** " + clean(plain(note)), ""])
        if plain(note) != note:
            lines.extend(["  （Excel 核验原文 · " + clean(note) + "）", ""])
    for line in card["blocked"]:
        lines.extend(["- " + clean(plain(line)), ""])
    table(["指标", "对得上", "对不上", "算不了", "最大偏差组", "差额"],
          [(m["label"], m["passed"], m["deviations"], m["blocked"], m["peak"] or "—",
            plain(m["reason"]) or m["delta"]) for m in card["metrics"]])
    if card["top"]:
        lines.extend(["### 主要偏差", "", clean(plain(card["ranking"])), ""])
        table(["指标", "分组", "差额", "证据状态", "依据"], card["top"])
    lines.extend(["### 建议动作", "", *("- " + clean(plain(action)) for action in card["actions"]), ""])
    lines.extend(["</details>", "", "<details open><summary>对账明细</summary>", ""])
    table(["指标", "分组", reference_label if standard else "报表上的值", "按规则算出的值", "差额", "状态", "级别"],
          [(label[k], r["bucket"], (r.get("bounds") or {}).get("label") or measure(k, definitions[k], r["reported"]),
            measure(k, definitions[k], r["expected"]), measure(k, definitions[k], r["difference"], True),
            plain(r.get("outcome") or r["status"]), plain(r.get("severity"))) for k, r in rows])
    lines.extend(["</details>", "", "<details><summary>覆盖范围与诊断</summary>", ""])
    for section in diagnostics.tables(run):
        lines.extend(["### " + plain(section["title"]), "", plain(section["note"]), ""])
        if section["rows"]:
            table(list(map(plain, section["headers"])), [(*row[:-1], plain(row[-1])) for row in section["rows"]])
    lines.extend(["### 覆盖范围与限制", "", clean(plain(card["scope"])), ""])
    for line in card["policies"]:
        lines.extend(["- " + clean(plain(line)), ""])
    if run.get("gaps"):
        lines.extend([f"**{len(run['gaps'])} 项计算规则无文档依据。**", ""])
    if run.get("unverifiable"):
        lines.extend([f"**{len(run['unverifiable'])} 项无法复验，详见附录。**", ""])
    lines.extend(["</details>", ""])
    if accepted := agent_review.approved(review):
        lines.extend(["## AI 建议（人工采纳）", ""])
        table(["指标", "人工复核后"], [(label[key], text) for key, text in accepted.items()])
    lines.extend(["<details><summary>附录 · 复验记录、计算规则、数据质量与分组证据</summary>", ""])
    lines.extend(["**复验条件** " + clean(plain(card["retest"])), ""])
    retests = [(label[k], r) for k, m in metrics for r in m.get("rows", []) if r.get("retest")]
    if retests:
        lines.extend(["### 修复复验", ""])
        for title, row in retests:
            test = row["retest"]
            links = " · ".join(f"[报告 #{n}]({base_url}/#run-{n})" if base_url else f"[报告 #{n}](audit-{n}.md)"
                               for n in (test["original"], test["run_id"]) if n)
            reason = " · " + clean(plain(test["reason"])) if test.get("reason") else ""
            lines.append(f'- {clean(title)} · {clean(row["bucket"])} · {test["status"]}{reason} · {links}')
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
        status = "相关指标算不了" if run["strict_evidence"] else "已逐项确认，确认来源见下表"
        lines.extend([f"**本次有 {len(gaps)} 项计算规则无文档依据，{status}。**", ""])
        table(["指标", "字段", "本次取值", "取值来源", "确认来源", "文档状态"],
              [(label[g["metric"]], g["label"], display(g["field"], g["value"]), g["source"],
                "未确认" if run["strict_evidence"] else "沿用历史确认" if g["source"] == "历史确认" else "本次确认",
                g["state"]) for g in gaps])
    table(["指标", "单位", "单位依据"], [(v["label"], v.get("unit"), plain(v.get("unit_source"))) for v in definitions.values()])
    if notice := audit.isolation_notice(run):
        lines.extend([f"**{clean(plain(notice))}**（原名：已隔离 {run['isolation']['count']} 行）", ""])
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
        table(["指标", "检查项", "结果与下一步"], [(label[i["metric"]], plain(i["category"]), plain(i["message"])) for i in checks])
    if run["mode"] == "excel":
        missing = [label[k] for k, m in metrics if "business" not in m.get("sql_checks", {})]
        if missing:
            lines.extend(["未核验业务 SQL 的指标包括 " + "、".join(map(clean, missing)) + "。仅凭静态报表不能确认取数逻辑。", ""])
    else:
        lines.extend(["此报告使用非业务报表来源，不能视为生产报表的执行记录。", ""])
    lines.extend(["## 计算规则变更与数值漂移", ""])
    for c in run.get("rule_changes", []):
        lines.append(f'- {clean(label[c["metric"]])} · 对比 #{c["baseline_id"]} · {clean(plain(change_text(c)))}')
    for title, text in audit.provenance_lines(run):
        lines.extend([clean(plain(title)) + " · " + clean(text), ""])
    if info := run.get("baseline_info"):
        lines.extend([clean(plain(info["source"])) + ("（云端模型基线）" if "云端模型基线" in info["source"] else "") + " · " + clean("、".join(info.get("months") or []) or "期间不可验证"), ""])
        if info.get("version_note"):
            lines.extend([clean(plain(info["version_note"])), ""])
        table(["指标", "标准值版本", "覆盖分组数", "不可比原因"],
              [(label[k], v["version"], v["coverage"], plain(v["reason"])) for k, v in info["metrics"].items()])
    if links := run.get("group_baselines"):
        table(["指标", "分组", "标准值来源", reference_label, "可比性"],
              [(label[k], bucket, plain(v["source"]), (v.get("bounds") or {}).get("label") or measure(k, definitions[k], v.get("reported")), plain(v["reason"]) or "可比")
               for k, groups in links.items() for bucket, v in groups.items()])
    if run.get("baseline_info"):
        lines.append("请按逐组可比性核对漂移。")
    elif not run.get("baseline"):
        lines.append("没有可比标准值。")
    else:
        ids = run.get("baseline_ids") or [run["baseline"]]
        lines.append("标准值 " + "、".join("#" + str(i) for i in ids) + "。")
        if not run["drift"]:
            lines.append("已比较的分组未发现变化。")
    for key in run.get("uncompared", []):
        groups = run.get("uncompared_groups", {}).get(key, [])
        lines.append(f'- {clean(label[key])} 未比较' + (f' {len(groups)} 组' if groups else ""))
    lines.append("")
    if run["drift"]:
        table(["指标", "分组", "标准值", "前次重算", "本次重算", "前次差额", "本次差额", "变化"],
              [(label[d["metric"]], d["bucket"], d.get("baseline_id", run["baseline"]), measure(d["metric"], definitions[d["metric"]], d.get("before_expected")),
                measure(d["metric"], definitions[d["metric"]], d.get("after_expected")), measure(d["metric"], definitions[d["metric"]], d["before_delta"], True), measure(d["metric"], definitions[d["metric"]], d["after_delta"], True), plain(d["before"] + " → " + d["after"]))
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
              [(plain(level), plain(title), count, "、".join(samples[level, title])) for (level, title), count in counts.items()])
    lines.extend(["## 风险清单", ""])
    for risk in run["risks"]:
        scope = risk.get("scope") or f'{risk["count"]} 处'
        lines.append(f'- {clean(plain(risk["title"]))} · {clean(plain(scope))}')
    if quality := run.get("quality"):
        lines.extend(["", "导入时全量检查，含排除前记录。以下提示需另行核实。", ""])
        if quality.get("files"):
            lines.extend(["### 源文件清单与数据质量", ""])
            table(source_manifest.HEADERS, [(*r[:5], plain(r[5]), *r[6:]) for r in source_manifest.display_rows(quality)])
            lines.extend("- " + clean(w) for w in quality.get("warnings", []))
            lines.append("")
        table(["检查项", "数量", "样例位置"], [(k, v["count"], "、".join(i["sheet"]+"!"+i["cell"] for i in v["samples"]))
              for k, v in quality["checks"].items()])
    if not run["risks"] and not run.get("quality", {}).get("checks") and not run.get("quality", {}).get("warnings"):
        lines.append("当前可执行的源表检查未发现风险。")
    lines.append("")
    proof = run["proofs"] if "proofs" in run else evidence.for_report(run)
    if proof:
        table(["指标", "证据等级", "涉及分组", "排查依据"], [(label[p["metric"]], p["state"],
              "、".join(p["buckets"]), plain(p["title"] + "。" + p["note"])) for p in proof])
    first_tolerance = True
    for key, metric in metrics:
        lines.extend(["## " + clean(label[key]), ""])
        spec = definitions[key]
        if spec.get("legacy"):
            lines.extend(["旧版记录未保存完整指标配置，名称和格式按可用信息还原。", ""])
        else:
            tolerance = spec["tolerance"]
            original = f"（相对容差 {tolerance['relative']}）" if first_tolerance else ""
            first_tolerance = False
            lines.extend([f'计算规则版本 {spec["version"][:12]} · 绝对允许误差 {tolerance["absolute"]} · '
                          f'相对允许误差 {tolerance["relative"]}{original} · 多大差额算重要 {spec["materiality"]}', ""])
        for name, doc in metric.get("evidence", {}).items():
            lines.append(f'- {clean(name)} · {clean(doc["cell"])} · {clean(doc["text"])}')
        lines.append("")
        business = metric.get("sql_checks", {}).get("business", {})
        if business.get("fingerprint"):
            lines.extend([f'业务 SQL 指纹 {clean(business["fingerprint"])} · 原文仅存本机', ""])
        if business.get("examples"):
            lines.extend(["业务 SQL 差异样例", ""])
            table(["分组", "Excel", "业务 SQL", "按规则算出的值", "SQL 对计算规则", "SQL 对报表"],
                  [(s["bucket"], measure(key, spec, s["reported"]), measure(key, spec, s["sql"]), measure(key, spec, s["expected"]), plain(s["rule_check"]), plain(s["report_check"]))
                   for s in business["examples"]])
        if spec.get("standard"):
            table(["分组", reference_label, "按规则算出的值", "距最近边界", "结果", "级别"],
                  [(r["bucket"], (r.get("bounds") or {}).get("label"), measure(key, spec, r["expected"]),
                    measure(key, spec, r["difference"], True), plain(r.get("outcome", r["status"])), plain(r["severity"]))
                   for r in metric.get("rows", [])])
        rows = [r for r in metric.get("rows", []) if (r["status"] != "通过" and not spec.get("standard")) or r.get("judgment")]
        rows.sort(key=row_priority)
        if rows:
            table(["分组", "状态", "级别", "报表上的值", "按规则算出的值", "差额", "报表单元格", "本次人工判定", "量纲提示"],
                  [(r["bucket"], plain(r["status"]), plain(r.get("severity")), measure(key, spec, r["reported"]),
                    measure(key, spec, r["expected"]), measure(key, spec, r["difference"], True),
                    "、".join(r["cells"]), r.get("judgment", {}).get("verdict"), r.get("unit_warning")) for r in rows])
        if trials := metric.get("trials"):
            lines.extend(["### 可能原因试算", "", "可复现仅限数值命中的分组，实际取数逻辑待核实。负数表示差距扩大。", ""])
            table(["候选", "证据", "命中分组", "原本对得上、试算后对不上的组数", "剩余差额", "各组绝对差额缩小量或未试算原因"],
                  [(plain(t["title"]), "未试算" if t.get("skipped") else t["state"], "、".join(t["matched"]),
                    len(t["regressions"]) if "regressions" in t else "—",
                    "、".join(f"{b} {measure(key, spec, n, True) if n is not None else '缺组'}" for b, n in t.get("residuals", {}).items()),
                    plain(t.get("skipped")) or "、".join(f"{b} {measure(key, spec, n, True)}" for b, n in t["reductions"].items())) for t in trials])
        if metric.get("sql"):
            lines.extend(["### 校验 SQL", "", *("    " + line for line in metric["sql"].splitlines()), ""])
    lines.append("</details>")
    return "\n".join(lines) + "\n"
