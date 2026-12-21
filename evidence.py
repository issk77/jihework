"""Group the stored audit evidence for exports and agent review."""

from audit import run_definitions


def collect(run):
    evidence = []

    def add(metric, key, state, title, buckets, note="", sql=None):
        evidence.append({"id": f"{metric}-{key}", "metric": metric, "state": state, "title": title,
                         "buckets": sorted(set(buckets)), "note": note, "sql": sql})

    for metric, spec in run_definitions(run).items():
        result = run["metrics"].get(metric, {})
        rows = result.get("rows", [])
        for index, item in enumerate(result.get("hypotheses", []), 1):
            if item.get("matched"):
                add(metric, f"trial-{index}", "可复现", item["title"], item["matched"],
                    "试算得到相同报表值。实际取数逻辑待确认。", item["sql"])
            elif item.get("closer"):
                add(metric, f"trial-{index}", "排查线索", item["title"], item["closer"],
                    f"{item['tested']} 个可比分组中有 {len(item['closer'])} 个差距缩小，仍有剩余差额。", item["sql"])
        if alias := result.get("aliases"):
            links = alias["links"]
            add(metric, "alias", "源表证据", "报表分组与标准品类不一致", [link["alias"] for link in links],
                "。".join(f"{link['alias']} 对应 {link['standard']}（{link['rows']} 行明细）" for link in links) + "。",
                alias["sql"])
        covered = {bucket for item in evidence if item["metric"] == metric for bucket in item["buckets"]}
        pending = [row for row in rows if row["status"] != "通过" and row["bucket"] not in covered]
        if pending:
            add(metric, "pending", "待定位", "需核对取数逻辑", [row["bucket"] for row in pending], spec["evidence_hint"])
    return evidence


def for_report(run):
    """Preserve all references, with the strongest evidence first for each group."""
    priority = ("已确认", "可复现", "源表证据", "排查线索", "待定位")
    return sorted(collect(run), key=lambda item: priority.index(item["state"]))
