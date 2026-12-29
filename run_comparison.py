"""Historical comparisons and retest overlays, separate from HTTP and persistence."""
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import json
from statistics import mean, pstdev

import audit
import audit_summary
import baselines
import evidence
import diagnostics
import history_store


def comparison_cell(key, spec, row, reference, reason, first):
    def display(value, delta=False):
        return audit_summary.measure(key, spec, value, delta)

    cell = {"status": row["status"], "expected": display(row.get("expected")),
            "reported": display(row.get("reported")), "difference": display(row.get("difference"), True)}
    if row.get("bounds"):
        cell["bounds"] = row["bounds"]["label"]
        cell["status"] = row.get("outcome", row["status"])
    if first:
        return cell
    if reason or not reference:
        cell["reason"] = reason or "参照缺少该分组"
        return cell
    change = audit.compare({key: reference.get("expected")}, {key: row.get("expected")},
                           spec["precision"])[0]["difference"]
    if change is not None:
        cell["change"] = display(change, True) if Decimal(change) else "不变"
    if reference.get("difference") is not None and row.get("difference") is not None:
        if row.get("bounds") and "通过" in (reference["status"], row["status"]):
            return cell
        gap = abs(Decimal(row["difference"])) - abs(Decimal(reference["difference"]))
        direction = "扩大 " if gap > 0 else "缩小 "
        cell["gap"] = direction + display(abs(gap), True).lstrip("+") if gap else "持平"
    return cell


def compare_runs(db, ids):
    """Read frozen results only. Isolation may vary, calculation definitions must match."""
    if (not isinstance(ids, list) or len(ids) < 2 or
            any(type(i) is not int or not 0 < i < 2**63 for i in ids) or len(set(ids)) != len(ids)):
        raise ValueError("请勾选至少两条不同的运行记录。")
    runs = []
    for identity in ids:
        saved = db.execute("SELECT json_remove(result, '$.issues') FROM runs WHERE id=? AND mode='excel'", (identity,)).fetchone()
        if not saved:
            raise ValueError(f"本次工作台中没有校验记录 #{identity}。")
        run = json.loads(saved[0])
        if not run.get("comparison_key") or (runs and runs[0]["comparison_key"] != run["comparison_key"]):
            raise ValueError("只能对比同名且内容一致的数据文件。")
        runs.append({**run, "id": identity, "specs": baselines.definitions(run)})
    runs.sort(key=lambda r: r["id"])
    first = next((i for i, r in enumerate(runs) if not r["isolation"]["count"]), 0)
    runs.insert(0, runs.pop(first))
    anchor = runs[0]
    rows = []
    for key in dict.fromkeys(k for run in runs for k in run["specs"]):
        metrics = [run["metrics"].get(key, {}) for run in runs]
        groups = [{r["bucket"]: r for r in m.get("rows", [])} for m in metrics]
        base = anchor["specs"].get(key)
        label = next(run["specs"][key]["label"] for run in runs if key in run["specs"])
        for bucket in sorted(set().union(*groups)) or [None]:
            values = []
            for run, metric, group in zip(runs, metrics, groups):
                spec = run["specs"].get(key)
                if bucket not in group or not spec:
                    values.append({"status": "未选指标" if not spec else metric.get("blocked") or "无此分组"})
                    continue
                reason = ""
                if run["months"] != anchor["months"]:
                    reason = "期间不同"
                elif not base:
                    reason = "参照未选该指标"
                else:
                    reason = baselines.policy_change(base, spec) or (
                        baselines.scope_change(anchor, run) if baselines.same_version(base, spec) else "指标口径不同")
                values.append(comparison_cell(key, spec, group[bucket], groups[0].get(bucket),
                                              reason, run is anchor))
            rows.append({"metric": key, "label": label, "bucket": bucket, "values": values})
    return {"ids": [r["id"] for r in runs], "rows": rows}


def retest_mismatch(original, current, metric):
    before, after = baselines.definitions(original).get(metric, {}), baselines.definitions(current).get(metric, {})
    if original.get("months") != current.get("months"):
        return "期间不同"
    if reason := baselines.policy_change(before, after):
        return reason
    if not baselines.same_version(before, after):
        return "指标口径不同"
    if original.get("isolation", {}).get("conditions", []) != current.get("isolation", {}).get("conditions", []):
        return "隔离条件不同"
    return baselines.scope_change(original, current)


def attach_verdicts(db, run):
    # Overlay annotations after serialization so they never become part of a run snapshot.
    rows = {(metric, row["bucket"]): row for metric, result in run["metrics"].items()
            for row in result.get("rows", [])}
    pending = {}
    for item in db.execute("""SELECT v.*, CASE WHEN v.run_id<>? THEN json_remove(r.result, '$.issues') END AS result
            FROM human_verdicts v JOIN runs r ON r.id=v.run_id
            WHERE v.run_id<=? AND (v.run_id=? OR
            (r.mode=? AND json_extract(r.result,'$.workbook_key')=?)) ORDER BY v.run_id DESC""",
            (run["id"], run["id"], run["id"], run["mode"], run.get("workbook_key"))):
        key = metric, bucket = item["metric"], item["bucket"]
        row = rows.get(key)
        own = item["run_id"] == run["id"]
        if not own:
            if run["created"] <= item["created"]:
                continue
            earlier = json.loads(item["result"])
            if metric not in run["rules"] or earlier.get("months") != run.get("months"):
                continue
            reason = retest_mismatch(earlier, run, metric)
            if item["verdict"] == "已修复" and (reason or not row or row["status"] in ("报表缺行", "重算缺行", "基线缺组")):
                run.setdefault("unverifiable", []).append({"original": item["run_id"], "metric": metric,
                    "bucket": bucket, "status": "无法复验", "reason": reason or "缺少可核对的分组"})
                continue
            if reason:
                continue
        if row is None:
            continue
        field = "judgment" if own else "previous_judgment"
        row.setdefault(field, {k: item[k] for k in ("run_id", "verdict", "note", "created")})
        if item["verdict"] != "已修复" or "retest" in row:
            continue
        if own:
            row["retest"] = {"original": run["id"], "status": "待复验", "run_id": None}
            pending[key] = (row, item["created"])
        else:
            row["retest"] = {"original": item["run_id"], "run_id": run["id"],
                             "status": "已复验" if row["status"] == "通过" else "复验未通过"}
    if pending:
        # A later edit to the original verdict starts a new chain.
        for link in db.execute("""SELECT t.*, r.created FROM run_retests t JOIN runs r ON r.id=t.run_id
                WHERE original_id=? ORDER BY t.run_id DESC""", (run["id"],)):
            key = link["metric"], link["bucket"]
            if key in pending and link["created"] > pending[key][1]:
                row, _ = pending.pop(key)
                row["retest"].update(run_id=link["run_id"], status=link["status"])
                if link["reason"]:
                    row["retest"]["reason"] = link["reason"]
    if pending:
        # Older databases have the run and annotation but no materialized retest link.
        for saved in db.execute("""SELECT id,created,json_remove(result, '$.issues') AS result FROM runs WHERE id>? AND mode=?
                AND json_extract(result,'$.workbook_key')=? ORDER BY id DESC""",
                (run["id"], run["mode"], run.get("workbook_key"))):
            later = json.loads(saved["result"])
            for metric, bucket in list(pending):
                row, marked = pending[metric, bucket]
                if saved["created"] <= marked or metric not in later["rules"] or later.get("months") != run.get("months"):
                    continue
                found = next((r for r in later["metrics"][metric].get("rows", []) if r["bucket"] == bucket), None)
                reason = retest_mismatch(run, later, metric)
                if not found or found["status"] in ("报表缺行", "重算缺行", "基线缺组"):
                    reason = reason or "缺少可核对的分组"
                if reason:
                    row["retest"].update(run_id=saved["id"], status="无法复验", reason=reason)
                else:
                    row["retest"].update(run_id=saved["id"], status="已复验" if found["status"] == "通过" else "复验未通过")
                del pending[metric, bucket]
            if not pending:
                break
    run["diagnostic_tables"] = diagnostics.tables(run)
    run["proofs"] = evidence.for_report(run)
    run["conclusion"] = audit_summary.conclusion(run, run["proofs"])


def rule_changes(old, current, metric):
    before, after = old["rules"][metric], current["rules"][metric]
    changes = []
    for key in audit.DEFINITIONS[metric]["rule_fields"]:
        left, right = before.get(key), after.get(key)
        if key == "states" and isinstance(left, list) and isinstance(right, list):
            left, right = sorted(set(left)), sorted(set(right))
        if left != right:
            changes.append({"field": key, "before": left, "after": right})
    a = old["metrics"][metric].get("evidence", {})
    b = current["metrics"][metric].get("evidence", {})
    for key in sorted(a.keys() | b.keys()):
        if a.get(key, {}).get("text") != b.get(key, {}).get("text"):
            changes.append({"document": key, "before": a.get(key, {}).get("text"),
                            "after": b.get(key, {}).get("text")})
    return changes


def historical_baseline(db, current, mode):
    # A group absent from the most recent snapshot can still have an older observation.
    pending = {metric: {row["bucket"] for row in current["metrics"][metric].get("rows", [])}
               for metric in current["rules"]}
    previous = {}
    ids = []
    current["rule_changes"] = []
    links = current["group_baselines"] = {k: {} for k in current["rules"]}
    inspected = set()
    for saved in db.execute("""SELECT id, json_remove(result, '$.issues') AS result FROM runs WHERE mode=? AND name=?
                               ORDER BY id DESC""", (mode, current["name"])):
        if not any(pending.values()):
            break
        old_run = json.loads(saved["result"])
        if old_run.get("workbook_key"):
            if old_run["workbook_key"] != current.get("workbook_key"):
                continue
        elif old_run["source_hash"] != current["source_hash"]:
            continue
        metrics = old_run["metrics"]
        for metric, wanted in pending.items():
            if not wanted:
                continue
            old = metrics.get(metric, {})
            if not old.get("rows") or metric not in old_run["rules"]:
                continue
            changes = rule_changes(old_run, current, metric)
            if metric not in inspected:
                inspected.add(metric)
                current["rule_changes"].extend({"metric": metric, "baseline_id": saved["id"], **change}
                                               for change in changes)
            reason = baselines.mismatch(old_run, current, metric, history=True)
            if changes or reason:
                for bucket in wanted:
                    links[metric].setdefault(bucket, {"source": f"自动历史 #{saved['id']}",
                        "reason": reason or "口径变更，不参与数值漂移比较。"})
                continue
            for row in old.get("rows", []):
                if row["bucket"] not in wanted:
                    continue
                # A missing recomputation still leaves an observed report value and status to compare.
                if row["reported"] is None or row["status"] == "数值格式错误":
                    links[metric].setdefault(row["bucket"], {"source": f"自动历史 #{saved['id']}",
                        "reason": "无基线" if row["status"] == "报表缺行" else "不可比，基线" + row["status"]})
                    continue
                wanted.remove(row["bucket"])
                links[metric][row["bucket"]] = {"source": f"自动历史 #{saved['id']}", "reason": "",
                    "version": baselines.definitions(old_run)[metric]["version"], "reported": row["reported"]}
                if not ids or ids[-1] != saved["id"]:
                    ids.append(saved["id"])
                if metric not in previous:
                    previous[metric] = {"rows": []}
                previous[metric]["rows"].append({**row, "baseline_id": saved["id"]})
    for metric, groups in pending.items():
        for bucket in groups:
            links[metric].setdefault(bucket, {"source": "自动历史", "reason": "无基线"})
    current["baseline_ids"] = ids
    current["baseline"] = ids[0] if ids else None
    current["uncompared_groups"] = {key: sorted(values) for key, values in pending.items() if values}
    return {"metrics": previous}


MONTHLY_METHOD = (
    "按月度重算值计算，优先用本次数据，缺少的月份查找同文件路径、同模式且计算规则和映射一致的历史记录。"
    "环比与上月、同比与去年同月相比，变化率为（本期－基期）÷ 基期。基期为零不可比，同比须有连续 12 个月的前期数据。"
    "以此前连续 6 个月的均值 ± 3 倍总体标准差（3σ）为参考区间，不含本月，不补零。"
    "窗口内数值完全相同时，任何变化都会越界。短窗口未校正季节性，波动仅作提示，不改变稽核判定。"
)


def month_index(bucket):
    year, month = map(int, bucket.split("-"))
    return year * 12 + month


def monthly_value(row, precision):
    if row.get("status") not in ("通过", "数值偏差") or row.get("expected") is None:
        return None
    try:
        number = Decimal(str(row["expected"]))
        if number.is_finite():
            return audit_summary.round_display(number, precision)
    except InvalidOperation:
        return None


def monthly_change(value, previous):
    if value is None:
        return {"mom": "不可比", "yoy": "不可比", "signal": "本月不可算"}

    def growth(base):
        if base is None:
            return "不可比"
        if base == 0:
            return "不可比（基期为零）"
        return f"{(value-base)/base:+.2%}"

    result = {"mom": growth(previous[0]), "yoy": growth(previous[11]) if None not in previous else "不可比",
              "signal": "历史不足"}
    window = previous[:6]
    if None not in window:
        center, margin = mean(window), 3 * pstdev(window)
        result["signal"] = "高于上限" if value > center + margin else "低于下限" if value < center - margin else "区间内"
        if result["signal"] != "区间内":
            result["level"] = "提示"
    return result


def monthly_comparison(db, run):
    specs = {k: s for k, s in baselines.definitions(run).items() if s.get("grain") == "月份"}
    series, targets, pending = {}, {}, {}
    for key, spec in specs.items():
        targets[key] = {r["bucket"]: month_index(r["bucket"]) for r in run["metrics"][key].get("rows", [])
                        if audit.valid_month(r["bucket"])}
        values = series[key] = {}
        for row in run["metrics"][key].get("rows", []):
            if row["bucket"] in targets[key]:
                values[targets[key][row["bucket"]]] = monthly_value(row, spec["precision"])
        # A missing/blocked current observation must never be replaced by an older one.
        pending[key] = {m-i for m, v in values.items() if v is not None for i in range(1, 13)} - values.keys()
    for _, prior in history_store.prior_workbooks(db, run):
        if not any(pending.values()):
            break
        if prior.get("isolation", {}).get("conditions") != run.get("isolation", {}).get("conditions"):
            continue
        for key, months in pending.items():
            if not months or key not in prior.get("rules", {}) or baselines.mismatch(prior, run, key, history=True):
                continue
            for row in prior["metrics"][key].get("rows", []):
                if not audit.valid_month(row["bucket"]):
                    continue
                month = month_index(row["bucket"])
                if month in months:
                    series[key][month] = monthly_value(row, specs[key]["precision"])
                    months.remove(month)
    output = {}
    for key, buckets in targets.items():
        values = series[key]
        if buckets:
            output[key] = {bucket: monthly_change(values[m], [values.get(m-i) for i in range(1, 13)])
                           for bucket, m in buckets.items()}
    return {"method": MONTHLY_METHOD, "metrics": output}


def comparable_value(metric, value):
    if value is None:
        return None
    precision = audit.DEFINITIONS[metric]["precision"]
    number = Decimal(str(value))
    try:
        return number.quantize(Decimal(1).scaleb(-precision), rounding=ROUND_HALF_UP) if precision else number
    except InvalidOperation:
        return number


def detect_drift(previous, current, *, explicit=False):
    drift = []
    for metric, now in current["metrics"].items():
        before = previous["metrics"].get(metric, {})
        if "rows" not in before or "rows" not in now:
            continue
        old_rows = {row["bucket"]: row for row in before["rows"]}
        new_rows = {row["bucket"]: row for row in now["rows"]}
        keys = old_rows.keys() | new_rows.keys() if explicit else old_rows.keys() & new_rows.keys()
        for bucket in sorted(keys):
            old = old_rows.get(bucket, {})
            new = new_rows.get(bucket, {})
            first = (old.get("status", "无分组"), old.get("difference"))
            second = (new.get("status", "无分组"), new.get("difference"))
            changed = comparable_value(metric, old.get("expected")) != comparable_value(metric, new.get("expected"))
            delta_changed = comparable_value(metric, first[1]) != comparable_value(metric, second[1])
            if first[0] != second[0] or delta_changed or changed:
                drift.append({"metric": metric, "bucket": bucket, "before": first[0], "after": second[0],
                              "baseline_id": old.get("baseline_id", previous.get("id")),
                              "before_expected": old.get("expected"), "after_expected": new.get("expected"),
                              "before_delta": first[1], "after_delta": second[1],
                              "before_reported": old.get("reported"), "after_reported": new.get("reported"),
                              "reason": "同一口径的分组重算值发生变化。" if changed and old and new else
                              new.get("reason") or old.get("reason") or "报表分组或对账状态发生变化。"})
    return drift


def business_sql_changes(db, result):
    # A submitted query can change even when the numerical baseline is unavailable.
    for metric, details in result["metrics"].items():
        current = details.get("sql_checks", {}).get("business", {}).get("fingerprint")
        if not current:
            continue
        previous = db.execute("""SELECT id, json_extract(result, ?) AS fingerprint FROM runs
            WHERE mode=? AND name=? AND fingerprint IS NOT NULL AND
              (json_extract(result, '$.workbook_key')=? OR
               (json_extract(result, '$.workbook_key') IS NULL AND source_hash=?))
            ORDER BY id DESC LIMIT 1""", (f"$.metrics.{metric}.sql_checks.business.fingerprint",
            result["mode"], result["name"], result.get("workbook_key"), result["source_hash"])).fetchone()
        if previous and previous["fingerprint"] != current:
            yield {"metric": metric, "kind": "business_sql", "bucket": "业务 SQL 已变更",
                   "baseline_id": previous["id"], "before": previous["fingerprint"], "after": current,
                   "before_delta": None, "after_delta": None,
                   "reason": "业务 SQL 已变更，仅表示查询文本发生变化。原文仅存本机。"}
