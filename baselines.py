"""Independent frozen observations and per-group comparison evidence."""
from datetime import datetime, timezone
from hashlib import file_digest, sha256
import json
from uuid import uuid4

import audit
import excel_export

TYPES = {"recompute": "本工作台重算", "snapshot": "已冻结快照", "external": "外部报表文件",
         "business": "业务 SQL 结果", "history": "自动历史"}


def schema(db):
    db.execute("""CREATE TABLE IF NOT EXISTS baseline_snapshots (
        id INTEGER PRIMARY KEY, run_id INTEGER NOT NULL, created TEXT NOT NULL,
        confirmed_by TEXT NOT NULL, note TEXT NOT NULL, evidence TEXT NOT NULL)""")
    db.execute("""CREATE TABLE IF NOT EXISTS baseline_exports (
        digest TEXT PRIMARY KEY, evidence TEXT NOT NULL)""")


def definitions(run):
    return {s["key"]: s for s in run.get("metric_snapshot", [])}


def missing(run, metric):
    spec = definitions(run).get(metric, {})
    fields = [label for value, label in ((run.get("months"), "期间"), (run.get("reports_hash"), "报表指纹"),
              (spec.get("version"), "口径版本"), (spec.get("unit") is not None, "单位")) if not value]
    if metric not in audit.BUILTINS and not spec.get("sql_hash"):
        fields.append("SQL 指纹")
    return "不可验证，缺少" + "、".join(fields) if fields else ""


def same_version(prior, spec):
    if prior.get("calculation_version") and spec.get("calculation_version"):
        return prior["calculation_version"] == spec["calculation_version"]
    return bool(prior.get("version")) and prior["version"] == spec.get("version")


def mismatch(old, current, key, *, history=False):
    if reason := missing(old, key):
        return reason
    before, after = set(old["months"]), set(current["months"])
    spec = definitions(current)[key]
    # Automatic monthly history is connected by individual month, never by category alone.
    if before != after and (not history or spec["grain"] == "品类"):
        return ("跨期对比，跨期/不可比。仅基线有 " + ("、".join(sorted(before-after)) or "无")
                + "，仅本次有 " + ("、".join(sorted(after-before)) or "无"))
    prior = definitions(old)[key]
    if not same_version(prior, spec) or (key not in audit.BUILTINS and prior["sql_hash"] != spec["sql_hash"]):
        return "口径变更，不参与数值漂移比较。"
    return ""


def freeze(db, run, payload):
    person, note = payload.get("confirmed_by"), payload.get("note", "")
    if not isinstance(person, str) or not person.strip() or len(person) > 80 or not isinstance(note, str) or len(note) > 500:
        raise ValueError("请填写确认人（最多 80 字），备注最多 500 字。")
    saved = {key: run.get(key) for key in ("name", "months", "metric_snapshot", "reports_hash", "rules",
                                          "period", "timing", "isolation", "gaps", "source_hash", "state_mapping")}
    if run.get("simulated_hash"):
        saved["reports_hash"] = run["simulated_hash"]
    if run.get("mode") == "custom_base" and run.get("report_months") != run["months"]:
        raise ValueError("自选文件的期间缺失或不一致，请先核实期间再冻结。")
    saved["metrics"] = {}
    for key in run["rules"]:
        rows = run["metrics"][key].get("rows", [])
        if not rows:
            continue
        if reason := missing(run, key):
            raise ValueError(reason)
        saved["metrics"][key] = {"rows": [
            {field: row[field] for field in ("bucket", "status", "expected", "reported", "difference")}
            for row in rows]}
    if not saved["metrics"]:
        raise ValueError("本次运行没有可冻结的对账分组。")
    created = datetime.now(timezone.utc).isoformat(timespec="seconds")
    row = db.execute("""INSERT INTO baseline_snapshots(run_id,created,confirmed_by,note,evidence)
                        VALUES (?,?,?,?,?)""", (run["id"], created, person.strip(), note.strip(), audit.encode(saved)))
    return {"id": row.lastrowid, "created": created}


def snapshots(db):
    return [{**dict(row), "months": json.loads(row["months"])} for row in db.execute("""SELECT id,run_id,created,confirmed_by,note,
        json_extract(evidence,'$.name') AS name, json_extract(evidence,'$.months') AS months
        FROM baseline_snapshots ORDER BY id DESC""")]


def snapshot(db, identity):
    if type(identity) is not int:
        raise ValueError("请选择一个已冻结快照。")
    row = db.execute("SELECT * FROM baseline_snapshots WHERE id=?", (identity,)).fetchone()
    if not row:
        raise ValueError("找不到已冻结快照。")
    return {**json.loads(row["evidence"]), "id": row["run_id"],
            "frozen": {k: row[k] for k in ("id", "created", "confirmed_by", "note")}}


def export(db, folder, result):
    data = excel_export.baseline_bytes(result)
    digest = sha256(data).hexdigest()
    folder.mkdir(exist_ok=True, parents=True)
    path = folder / ("重算基线-" + uuid4().hex[:12] + ".xlsx")
    with path.open("xb") as stream:
        stream.write(data)
    evidence = {k: result[k] for k in ("metric_snapshot", "months", "source_hash", "isolation")}
    db.execute("INSERT OR IGNORE INTO baseline_exports VALUES (?,?)", (digest, audit.encode(evidence)))
    return {"path": str(path.resolve()), "source": TYPES["recompute"], "months": result["months"]}


def digest(path):
    with audit.excel_path(path).open("rb") as stream:
        return file_digest(stream, "sha256").hexdigest()


def file_origin(db, checksum):
    row = db.execute("SELECT evidence FROM baseline_exports WHERE digest=?", (checksum,)).fetchone()
    return json.loads(row[0]) if row else None


def local_reference(current, kind, outputs):
    metrics = {}
    for key, spec in definitions(current).items():
        result = current["metrics"][key]
        expected = {r["bucket"]: r["expected"] for r in result.get("rows", []) if r["expected"] is not None}
        values = expected if kind == "recompute" else outputs.get(key, {})
        if values:
            rows = audit.compare(expected, values, spec["precision"])
            metrics[key] = {"rows": [r for r in rows if r["bucket"] in values],
                            "fingerprint": result.get("sql_checks", {}).get("business", {}).get("fingerprint")}
        else:
            metrics[key] = {"rows": [], "blocked": result.get("sql_checks", {}).get("business", {}).get("error")
                            or ("未提供该指标的业务 SQL" if kind == "business" else "没有可用的重算值")}
    return {"metrics": metrics, "months": current["months"], "metric_snapshot": current["metric_snapshot"],
            "reports_hash": audit.fingerprint(metrics), "id": None}


def describe(current, prior, kind):
    source = TYPES[kind]
    if prior.get("frozen"):
        source += " #" + str(prior["frozen"]["id"])
    elif prior.get("name"):
        source += " · " + prior["name"]
    summary = {"kind": kind, "source": source, "months": prior.get("months"), "metrics": {},
               "frozen": prior.get("frozen"), "reports_hash": prior.get("reports_hash")}
    for key in current["rules"]:
        old = prior["metrics"].get(key, {})
        rows = old.get("rows", [])
        spec = definitions(prior).get(key, {})
        reason = old.get("blocked") or ("无基线" if not rows else mismatch(prior, current, key))
        coverage = sum(r["status"] != "报表缺行" for r in rows)
        if not coverage and not reason:
            reason = "无基线"
        if rows and not reason and spec["grain"] == "月份":
            outside = {r["bucket"] for r in rows} - set(current["months"])
            if outside:
                reason = "跨期/不可比，基线含范围外月份 " + "、".join(sorted(outside))
        summary["metrics"][key] = {"version": spec.get("version"), "coverage": coverage, "reason": reason,
                                   "sql_hash": spec.get("sql_hash"), "business_hash": old.get("fingerprint")}
    if kind == "external":
        summary["version_note"] = "外部文件仅提供报表值。版本为核对时采用的本地口径，外部生成口径不可验证。"
    elif kind == "business":
        summary["version_note"] = "版本为核对时采用的本地口径。业务 SQL 另记指纹，请核实其期间筛选。"
    return summary


def link(current, prior, kind):
    """Select only comparable observations. Never manufacture a value for an absent group."""
    current["group_baselines"] = {}
    current["uncompared_groups"] = {}
    summary = current["baseline_info"] = describe(current, prior, kind)
    comparable = {"id": prior.get("id"), "metrics": {}}
    for key, meta in summary["metrics"].items():
        groups = current["group_baselines"][key] = {}
        old = prior["metrics"].get(key, {})
        by_key = {row["bucket"]: row for row in old.get("rows", [])}
        accepted = []
        for row in current["metrics"][key].get("rows", []):
            bucket = row["bucket"]
            earlier = by_key.get(bucket)
            reason = meta["reason"] or ("无基线" if not earlier else "")
            if earlier and not reason and earlier["status"] not in ("通过", "数值偏差"):
                reason = "无基线" if earlier["status"] == "报表缺行" else "不可比，基线" + earlier["status"]
            groups[bucket] = {"source": summary["source"], "reason": reason, "version": meta["version"],
                              "reported": earlier.get("reported") if earlier else None}
            if reason:
                current["uncompared_groups"].setdefault(key, []).append(bucket)
            else:
                accepted.append(earlier)
        if accepted:
            comparable["metrics"][key] = {"rows": accepted}
    return comparable
