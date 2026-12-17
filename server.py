"""Serve the audit dashboard on this computer and keep run history in SQLite."""

import argparse
import logging
import datasets
from contextlib import closing, ExitStack
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from errno import EADDRINUSE
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
from pathlib import Path
import socket
import sqlite3
from threading import Lock, Thread
from hashlib import file_digest
from urllib.error import HTTPError, URLError
from urllib.parse import urlsplit
from urllib.request import ProxyHandler, build_opener
import webbrowser
from zipfile import BadZipFile

import audit
import baselines
from history_store import connect as get_db, cleanup
import definition_checks
import report_md
import agent_adapters
import cloud_profiles
import cloud_workbook
import agent_review
import excel_export
import model
import metric_drafts
import workbook_layout as layout
from workbook_profile import sheet_profile
from openpyxl.utils.exceptions import InvalidFileException


ROOT = Path(__file__).resolve().parent
STATIC_PATHS = {
    "/": ("index.html", "text/html; charset=utf-8"),
    "/app.js": ("app.js", "text/javascript; charset=utf-8"),
    "/style.css": ("style.css", "text/css; charset=utf-8"),
}
STATIC = {route: ((ROOT / "web" / file).read_bytes(), kind)
          for route, (file, kind) in STATIC_PATHS.items()}
APP_BUILD = audit.fingerprint([
    *(body.hex() for body, _ in STATIC.values()),
    *((ROOT / file).read_bytes().hex() for file in (
        "server.py", "datasets.py", "history_store.py", "baselines.py", "audit.py", "metrics.json", "metric_registry.py", "metric_drafts.py", "definition_checks.py", "report_md.py", "workbook_layout.py", "agent_review.py",
        "agent_adapters.py", "model_numbers.py", "cloud_profiles.py", "cloud_workbook.py", "evidence.py", "excel_export.py", "model.py", "workbook_reader.py", "workbook_profile.py",
    )),
])
LABELS = {key: values[0] for key, values in audit.METRICS.items()}


def display_metric(key, spec):
    return {"key": key, **{field: spec[field] for field in ("label", "precision", "next_check", "rule_fields")},
            **({"approved_sql": spec["sql"]} if key not in audit.BUILTINS else {})}


DISPLAY = [display_metric(key, spec) for key, spec in audit.DEFINITIONS.items()]


def publish_metric(registry):
    # Keep shared dictionaries in place for modules that imported their references.
    audit.REGISTRY.update(registry)
    definitions = audit.active(registry["metrics"])
    audit.DEFINITIONS.clear()
    audit.DEFINITIONS.update(definitions)
    audit.METRICS.clear()
    LABELS.clear()
    DISPLAY.clear()
    for role, columns in audit.REPORTS.items():
        del columns[1:]
    for key, spec in definitions.items():
        audit.METRICS[key] = (spec["label"], spec["document"], spec["report"], spec["column"],
                              spec["precision"], tuple(spec["related"]))
        audit.REPORTS[spec["report"]].append(spec["column"])
        LABELS[key] = spec["label"]
        DISPLAY.append(display_metric(key, spec))
    for role, columns in audit.REPORTS.items():
        layout.SIGNATURES[role] = tuple(columns) if len(columns) == 2 else (columns[0],)


VERDICTS = agent_review.VERDICTS


def instance_id(history_path):
    return audit.fingerprint([APP_BUILD, str(history_path.resolve())])


def running_instance(port):
    if not port:
        return None
    try:
        opener = build_opener(ProxyHandler({}))
        with opener.open(f"http://127.0.0.1:{port}/api/config", timeout=.7) as response:
            payload = json.loads(response.read(65536))
        return payload.get("instance_id", "") if isinstance(payload, dict) else ""
    except (HTTPError, ValueError):
        return ""
    except (URLError, OSError):
        return None


class WorkbookCache:
    """Keep only the last parsed workbook per server. Never cache audit decisions or SQL results."""

    def __init__(self):
        self.lock = Lock()
        self.key = self.workbook = None
        self.mappings = set()

    def load(self, raw_path, mapping=None, *, with_digest=False):
        paths = datasets.source_paths(raw_path)
        path = "\n".join(map(str, paths))

        def digest():
            return datasets.digest(paths, file_digest)

        with self.lock:
            key = (path, digest(), audit.fingerprint(audit.DEFINITIONS))
            if key != self.key or audit.encode(mapping) not in self.mappings:
                book = audit.load_input(str(path), mapping)
                if digest() != key[1]:
                    raise ValueError("读取期间 Excel 文件已变化，请重新导入。")
                # The browser sends every resolved role on run, including explicit nulls.
                explicit = {role: book["layout"].get(role) for role in audit.ROLE_FIELDS}
                self.mappings = {audit.encode(mapping), audit.encode(explicit)}
                self.key, self.workbook = key, book
            # Only user-supplied document supplements mutate input data.
            book = {**self.workbook, "documents": self.workbook["documents"].copy()}
            if with_digest:
                book["file_digest"] = key[1].hex()
            return book


class DashboardServer(ThreadingHTTPServer):
    def server_close(self):
        super().server_close()
        if hasattr(self, "upload_dir"):
            self.upload_dir.cleanup()

    def server_bind(self):
        if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            self.allow_reuse_address = False
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


def save_verdict(path, run, payload):
    metric, bucket = payload.get("metric"), payload.get("bucket")
    verdict, note = payload.get("verdict"), payload.get("note", "")
    if not isinstance(metric, str) or not any(
            row["bucket"] == bucket for row in run["metrics"].get(metric, {}).get("rows", [])):
        raise ValueError("本次运行没有这个指标分组。")
    if verdict not in VERDICTS or not isinstance(note, str) or len(note) > 1000:
        raise ValueError("请选择有效判定，备注最多 1000 字。")
    created = datetime.now(timezone.utc).isoformat(timespec="microseconds")
    with closing(get_db(path)) as db, db:
        db.execute("""INSERT INTO human_verdicts VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(run_id, metric, bucket) DO UPDATE SET
            verdict=excluded.verdict, note=excluded.note, created=excluded.created""",
            (run["id"], metric, bucket, verdict, note.strip(), created))
    return {"run_id": run["id"], "verdict": verdict, "note": note.strip(), "created": created}


def comparable_retest(original, current, metric):
    before, after = baselines.definitions(original).get(metric, {}), baselines.definitions(current).get(metric, {})
    return (baselines.same_version(before, after)
            and original.get("months") == current.get("months")
            and original.get("isolation", {}).get("conditions", []) == current.get("isolation", {}).get("conditions", []))


def attach_verdicts(db, run):
    # Overlay annotations after serialization so they never become part of a run snapshot.
    rows = {(metric, row["bucket"]): row for metric, result in run["metrics"].items()
            for row in result.get("rows", [])}
    pending = {}
    for item in db.execute("""SELECT v.*, r.result FROM human_verdicts v JOIN runs r ON r.id=v.run_id
            WHERE v.run_id<=? AND (v.run_id=? OR
            (r.mode=? AND json_extract(r.result,'$.workbook_key')=?)) ORDER BY v.run_id DESC""",
            (run["id"], run["id"], run["mode"], run.get("workbook_key"))):
        key = metric, bucket = item["metric"], item["bucket"]
        row = rows.get(key)
        if item["run_id"] != run["id"] and item["verdict"] == "已修复" and run["created"] > item["created"]:
            earlier = json.loads(item["result"])
            if metric in run["rules"] and earlier.get("months") == run.get("months"):
                changed = not comparable_retest(earlier, run, metric)
                if not row or changed or row["status"] in ("报表缺行", "重算缺行"):
                    run.setdefault("unverifiable", []).append({"original": item["run_id"], "metric": metric,
                        "bucket": bucket, "status": "无法复验", "reason": "口径或隔离条件变化" if changed else "缺少可核对的分组"})
                    continue
        if row is None:
            continue
        own = item["run_id"] == run["id"]
        if not own and (run["created"] <= item["created"] or not comparable_retest(json.loads(item["result"]), run, metric)):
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
        for saved in db.execute("""SELECT id,created,result FROM runs WHERE id>? AND mode=?
                AND json_extract(result,'$.workbook_key')=? ORDER BY id DESC""",
                (run["id"], run["mode"], run.get("workbook_key"))):
            later = json.loads(saved["result"])
            for metric, bucket in list(pending):
                row, marked = pending[metric, bucket]
                if saved["created"] <= marked or metric not in later["rules"] or later.get("months") != run.get("months"):
                    continue
                found = next((r for r in later["metrics"][metric].get("rows", []) if r["bucket"] == bucket), None)
                comparable = comparable_retest(run, later, metric) and found and found["status"] not in ("报表缺行", "重算缺行")
                status = ("已复验" if found["status"] == "通过" else "复验未通过") if comparable else "无法复验"
                row["retest"].update(run_id=saved["id"], status=status)
                del pending[metric, bucket]
            if not pending:
                break
    run["conclusion"] = report_md.conclusion(run)


def import_quality(path, book, record):
    digest = book["file_digest"]
    with closing(get_db(path)) as db, db:
        if record:
            db.execute("BEGIN IMMEDIATE")
        row = db.execute("SELECT value FROM dashboard_settings WHERE name='last_import'").fetchone()
        last = json.loads(row[0]) if row else {}
        same = last.get("digest") == digest
        repeat = same if record else same and last["repeat"]
        if record:
            db.executemany("INSERT OR REPLACE INTO dashboard_settings VALUES (?, ?)", [
                ("last_file", "" if book.get("uploaded") else book["path"]), ("last_import", audit.encode({"digest": digest, "repeat": repeat}))])
    quality = {**book["quality"], "digest": digest, "repeat": repeat}
    if record and not repeat:
        quality["comparison"] = " · 与上次导入不同" if last else " · 暂无上次导入记录"
    anchor = quality.pop("anchor", None)
    if repeat:
        quality["checks"] = {**quality["checks"], "疑似重复导入": {"count": 1, "samples": [anchor] if anchor else []}}
    return quality


def last_file(path, new_path=None):
    with closing(get_db(path)) as db, db:
        if new_path is not None:
            db.execute("INSERT OR REPLACE INTO dashboard_settings VALUES ('last_file', ?)", (new_path,))
            return new_path
        row = db.execute("SELECT value FROM dashboard_settings WHERE name='last_file'").fetchone()
    return row["value"] if row else ""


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
    for saved in db.execute("""SELECT id, result FROM runs WHERE mode=? AND name=?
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
                    previous[metric] = {"rows": [], "actual_sql": old.get("actual_sql"),
                                        "conflict": old.get("conflict", []), "id": saved["id"]}
                previous[metric]["rows"].append({**row, "baseline_id": saved["id"]})
    for metric, groups in pending.items():
        for bucket in groups:
            links[metric].setdefault(bucket, {"source": "自动历史", "reason": "无基线"})
    current["baseline_ids"] = ids
    current["baseline"] = ids[0] if ids else None
    current["uncompared_groups"] = {key: sorted(values) for key, values in pending.items() if values}
    return {"metrics": previous}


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
        if before.get("actual_sql") and now.get("actual_sql") and before["conflict"] != now["conflict"]:
            drift.append({"metric": metric, "bucket": "报表逻辑",
                          "baseline_id": before.get("id", previous.get("id")),
                          "before": "有口径冲突" if before["conflict"] else "规则一致",
                          "after": "有口径冲突" if now["conflict"] else "规则一致",
                          "before_delta": None, "after_delta": None,
                          "reason": "报表 SQL 中的规则发生变化，具体字段见指标下的口径冲突。"})
    return drift


def insert_run(db, result):
    result["checks"] = report_md.findings(result)
    for change in result.get("rule_changes", []):
        change["description"] = report_md.change_text(change)
    result["created"] = datetime.now(timezone.utc).isoformat(timespec="microseconds")
    cursor = db.execute(
        """INSERT INTO runs (created, name, mode, source_hash, rule_hash, engine, result)
           VALUES (?, ?, ?, ?, ?, ?, ?)""",
        (result["created"], result["name"], result["mode"], result["source_hash"],
         result["rule_hash"], result["engine"], audit.encode(result)),
    )
    result["id"] = cursor.lastrowid
    return result["id"]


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


def save_run(path, result, custom=None, *, report_sql=None, choice=None):
    baseline_mode = "simulation_base" if result["mode"] == "simulation_changed" else result["mode"]
    with closing(get_db(path)) as db, db:
        db.execute("BEGIN IMMEDIATE")
        if custom is not None:
            custom.update(baseline=None, drift=[], uncompared=[], group_baselines={
                key: {row["bucket"]: {"source": custom["baseline_origin"], "reason": "基线自身",
                                      "reported": row["reported"]} for row in metric.get("rows", [])}
                for key, metric in custom["metrics"].items()})
            insert_run(db, custom)
            if choice:
                choice[1]["id"] = custom["id"]
        if choice:
            kind, reference = choice
            result["baseline"] = reference.get("id")
            result["baseline_name"] = reference.get("name", baselines.TYPES[kind])
            previous = baselines.link(result, reference, kind)
        else:
            previous = historical_baseline(db, result, baseline_mode)
        # The original path-only client also lists group additions/removals as status changes.
        legacy = bool(custom and custom.get("legacy_file_selection"))
        if legacy:
            for key, meta in result["baseline_info"]["metrics"].items():
                if not meta["reason"]:
                    previous["metrics"][key] = custom["metrics"][key]
        result["drift"] = detect_drift(previous, result, explicit=legacy)
        result["drift"].extend(business_sql_changes(db, result))
        result["uncompared"] = [
            metric for metric in result["rules"]
            if metric in result.get("uncompared_groups", {}) or not result["metrics"][metric].get("rows")
            or not previous["metrics"].get(metric, {}).get("rows")
        ]
        insert_run(db, result)
        db.executemany("INSERT INTO business_sql (run_id, metric, sql) VALUES (?, ?, ?)",
                       [(result["id"], metric, sql) for metric, sql in (report_sql or {}).items()])
        attach_verdicts(db, result)
    return result


def get_history(path, run_id=None):
    with closing(get_db(path)) as db:
        if run_id is None:
            return [dict(row) for row in db.execute(
                "SELECT id, created, name, mode, engine FROM runs ORDER BY id DESC LIMIT 100"
            )]
        row = db.execute("SELECT result FROM runs WHERE id = ?", (run_id,)).fetchone()
        if row is None:
            raise ValueError("没有这条运行记录。")
        result = {"id": run_id, **json.loads(row["result"])}
        attach_verdicts(db, result)
    if "group_baselines" not in result or "metric_snapshot" not in result:
        result["group_baselines"] = {
            key: {row["bucket"]: {"source": "历史记录", "reason": baselines.missing(result, key)
                  or "不可验证，缺少逐组基线来源和版本"} for row in metric.get("rows", [])}
            for key, metric in result["metrics"].items()}
    if "metric_snapshot" not in result:
        result["metric_snapshot"] = list(audit.run_definitions(result).values())
    if "prompt" not in result:
        known = {k: v for k, v in result["rules"].items() if k in audit.METRICS}
        result["prompt"] = audit.codex_prompt(result["months"], known)
        for metric in result["metrics"].values():
            for item in metric.get("rows", []):
                item["reason"] = audit.row_reason(item, metric)
    return result


def check_exploration(history, run_id, workbook):
    if type(run_id) is not int:
        raise ValueError("请从原诊断报告重新进入数据探索。")
    run = get_history(history, run_id)
    if (run.get("workbook_key") != audit.fingerprint(workbook["path"].casefold())
            or run.get("source_hash") != workbook["source_hash"]
            or ("reports_hash" in run and run["reports_hash"] != audit.fingerprint(workbook["reports"]))):
        raise ValueError("工作簿与诊断报告不一致，请使用原文件。映射或数据有变化时请重新校验。")


def input_version(workbook):
    data = {key: workbook[key] for key in ("source_hash", "reports", "documents", "layout", "row_numbers", "observations", "units", "period")}
    return audit.fingerprint({**data, "file": workbook.get("file_digest"), "definitions": audit.DEFINITIONS})


def saved_rules(path, workbook):
    document_hash = audit.document_hash(workbook)
    workbook_key = audit.fingerprint(workbook["path"].casefold())
    legacy_hash = audit.fingerprint(workbook["documents"]) if workbook["documents"] else document_hash
    saved = {}
    with closing(get_db(path)) as db:
        rows = db.execute("""SELECT result FROM runs
            WHERE json_extract(result, '$.document_hash') IN (?, ?) ORDER BY id DESC""", (document_hash, legacy_hash))
        for row in rows:
            previous = json.loads(row["result"])
            if previous.get("workbook_key", workbook_key) != workbook_key:
                continue
            if not previous.get("workbook_key") and previous["name"] != workbook["name"]:
                continue
            for metric, rule in previous["rules"].items():
                if metric in audit.BUILTINS and previous["metrics"].get(metric, {}).get("rows"):
                    saved.setdefault(metric, rule)
            if saved.keys() == audit.BUILTINS:
                break
    return saved


class Dashboard(BaseHTTPRequestHandler):
    def local_request(self):
        host = f"127.0.0.1:{self.server.server_port}"
        return self.headers.get("Host") == host and self.headers.get("Origin", f"http://{host}") == f"http://{host}"

    def send_content(self, body, kind, status=200, filename=None):
        self.send_response(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        if filename:
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.send_header("Content-Security-Policy", "default-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'")
        self.end_headers()
        self.wfile.write(body)

    def send_json(self, payload, status=200):
        self.send_content(audit.encode(payload).encode("utf-8"), "application/json; charset=utf-8", status)

    def do_GET(self):
        with metric_drafts.reading():
            self.get_request_data()

    def get_request_data(self):
        if not self.local_request():
            self.send_json({"error": "请使用 127.0.0.1 打开本地看板。"}, 403)
            return
        path = urlsplit(self.path).path
        try:
            if path in STATIC:
                body, kind = STATIC[path]
                self.send_content(body, kind)
            elif path == "/api/config":
                providers = agent_adapters.describe()
                self.send_json({"model": model.configured(), "labels": LABELS, "local_agent": bool(providers),
                                "metrics": DISPLAY, "fields": audit.FIELDS,
                                "agents": providers, "last_path": last_file(self.server.history_path),
                                "instance_id": instance_id(self.server.history_path)})
            elif path == "/api/metrics":
                self.send_json(metric_drafts.catalog())
            elif path == "/api/cloud/profiles":
                self.send_json(cloud_profiles.profiles(self.server.history_path))
            elif path == "/api/baselines":
                with closing(get_db(self.server.history_path)) as db:
                    self.send_json(baselines.snapshots(db))
            elif path == "/api/history":
                self.send_json(get_history(self.server.history_path))
            elif path.startswith("/api/markdown/") and path.rsplit("/", 1)[-1].isdigit():
                run = get_history(self.server.history_path, int(path.rsplit("/", 1)[-1]))
                review = agent_review.review_state(self.server.history_path, run)
                self.send_content(report_md.render(run, review, f"http://127.0.0.1:{self.server.server_port}").encode("utf-8"), "text/markdown; charset=utf-8",
                                  filename=f"audit-{run['id']}.md")
            elif path.startswith("/api/history/") and path.rsplit("/", 1)[-1].isdigit():
                self.send_json(get_history(self.server.history_path, int(path.rsplit("/", 1)[-1])))
            elif path.startswith("/api/agent/") and path.rsplit("/", 1)[-1].isdigit():
                run = get_history(self.server.history_path, int(path.rsplit("/", 1)[-1]))
                if path.startswith("/api/agent/task/"):
                    self.send_json({"prompt": agent_review.INSTRUCTION + "\n\n" + audit.encode(agent_review.task(run))})
                elif path.startswith("/api/agent/status/"):
                    state = agent_review.review_state(self.server.history_path, run)
                    if state["status"] == "done":
                        state["evidence_states"] = {item["id"]: item["state"] for item in agent_review.task(run)["evidence"]}
                    self.send_json(state)
                else:
                    self.send_json({"error": "找不到操作。"}, 404)
            else:
                self.send_json({"error": "找不到页面。"}, 404)
        except ValueError as error:
            self.send_json({"error": str(error)}, 400)
        except sqlite3.Error as error:
            self.send_json({"error": f"读取运行记录失败：{error}"}, 500)

    def do_POST(self):
        if self.path in ("/api/metrics/approve", "/api/metrics/change"):
            return self.process_post()
        with metric_drafts.reading():
            self.process_post()

    def load_input(self, payload):
        if not isinstance(payload.get("path"), str):
            raise ValueError("请先导入工作簿。")
        cache = vars(self.server).setdefault("workbook_cache", WorkbookCache())
        book = cache.load(payload["path"], payload.get("mapping"), with_digest=True)
        paths = datasets.source_paths(book["path"])
        uploads = getattr(self.server, "upload_dir", None)
        book["uploaded"] = bool(uploads and any(p.is_relative_to(uploads.name) for p in paths))
        if datasets.requires_preview(paths) and payload.get("preview_digest") != book["file_digest"]:
            raise ValueError("请先预览并确认文件、编码与分隔符。如文件已变化，请重新预览。")
        return book

    def process_post(self):
        if not self.local_request():
            self.send_json({"error": "只接受本机看板发出的请求。"}, 403)
            return
        try:
            if self.path == "/api/files/upload" and self.headers.get_content_type() == "application/octet-stream":
                self.send_json(datasets.upload(self.server, self.headers, self.rfile))
                return
            if self.headers.get_content_type() != "application/json":
                raise ValueError("请通过看板提交请求。")
            length = int(self.headers.get("Content-Length", "0"))
            limit = 1_000_000 if self.path == "/api/export" else 350_000 if self.path in {"/api/run", "/api/issues", "/api/baselines/preview", "/api/baselines/export"} else 100_000
            if not 0 < length <= limit:
                raise ValueError("请求长度有误。")
            payload = json.loads(self.rfile.read(length))
            if not isinstance(payload, dict):
                raise ValueError("请求内容格式有误。")
            history = self.server.history_path
            if self.path == "/api/history/cleanup":
                self.send_json(cleanup(history, payload.get("keep"), payload.get("confirm", False)))
                return
            if self.path == "/api/baselines/export" and "run_id" in payload:
                if type(payload["run_id"]) is not int:
                    raise ValueError("请选择已完成的运行。")
                result = get_history(history, payload["run_id"])
                if any(baselines.missing(result, k) for k in result["rules"]):
                    raise ValueError("历史记录缺少口径证据，无法导出基线。")
                with closing(get_db(history)) as db, db:
                    exported = baselines.export(db, getattr(self.server, "reports_dir", ROOT / "reports"), result)
                self.send_json(exported)
                return
            if self.path == "/api/baselines/freeze":
                if type(payload.get("run_id")) is not int:
                    raise ValueError("请选择要冻结的运行。")
                run = get_history(history, payload["run_id"])
                with closing(get_db(history)) as db, db:
                    frozen = baselines.freeze(db, run, payload)
                self.send_json(frozen)
                return
            if self.path == "/api/metrics/approve":
                self.send_json(metric_drafts.approve(payload, publish_metric))
                return
            if self.path == "/api/metrics/change":
                self.send_json(metric_drafts.change(payload, publish_metric))
                return
            if self.path == "/api/metrics/restore":
                self.send_json(metric_drafts.restore(payload))
                return
            if self.path == "/api/metrics/discard":
                self.send_json(metric_drafts.discard(payload))
                return
            if self.path == "/api/metrics/preview":
                workbook = self.load_input(payload)
                definition_checks.supplement(workbook, payload.get("document", ""), audit.DEFINITIONS)
                if payload.get("version") != input_version(workbook):
                    raise ValueError("文件或指标配置已变化，请重新导入。")
                if "months" in payload:
                    workbook = audit.select_period(workbook, payload["months"])
                self.send_json(metric_drafts.preview(payload, workbook))
                return
            if self.path == "/api/metrics/draft":
                cloud = agent_adapters.cloud_settings(cloud_profiles.resolve(history, payload["cloud"])) if "cloud" in payload else None
                self.send_json(metric_drafts.draft(payload, cloud))
                return
            if self.path == "/api/cloud/profiles":
                self.send_json(cloud_profiles.change(history, payload))
                return
            if self.path in ("/api/cloud/settings", "/api/cloud/test"):
                settings = agent_adapters.cloud_settings(cloud_profiles.resolve(history, payload, allow_model_change=True))
                if self.path == "/api/cloud/test":
                    reply = agent_adapters.run_adapter("cloud", settings, '仅返回 JSON 对象 {"ok":true}。', {"test": True})
                    if not isinstance(reply, dict) or reply.get("ok") is not True:
                        raise ValueError("已连接服务商，但模型未按要求返回测试 JSON。")
                self.send_json({"endpoint": settings[0], "model": settings[1]})
                return
            if self.path in ("/api/cloud/analyze", "/api/agent/run", "/api/import", "/api/run") and "cloud" in payload:
                payload["cloud"] = cloud_profiles.resolve(history, payload["cloud"])
            if self.path in {"/api/export", "/api/agent/run", "/api/agent/import", "/api/agent/decision", "/api/verdict"}:
                self.report_action(payload)
                return
            if not isinstance(payload, dict) or not isinstance(payload.get("path"), str):
                raise ValueError("请填写 Excel 路径。")
            if self.path in ("/api/cloud/preview", "/api/cloud/analyze"):
                if self.path == "/api/cloud/preview" and "explore_run" in payload:
                    current = self.load_input(payload)
                    check_exploration(history, payload["explore_run"], current)
                self.send_json(cloud_workbook.process(payload, send=self.path == "/api/cloud/analyze"))
                return
            if self.path == "/api/files/preview":
                self.send_json(datasets.preview(payload["path"]))
                return
            if self.path == "/api/preflight":
                paths = datasets.source_paths(payload["path"])
                if datasets.requires_preview(paths) and payload.get("preview_digest") != datasets.digest(paths).hex():
                    raise ValueError("请先预览并确认文件。")
                mapping = payload.get("mapping")
                if mapping is None:
                    mapping, _, _ = datasets.match_plan(history, payload["path"])
                self.send_json(audit.preflight(payload["path"], mapping, confirmed=True))
                return
            if self.path == "/api/headers":
                self.send_json({"headers": audit.read_header(payload["path"], payload.get("sheet"), payload.get("row"))})
                return
            if self.path == "/api/profile":
                self.send_json(sheet_profile(payload["path"], payload.get("sheet"), payload.get("header")))
                return
            if self.path not in {"/api/import", "/api/run", "/api/issues", "/api/baselines/preview", "/api/baselines/export"}:
                self.send_json({"error": "找不到操作。"}, 404)
                return
            plan_status, changed, previous_digest = "", [], None
            if self.path == "/api/import" and "mapping" not in payload and "explore_run" not in payload:
                plan, changed, previous_digest = datasets.match_plan(history, payload["path"])
                if plan:
                    payload["mapping"] = plan
                    plan_status = "已按文件名和表头复用保存的映射。"
                elif changed:
                    plan_status = "以下角色的表名或表头已变化，未套用旧映射。请核对并应用映射。" + "、".join(changed)
            workbook = self.load_input(payload)
            if previous_digest and previous_digest != workbook["file_digest"]:
                raise ValueError("复用映射时文件已变化，请重新导入。")
            definition_checks.supplement(workbook, payload.get("document", ""), audit.DEFINITIONS)
            enabled = self.path in {"/api/run", "/api/import"} and payload.get("model") is True
            cloud = agent_adapters.cloud_settings(payload["cloud"]) if enabled and "cloud" in payload else None
            if enabled and not cloud and not model.configured():
                raise ValueError("请先配置模型，或取消使用模型。")
            if self.path == "/api/import":
                if "explore_run" in payload:
                    check_exploration(history, payload["explore_run"], workbook)
                if payload.get("save_mapping") is True and isinstance(payload.get("mapping"), dict):
                    datasets.save_plan(history, workbook)
                    plan_status = "已保存映射。换月后会核对文件名和表头。"
                quality = import_quality(history, workbook, True)
                saved = saved_rules(self.server.history_path, workbook)
                draft_warning = ""
                rules = audit.proposals(workbook)
                if enabled and saved.keys() != audit.BUILTINS:
                    try:
                        rules = model.draft(workbook, cloud)
                    except ValueError:
                        draft_warning = "模型未能解析文档，已载入本地候选规则。请逐项核实。"
                self.send_json({
                    "plan_status": plan_status, "mapping_changed": changed,
                    "preview_digest": payload.get("preview_digest"), "uploaded": workbook["uploaded"],
                    "quality": quality, "draft_warning": draft_warning, "metrics": DISPLAY,
                    "workbook_key": audit.fingerprint(workbook["path"].casefold()),
                    "source_hash": workbook["source_hash"], "reports_hash": audit.fingerprint(workbook["reports"]),
                    "document": payload.get("document", ""),
                    "schema": model.schema(),
                    "extracted": {key: definition_checks.extract(key, audit.evidence(workbook, key), spec["document"])
                                  for key, spec in audit.DEFINITIONS.items()},
                    **{key: workbook[key] for key in ("path", "name", "sheets", "months", "catalog", "layout", "sheet_names")},
                    "version": None if changed else input_version(workbook), "rules": {**rules, **saved}, "saved": list(saved),
                    "readiness": audit.workbook_readiness(workbook),
                    "period": workbook["period"], "units": workbook["units"], "format_risks": workbook["format_risks"],
                    "metric_units": {k: audit.unit_info(workbook, k) for k in audit.METRICS},
                    "recognition": layout.describe(workbook["catalog"], audit.ROLE_FIELDS, workbook["layout"]),
                    "key_fields": sorted(audit.KEY_FIELDS),
                    "roles": [{"id": role, "label": layout.LABELS[role],
                               "fields": {field: layout.ALIASES.get(field, ()) for field in fields}}
                              for role, fields in audit.ROLE_FIELDS.items()],
                    "prompt": audit.codex_prompt(workbook["months"]),
                    "evidence": {metric: audit.evidence(workbook, metric) for metric in LABELS},
                })
                return
            if payload.get("version") != input_version(workbook):
                raise ValueError("Excel 内容已变更或指标配置已更新，请重新读入并确认口径。")
            if not isinstance(payload.get("rules"), dict):
                raise ValueError("请提交已确认的口径。")
            mode = payload.get("mode")
            if mode not in {"excel", "simulation_base", "simulation_changed"}:
                raise ValueError("请选择一个当前报表。")
            original_hash = audit.fingerprint(workbook["reports"])
            workbook = audit.prepare_run(workbook, payload)
            active = audit.active_rules(workbook, payload["rules"])
            if self.path == "/api/issues":
                issues = audit.row_issues(workbook, active, mode)
                groups = {}
                for issue in issues:
                    name = issue["condition"]
                    groups[name] = groups.get(name, 0) + 1
                self.send_json({"issues": issues[:200], "total": len(issues), "groups": groups})
                return
            workbook["quality"] = import_quality(history, workbook, False)
            preview = self.path == "/api/baselines/preview"
            if self.path == "/api/baselines/export":
                computed = audit.run_audit(workbook, payload["rules"], "simulation_base",
                                           isolate=payload.get("isolate"), preview=True)
                with closing(get_db(history)) as db, db:
                    exported = baselines.export(db, getattr(self.server, "reports_dir", ROOT / "reports"), computed)
                self.send_json(exported)
                return
            baseline_path = payload.get("baseline_path")
            kind = payload.get("baseline_type", "external" if baseline_path else "history")
            if not isinstance(kind, str) or kind not in baselines.TYPES:
                raise ValueError("请选择支持的基线来源。")
            if kind == "external" and (not isinstance(baseline_path, str) or not baseline_path.strip()):
                raise ValueError("请填写自选基线 Excel 的完整路径。")
            if kind == "business" and (mode != "excel" or not payload.get("report_sql")):
                raise ValueError("请选择 Excel 业务方报表并填写业务 SQL。")
            generator = model.sql_generator(workbook, cloud) if enabled else None
            top_n = payload.get("top_n", 20)
            outputs = {}
            result = audit.run_audit(workbook, payload["rules"], mode, generator, top_n=top_n,
                                     report_sql=payload.get("report_sql"), isolate=payload.get("isolate"),
                                     business_values=outputs if kind == "business" else None, preview=preview)
            result["reports_hash"] = original_hash
            result["dataset"] = datasets.requires_preview(datasets.source_paths(workbook["path"]))
            if mode != "excel":
                result["simulated_hash"] = audit.fingerprint({
                    key: [(r["bucket"], r["reported"]) for r in metric.get("rows", [])]
                    for key, metric in result["metrics"].items()})
            custom = reference = None
            if kind == "external":
                checksum = baselines.digest(baseline_path)
                baseline = audit.load_baseline(baseline_path, workbook, active,
                                               allow_different_period="baseline_type" in payload)
                if checksum != baselines.digest(baseline_path):
                    raise ValueError("基线文件在读取时发生变化，请重新选择。")
                with closing(get_db(history)) as db:
                    origin = baselines.file_origin(db, checksum)
                source_conditions = set(result["isolation"]["conditions"]) & {
                    token for i in result["issues"] if i["role"] in audit.SOURCES
                    for token in (i["condition"], i["condition"] + " · " + i["cell"])}
                custom = audit.run_audit(baseline, payload["rules"], "custom_base", reference=result,
                                         top_n=top_n, isolate=sorted(source_conditions), preview=preview)
                custom["baseline_origin"] = baselines.TYPES["recompute" if origin else "external"]
                custom["legacy_file_selection"] = "baseline_type" not in payload
                custom["file_digest"] = checksum
                custom["report_months"] = origin["months"] if origin else baseline["baseline_months"]
                reference = {**custom, "months": baseline["baseline_months"]}
                if origin:
                    kind = "recompute"
                    reference.update(months=origin["months"], metric_snapshot=origin["metric_snapshot"])
            elif kind == "snapshot":
                with closing(get_db(history)) as db:
                    reference = baselines.snapshot(db, payload.get("snapshot_id"))
            elif kind != "history":
                reference = baselines.local_reference(result, kind, outputs)
            if preview:
                if not reference:
                    raise ValueError("自动历史按分组匹配，运行后查看。")
                self.send_json(baselines.describe(result, reference, kind))
                return
            self.send_json(save_run(history, result, custom=custom, report_sql=payload.get("report_sql"),
                                    choice=(kind, reference) if reference else None))
        except (ValueError, TypeError, OSError, BadZipFile, InvalidFileException) as error:
            self.send_json({"error": str(error)}, 400)
        except sqlite3.Error as error:
            self.send_json({"error": f"保存运行记录失败：{error}"}, 500)

    def report_action(self, payload):
        if not isinstance(payload, dict) or type(payload.get("run_id")) is not int:
            raise ValueError("缺少运行编号。")
        history = self.server.history_path
        run = get_history(history, payload["run_id"])
        if self.path == "/api/verdict":
            self.send_json(save_verdict(history, run, payload))
        elif self.path == "/api/export":
            review = agent_review.review_state(history, run)
            content = excel_export.build_export(run, payload.get("selection"), review)
            self.send_content(content, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                              filename=f"audit-filtered-{run['id']}.xlsx")
        elif self.path == "/api/agent/run":
            provider = payload.get("provider", "cloud")
            cloud = payload.get("cloud")
            if provider == "cloud" and cloud is None:
                active = next((p for p in cloud_profiles.profiles(history) if p["active"]), None)
                if not active:
                    raise ValueError("请先启用全局模型，或在高级选项中选择本次诊断工具。")
                cloud = cloud_profiles.resolve(history, active)
            self.send_json(agent_review.start(history, agent_review.task(run), provider, cloud,
                                              definitions=audit.run_definitions(run)))
        else:
            if self.path == "/api/agent/decision":
                agent_review.decide(history, run, payload)
            else:
                agent_review.save(history, run["id"], payload.get("result"), agent_review.task(run),
                                  definitions=audit.run_definitions(run))
            self.send_json(agent_review.review_state(history, run))


def main():
    logging.basicConfig(level=logging.INFO, format="%(message)s")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--port", type=int, default=8770)
    parser.add_argument("--history", type=Path, default=ROOT / "data" / "history.sqlite3")
    parser.add_argument("--open", action="store_true", help="open the dashboard in the default browser")
    options = parser.parse_args()
    port = options.port
    if options.open:
        running = running_instance(port)
        if running == instance_id(options.history):
            webbrowser.open(f"http://127.0.0.1:{port}/")
            return
        if running is not None:
            port = 0
    try:
        server = DashboardServer(("127.0.0.1", port), Dashboard)
    except OSError as error:
        if not options.open or not port or (error.errno != EADDRINUSE and getattr(error, "winerror", None) not in {10013, 10048}):
            raise
        server = DashboardServer(("127.0.0.1", 0), Dashboard)
    with server, ExitStack() as stack:
        get_db(options.history).close()
        server.history_path = options.history
        # Old bookmarks and already-open tabs must use the same import API.
        if server.server_port == 8770:
            try:
                legacy = DashboardServer(("127.0.0.1", 8765), Dashboard)
            except OSError as error:
                print(f"旧入口 8765 不可用，请使用下方地址。{error}", flush=True)
            else:
                stack.enter_context(legacy)
                legacy.history_path = options.history
                thread = Thread(target=legacy.serve_forever, daemon=True)
                thread.start()
                stack.callback(thread.join)
                stack.callback(legacy.shutdown)
        address = f"http://127.0.0.1:{server.server_port}/"
        print(f"本地看板 {address}", flush=True)
        if options.open:
            webbrowser.open(address)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()
