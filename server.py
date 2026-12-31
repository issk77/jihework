"""本机 HTTP 服务与全部 `/api/*` 路由；串联导入、稽核、历史库、导出确认和静态页面，支持 `--port`、`--history`、`--open`。"""

import argparse
import logging
import operations
import contributions
from tempfile import TemporaryDirectory
import baseline_mapping
import datasets
from contextlib import closing, ExitStack
from datetime import datetime, timezone
from run_comparison import compare_runs, attach_verdicts, historical_baseline, detect_drift, business_sql_changes, monthly_comparison
from errno import EADDRINUSE
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
from pathlib import Path
import socket
import sqlite3
import sys
from threading import Lock, Thread
import traceback
from hashlib import file_digest
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs, urlsplit
from urllib.request import ProxyHandler, build_opener
import webbrowser
from zipfile import BadZipFile

import audit
import audit_summary
import baselines
import standards
import source_manifest
from history_store import connect as get_db, cleanup
import definition_checks
import report_md
import reproduction
import agent_adapters
import cloud_profiles
import cloud_workbook
import agent_review
import excel_export
import model
import metric_drafts
import workbook_layout as layout
from workbook_profile import sheet_profile
from workbook_reader import load_calamine
from openpyxl.utils.exceptions import InvalidFileException


ROOT = Path(__file__).resolve().parent
ISSUE_PREVIEW_LIMIT = 200
STATIC_PATHS = {
    "/": ("index.html", "text/html; charset=utf-8"),
    "/vendor/echarts-6.1.0.min.js": ("vendor/echarts-6.1.0.min.js", "text/javascript; charset=utf-8"),
    "/dashboard.js": ("dashboard.js", "text/javascript; charset=utf-8"),
    "/report.js": ("report.js", "text/javascript; charset=utf-8"),
    "/app.js": ("app.js", "text/javascript; charset=utf-8"),
    "/style.css": ("style.css", "text/css; charset=utf-8"),
}
STATIC = {route: ((ROOT / "web" / file).read_bytes(), kind)
          for route, (file, kind) in STATIC_PATHS.items()}
APP_BUILD = audit.fingerprint([
    *(body.hex() for body, _ in STATIC.values()),
    *((ROOT / file).read_bytes().hex() for file in (
        "server.py", "baseline_mapping.py", "operations.py", "contributions.py", "standards.py", "source_manifest.py", "diagnostics.py", "audit_summary.py", "run_comparison.py", "datasets.py", "history_store.py", "baselines.py", "audit.py", "metrics.json", "metric_config.py", "metric_registry.py", "metric_drafts.py", "definition_checks.py", "report_md.py", "workbook_layout.py", "agent_review.py",
        "agent_adapters.py", "model_numbers.py", "cloud_profiles.py", "cloud_workbook.py", "evidence.py", "excel_export.py", "reproduction.py", "model.py", "workbook_reader.py", "workbook_profile.py",
    )),
])
LABELS = {key: values[0] for key, values in audit.METRICS.items()}


def display_metric(key, spec):
    return {"key": key, **{field: spec[field] for field in ("label", "precision", "next_check", "rule_fields", "grain")},
            **({"approved_sql": spec["sql"]} if "sql" in spec else {"calculation": spec["calculation"]})}


DISPLAY = [display_metric(key, spec) for key, spec in audit.DEFINITIONS.items()]


def publish_metric(registry):
    # Keep shared dictionaries in place for modules that imported their references.
    metric_drafts.upgrade(registry)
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
        audit.MAPPING_FIELDS[role] = columns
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

        operations.stage("读取文件并校验指纹")
        with self.lock:
            operations.check()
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
    def __init__(self, address, handler, *, shared=None):
        self.baseline_session = shared.baseline_session if shared else baselines.Session()
        super().__init__(address, handler)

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
        db.execute("BEGIN IMMEDIATE")
        if not db.execute("SELECT 1 FROM runs WHERE id=?", (run["id"],)).fetchone():
            raise ValueError("这条运行记录已清理，请刷新历史。")
        db.execute("""INSERT INTO human_verdicts VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(run_id, metric, bucket) DO UPDATE SET
            verdict=excluded.verdict, note=excluded.note, created=excluded.created""",
            (run["id"], metric, bucket, verdict, note.strip(), created))
    return {"run_id": run["id"], "verdict": verdict, "note": note.strip(), "created": created}


def import_quality(path, book, record):
    digest = book["file_digest"]
    with closing(get_db(path)) as db, db:
        if record:
            db.execute("BEGIN IMMEDIATE")
        row = db.execute("SELECT value FROM dashboard_settings WHERE name='last_import'").fetchone()
        last = json.loads(row[0]) if row else {}
        same = last.get("digest") == digest
        repeat = same if record else same and last["repeat"]
        imported = last.get("imported") if same and not record else None
        quality = source_manifest.stamp(book["quality"], imported)
        if record:
            db.executemany("INSERT OR REPLACE INTO dashboard_settings VALUES (?, ?)", [
                ("last_file", "" if book.get("uploaded") else book["path"]), ("last_import", audit.encode({"digest": digest, "repeat": repeat, "imported": quality["files"][0]["imported"]}))])
    quality = {**quality, "digest": digest, "repeat": repeat}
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


def insert_run(db, result):
    result["checks"] = audit_summary.findings(result)
    result["monthly"] = monthly_comparison(db, result)
    for change in result.get("rule_changes", []):
        change["description"] = audit_summary.change_text(change)
    result["created"] = datetime.now(timezone.utc).isoformat(timespec="microseconds")
    cursor = db.execute(
        """INSERT INTO runs (created, name, mode, source_hash, rule_hash, engine, result)
           VALUES (?, ?, ?, ?, ?, ?, ?)""",
        (result["created"], result["name"], result["mode"], result["source_hash"],
         result["rule_hash"], result["engine"], audit.encode(result)),
    )
    result["id"] = cursor.lastrowid
    return result["id"]


def save_run(path, result, custom=None, *, report_sql=None, choice=None):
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
            if reference.get("standard"):
                previous = standards.link(result, reference)
            else:
                result["baseline"] = reference.get("id")
                result["baseline_name"] = reference.get("name", baselines.TYPES[kind])
                previous = baselines.link(result, reference, kind)
        else:
            previous = historical_baseline(db, result, result["mode"])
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
        operations.check()
        insert_run(db, result)
        db.executemany("INSERT INTO business_sql (run_id, metric, sql) VALUES (?, ?, ?)",
                       [(result["id"], metric, sql) for metric, sql in (report_sql or {}).items()])
        attach_verdicts(db, result)
        retests = [dict(row["retest"], metric=key, bucket=row["bucket"])
                   for key, metric in result["metrics"].items() for row in metric.get("rows", []) if row.get("retest")]
        db.executemany("INSERT INTO run_retests VALUES (?, ?, ?, ?, ?, ?)",
                       [(t["original"], result["id"], t["metric"], t["bucket"], t["status"], t.get("reason"))
                        for t in retests + result.get("unverifiable", [])])
        operations.stage("正在提交运行记录", seal=True)
    result.pop("input_ref", None)
    return result


def issue_preview(issues, row_ids=None):
    """Group status warnings before applying the display limit. Keep source issues untouched."""
    visible, states = [], {}
    total = displayed = 0

    def example(issue):
        point = {k: issue[k] for k in ("sheet", "row", "cell", "condition")}
        if row_ids is not None:
            point["row_id"] = row_ids[issue["sheet"], issue["row"]]
        return point

    for issue in issues:
        total += 1
        status = issue.get("severity") == "警告" and issue.get("field") == "订单状态"
        if status:
            key = issue["problem"], issue["raw"]
            if key in states:
                group = states[key]
                if group is not None:
                    if "examples" not in group:
                        group.update(count=1, examples=[example(group)], isolated_count=int(group.get("isolated", False)))
                    group["count"] += 1
                    group["isolated_count"] += int(issue.get("isolated", False))
                    if len(group["examples"]) < 3:
                        group["examples"].append(example(issue))
                continue
        displayed += 1
        item = None
        if len(visible) < ISSUE_PREVIEW_LIMIT:
            item = dict(issue)
            if row_ids is not None:
                item["row_id"] = row_ids[issue["sheet"], issue["row"]]
            visible.append(item)
        if status:
            states[key] = item
    preview = {"issues": visible}
    if displayed != total:
        preview["issues_display_total"] = displayed
    return preview


def get_history(path, run_id=None, *, preview=False, with_source=False):
    with closing(get_db(path)) as db:
        if run_id is None:
            rows = db.execute("""SELECT id, created, name, mode, engine,
                json_extract(result,'$.comparison_key') AS comparison_key,
                json_extract(result,'$.months') AS months, json_extract(result,'$.isolation') AS isolation
                FROM runs ORDER BY id DESC""")
            return [{**dict(row), "months": json.loads(row["months"] or "[]"),
                     "isolation": json.loads(row["isolation"] or "{}")} for row in rows]
        query = "SELECT result FROM runs WHERE id = ?"
        if preview:
            query = """SELECT json_remove(result, '$.issues') AS result,
                       json_array_length(result, '$.issues') AS total FROM runs WHERE id = ?"""
        row = db.execute(query, (run_id,)).fetchone()
        if row is None:
            raise ValueError("没有这条运行记录。")
        result = {"id": run_id, **json.loads(row["result"])}
        if preview:
            result["issues_total"] = row["total"] or 0
            items = db.execute("""SELECT item.value FROM runs r, json_each(r.result, '$.issues') item
                                   WHERE r.id = ?""", (run_id,))
            result.update(issue_preview(json.loads(item[0]) for item in items))
        if "monthly" not in result:
            result["monthly"] = monthly_comparison(db, result)
        attach_verdicts(db, result)
    if not with_source:
        result.pop("input_ref", None)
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


def check_exploration(runs, run_id, workbook):
    if type(run_id) is not int:
        raise ValueError("请从原诊断报告重新进入数据探索。")
    run = get_history(runs, run_id)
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


def demo_book(history):
    # Keep the example independent of the last user import and any cloud configuration.
    history.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=history.parent) as temp:
        orders, report = Path(temp) / "示例订单.csv", Path(temp) / "示例月报.csv"
        orders.write_text("order_id,订单状态,下单时间\nA001,已支付,2026-01-05\nA002,已支付,2026-01-08\nA003,已取消,2026-01-09\n", encoding="utf8")
        report.write_text("月份,有效订单数\n2026-01,3\n", encoding="utf8")
        return audit.load_input(str(orders) + "\n" + str(report))


def trial_run(history):
    book = demo_book(history)
    rules = {"orders": {"states": ["已支付"], "time_field": "下单时间", "deduplicate": True}}
    book = audit.prepare_run(book, {"rules": rules, "confirmed_fields": rules, "months": book["months"], "mode": "excel"})
    run = audit.run_audit(book, rules, "excel")
    run.update(demo=True, name="示例 · 三笔订单", issues_total=len(run["issues"]), mapping_hash=audit.fingerprint(book["layout"]))
    return save_run(history, run)


def clear_demo(history, identity):
    if type(identity) is not int:
        raise ValueError("请选择示例运行。")
    with closing(get_db(history)) as db, db:
        db.execute("BEGIN IMMEDIATE")
        if not db.execute("SELECT 1 FROM runs WHERE id=? AND json_extract(result,'$.demo')=1", (identity,)).fetchone():
            raise ValueError("仅允许清除指定的示例记录。")
        for table in ("human_verdicts", "business_sql", "agent_reviews", "agent_decisions"):
            db.execute(f"DELETE FROM {table} WHERE run_id=?", (identity,))
        db.execute("DELETE FROM run_retests WHERE run_id=? OR original_id=?", (identity, identity))
        db.execute("DELETE FROM runs WHERE id=?", (identity,))
    return {"removed": identity}


def export_context(history, run_id):
    run = get_history(history, run_id, with_source=True)
    review = agent_review.review_state(history, run)
    accepted = agent_review.approved(review)
    # Bind the confirmation to the final, human-approved text, including its evidence links.
    run["accepted_review"] = {"items": [
        {"metric": item["metric"], "evidence_ids": item["evidence_ids"],
         "review": {"decision": item["review"]["decision"], "final_assessment": accepted[item["metric"]]}}
        for item in review.get("items", []) if item["metric"] in accepted]}
    return run


def export_manifest(run, kind, selection=None):
    if kind not in ("xlsx", "markdown", "html"):
        raise ValueError("请选择导出格式。")
    excel = kind == "xlsx"
    rows = (excel_export.selected_rows(run, selection) if excel else
            [(k, r) for k, metric in run["metrics"].items() for r in metric.get("rows", [])])
    issues = run.get("issues", [])
    samples = []
    if kind == "html":
        issues = issue_preview(issues)["issues"]
        quality = run.get("quality", {})
        samples = [s for check in quality.get("checks", {}).values() for s in check.get("samples", [])]
        samples.extend(quality.get("examples", {}).values())
    elif kind == "markdown":
        issues = []
    ids = {item.get("field") for item in [*issues, *samples] if item.get("raw") not in (None, "")}
    if excel:
        frozen = audit.run_definitions(run)
        ids.update("session_id" if k == "conversion" or frozen[k].get("calculation", {}).get("source") == "sessions"
                   else "order_id" for k, row in rows
                   if row.get("drilldown", {}).get("items"))
    notes = []
    if kind != "markdown" and any(row.get(field, {}).get("note") for _, row in rows
                                  for field in ("judgment", "previous_judgment")):
        notes.append("人工判定")
    source = run.get("provenance") or run.get("baseline_info", {}).get("provenance", {})
    if source.get("note") not in (None, "", "未提供"):
        notes.append("基线")
    keys = [label for name, label in (("order_id", "订单号"), ("session_id", "会话号"), ("product_id", "商品编码"),
                                      ("refund_id", "退款单号"), ("客户", "客户编号"), ("user_id", "用户 ID")) if name in ids]
    scope = (f"筛选 {len(rows)} 组，行级问题不受筛选限制" if excel else "整份报告，不受筛选限制")
    sheets = [s for file in run.get("quality", {}).get("files", []) for s in file.get("sheets", [])]
    hidden = [s["name"] for s in sheets if s.get("visibility") in ("hidden", "veryHidden")]
    visibility = "已映射的隐藏表　" + ("、".join(hidden) or "未检出")
    if any(s.get("visibility") is None and not s["name"].lower().endswith((".csv", ".tsv")) for s in sheets):
        visibility += "（部分来源可见性未知）"
    lines = [scope, "包含文件名、工作表名、对账数据及可用的定位证据。不会附带未映射表或整张隐藏表。", visibility,
             "明细标识字段　" + ("、".join(keys) or "未检出订单号等标识值"),
             (f"行级问题　{len(issues)} 项，含可用原值" + (f"，另含 {len(samples)} 条质量样例" if samples else "")
              if kind != "markdown" else "行级问题仅汇总数量和位置，不单列原始问题值。"),
             "备注　" + ("、".join(notes) or "无判定或基线备注"),
             "含校验 SQL 全文与清洗脚本，包括明细列映射、状态原值、排除位置及去重规则。"
             + ("脚本按所选指标复算全部期间分组。" if excel else ""),
             "请留意口径文本、SQL 及已采纳的复核内容中可能存在的敏感信息。"]
    return {"lines": lines, "stamp": audit.fingerprint([kind, run, selection])}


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
        request = urlsplit(self.path)
        path = request.path
        try:
            if path in STATIC:
                body, kind = STATIC[path]
                self.send_content(body, kind)
            elif path == "/favicon.ico":
                self.send_content(b"", "image/x-icon", 204)
            elif path == "/api/config":
                providers = agent_adapters.describe()
                self.send_json({"model": model.configured(), "labels": LABELS, "local_agent": bool(providers),
                                "metrics": DISPLAY, "fields": audit.FIELDS, "examples": audit.REGISTRY.get("examples", {}),
                                "metric_fields": {name: {"distinct": audit.config.KEYS[name],
                                    "sum": [k for k, v in audit.SOURCES[role][1].items() if v != "TEXT"]}
                                    for name, role in audit.config.ROLES.items()},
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
                run = export_context(self.server.history_path, int(path.rsplit("/", 1)[-1]))
                self.require_export(run, "markdown")
                review = run.pop("accepted_review")
                self.send_content(report_md.render(run, review, f"http://127.0.0.1:{self.server.server_port}").encode("utf-8"), "text/markdown; charset=utf-8",
                                  filename=f"audit-{run['id']}.md")
            elif path.startswith("/api/history/") and path.rsplit("/", 1)[-1].isdigit():
                preview = parse_qs(request.query).get("view") == ["report"]
                self.send_json(get_history(self.server.history_path, int(path.rsplit("/", 1)[-1]), preview=preview))
            elif path.startswith("/api/agent/") and path.rsplit("/", 1)[-1].isdigit():
                run = get_history(self.server.history_path, int(path.rsplit("/", 1)[-1]), preview=True)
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
        try:
            with metric_drafts.reading(), operations.track(self.server, self.headers.get("X-Audit-Operation")):
                self.process_post()
        except ValueError as error:
            self.send_json({"error": str(error)}, 400)

    def load_input(self, payload):
        if not isinstance(payload.get("path"), str):
            raise ValueError("请先导入工作簿。")
        cache = vars(self.server).setdefault("workbook_cache", WorkbookCache())
        book = cache.load(payload["path"], payload.get("mapping"), with_digest=True)
        paths = datasets.source_paths(book["path"])
        uploads = getattr(self.server, "upload_dir", None)
        book["uploaded"] = bool(uploads and any(p.is_relative_to(uploads.name) for p in paths))
        if (datasets.requires_preview(paths) or payload.get("preview_digest")) and payload.get("preview_digest") != book["file_digest"]:
            raise ValueError("请先预览并确认文件、编码与分隔符。如文件已变化，请重新预览。")
        return book

    def definition_book(self, data):
        if not isinstance(data, dict):
            raise ValueError("请先导入工作簿，以便校验指标字段和分母。")
        book = self.load_input(data)
        definition_checks.supplement(book, data.get("document", ""), audit.DEFINITIONS)
        if data.get("version") != input_version(book):
            raise ValueError("文件或指标配置已变化，请重新导入。")
        return audit.select_period(book, data["months"]) if "months" in data else book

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
            limit = 1_000_000 if self.path in ("/api/export", "/api/export/preview") else 350_000 if self.path in {"/api/run", "/api/issues", "/api/baselines/preview", "/api/baselines/export"} else 100_000
            if not 0 < length <= limit:
                raise ValueError("请求长度有误。")
            payload = json.loads(self.rfile.read(length))
            if not isinstance(payload, dict):
                raise ValueError("请求内容格式有误。")
            history = self.server.history_path
            if self.path == "/api/export/preview":
                if type(payload.get("run_id")) is not int:
                    raise ValueError("请选择要导出的报告。")
                kind = payload.get("kind")
                run = export_context(history, payload["run_id"])
                info = export_manifest(run, kind, payload.get("selection"))
                self.send_json(info)
                return
            if self.path == "/api/demo":
                self.send_json(trial_run(history))
                return
            if self.path == "/api/demo/clear":
                self.send_json(clear_demo(history, payload.get("run_id")))
                return
            if self.path == "/api/progress":
                self.send_json(operations.status(self.server, payload))
                return
            if self.path == "/api/group-export":
                if payload.get("confirm") is not True:
                    raise ValueError("导出包含订单号等业务字段，请先确认。")
                if type(payload.get("run_id")) is not int or not all(isinstance(payload.get(k), str) for k in ("metric", "bucket")):
                    raise ValueError("请选择已完成的对账组。")
                run = get_history(history, payload["run_id"], with_source=True)
                ref = run.get("input_ref")
                if run.get("demo"):
                    self.send_json(contributions.export(getattr(self.server, "reports_dir", ROOT / "reports"),
                                                         demo_book(history), run, payload["metric"], payload["bucket"], payload.get("candidate", 0)))
                    return
                if not ref:
                    raise ValueError("旧记录未保存来源信息，请重新导入并运行。")
                cache = vars(self.server).setdefault("workbook_cache", WorkbookCache())
                book = cache.load(ref["path"], ref["layout"], with_digest=True)
                if ref["digest"] != book["file_digest"] or ref["layout"] != {k: book["layout"].get(k) for k in ref["layout"]}:
                    raise ValueError("源文件或映射已变化，请重新导入并运行。")
                try:
                    exported = contributions.export(getattr(self.server, "reports_dir", ROOT / "reports"),
                                                    book, run, payload["metric"], payload["bucket"], payload.get("candidate", 0))
                except (sqlite3.Error, ArithmeticError) as error:
                    raise ValueError("无法在只读限制内核对本组逐行贡献，未生成文件。") from error
                self.send_json(exported)
                return
            if self.path == "/api/history/cleanup":
                self.send_json(cleanup(history, payload.get("keep"), payload.get("confirm", False),
                                       preview=payload.get("preview") or ""))
                return
            if self.path == "/api/history/compare":
                with closing(get_db(history)) as db:
                    comparison = compare_runs(db, payload.get("run_ids"))
                self.send_json(comparison)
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
                    if run.get("demo"):
                        raise ValueError("示例运行不能冻结为业务基线。")
                    frozen = baselines.freeze(db, run, payload)
                self.send_json(frozen)
                return
            if self.path == "/api/metrics/approve":
                self.send_json(metric_drafts.approve(payload, publish_metric, self.definition_book))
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
                workbook = self.definition_book(payload)
                self.send_json(metric_drafts.preview(payload, workbook))
                return
            if self.path == "/api/metrics/draft":
                if "definition" in payload:
                    book = self.definition_book(payload.get("input"))
                    self.send_json(metric_drafts.definition_draft(payload, book))
                    return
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
            if self.path == "/api/baselines/mapping":
                self.send_json(baseline_mapping.configure(history, payload))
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
                differences = []
                plan, changed, previous_digest = datasets.match_plan(history, payload["path"], differences)
                if plan:
                    payload["mapping"] = plan
                    plan_status = "已按文件名和表头复用保存的映射。"
                    changed = [layout.LABELS[k] for k, item in plan.items() if item and item.get("shards")]
                    if changed:
                        plan_status += "已匹配多分片，请核对「" + "、".join(changed) + "」来源后确认并应用映射。"
                elif changed:
                    plan_status = "以下角色的表名或表头已变化，未套用旧映射。请核对并应用映射。" + "、".join(changed + differences)
            workbook = self.load_input(payload)
            if previous_digest and previous_digest != workbook["file_digest"]:
                raise ValueError("复用映射时文件已变化，请重新导入。")
            definition_checks.supplement(workbook, payload.get("document", ""), audit.DEFINITIONS)
            baseline_path = payload.get("baseline_path")
            kind = payload.get("baseline_type", "external" if baseline_path else "history")
            if kind == "recompute":
                kind = "cloud"
            enabled = (self.path == "/api/import" or (self.path == "/api/run" and kind != "cloud")) and payload.get("model") is True
            cloud = agent_adapters.cloud_settings(payload["cloud"]) if enabled and "cloud" in payload else None
            if enabled and not cloud and not model.configured():
                raise ValueError("请先配置模型，或取消使用模型。")
            if self.path == "/api/import":
                if "explore_run" in payload:
                    check_exploration(history, payload["explore_run"], workbook)
                operations.check()
                saved = saved_rules(history, workbook)
                draft_warning = ""
                rules = audit.proposals(workbook)
                if enabled and saved.keys() != audit.BUILTINS:
                    try:
                        rules = model.draft(workbook, cloud)
                    except ValueError:
                        draft_warning = "模型未能解析文档，已载入本地候选规则。请逐项核实。"
                operations.stage("完成导入", seal=True)
                if payload.get("save_mapping") is True and isinstance(payload.get("mapping"), dict):
                    datasets.save_plan(history, workbook)
                    plan_status = "已保存映射。换月后会核对文件名和表头。"
                confirmed = {**rules, **saved}
                suggested = audit.suggested_period(workbook, confirmed)
                quality = import_quality(history, suggested, True)
                quality["date_formats"] = [dict(record) for record in quality["date_formats"]]
                for record in quality.get("date_formats", []):
                    if not record["order"]:
                        affected = []
                        for key, rule in confirmed.items():
                            required = audit.required_fields(workbook, key, rule)
                            spec = audit.DEFINITIONS[key]
                            required[spec["report"]] = [spec["grain"]]
                            if record["field"] in required.get(record["role"], []):
                                affected.append(spec["label"])
                        record["affected"] = affected
                self.send_json({
                    "plan_status": plan_status, "mapping_changed": changed,
                    "preview_digest": payload.get("preview_digest"), "uploaded": workbook["uploaded"],
                    "quality": quality, "draft_warning": draft_warning, "metrics": DISPLAY,
                    "thresholds": {k: {field: str(n) for field, n in
                                   {**v["tolerance"], "materiality": v["materiality"]}.items()}
                                   for k, v in audit.metric_thresholds().items()},
                    "workbook_key": audit.fingerprint(workbook["path"].casefold()),
                    "source_hash": workbook["source_hash"], "reports_hash": audit.fingerprint(workbook["reports"]),
                    "document": payload.get("document", ""),
                    "schema": model.schema(),
                    "extracted": {key: definition_checks.extract(key, audit.evidence(workbook, key), spec["document"])
                                  for key, spec in audit.DEFINITIONS.items()},
                    **{key: suggested[key] for key in ("path", "name", "sheets", "months", "catalog", "layout", "sheet_names")},
                    "version": None if changed else input_version(workbook), "rules": confirmed, "saved": list(saved),
                    "readiness": audit.workbook_readiness(workbook),
                    "period": suggested["period"], "units": workbook["units"], "format_risks": workbook["format_risks"],
                    "metric_units": {k: audit.unit_info(workbook, k) for k in audit.METRICS},
                    "recognition": layout.describe(workbook["catalog"], audit.ROLE_FIELDS, workbook["layout"]),
                    "key_fields": sorted(audit.KEY_FIELDS),
                    "roles": [{"id": role, "label": layout.LABELS[role],
                               "fields": {field: layout.ALIASES.get(field, ()) for field in fields}}
                              for role, fields in audit.MAPPING_FIELDS.items()],
                    "prompt": audit.codex_prompt(suggested["months"]),
                    "evidence": {metric: audit.evidence(workbook, metric) for metric in LABELS},
                })
                return
            if payload.get("version") != input_version(workbook):
                raise ValueError("Excel 内容已变更或指标配置已更新，请重新读入并确认口径。")
            if not isinstance(payload.get("rules"), dict):
                raise ValueError("请提交已确认的口径。")
            mode = payload.get("mode")
            if self.path == "/api/baselines/export" or (self.path == "/api/baselines/preview" and kind == "cloud"):
                mode = "source"
                payload["mode"] = mode
                kind = "cloud"
            if mode != "excel" and not (mode == "source" and self.path != "/api/run"):
                raise ValueError("请选择一个当前报表。")
            audit.check_run_memory(workbook)
            original_hash = audit.fingerprint(workbook["reports"])
            workbook = audit.prepare_run(workbook, payload)
            active = audit.active_rules(workbook, payload["rules"])
            bounded = payload.get("standard", "exact") != "exact"
            session = vars(self.server).setdefault("baseline_session", baselines.Session())
            if self.path == "/api/issues":
                operations.stage("识别行级问题")
                issues = audit.row_issues(workbook, active, "source" if bounded else mode)
                groups, group_rows, row_ids = {}, {}, {}
                for issue in issues:
                    name = issue["condition"]
                    groups[name] = groups.get(name, 0) + 1
                    # A row can match multiple conditions. IDs are local to this preview.
                    row_id = row_ids.setdefault((issue["sheet"], issue["row"]), len(row_ids))
                    group_rows.setdefault(name, set()).add(row_id)
                visible = issue_preview(issues, row_ids)
                cached = False
                if payload.get("baseline_profile_id"):
                    keys = session.keys(workbook, payload["version"], payload["baseline_profile_id"], active)
                    cached = session.covers(history, keys)
                operations.stage("完成行级检查", seal=True)
                self.send_json({**visible, "total": len(issues), "groups": groups,
                                "group_rows": {k: len(rows) for k, rows in group_rows.items()},
                                "group_row_ids": {k: sorted(rows) for k, rows in group_rows.items()},
                                "baseline_cached": cached})
                return
            workbook["quality"] = import_quality(history, workbook, False)
            preview = self.path == "/api/baselines/preview"
            if not isinstance(kind, str) or kind not in baselines.TYPES:
                raise ValueError("请选择支持的基线来源。")
            if kind == "external" and (not isinstance(baseline_path, str) or not baseline_path.strip()):
                raise ValueError("请填写自选基线 Excel 的完整路径。")
            if kind == "business" and (mode != "excel" or not payload.get("report_sql")):
                raise ValueError("请选择 Excel 业务方报表并填写业务 SQL。")
            if bounded:
                prior = None
                if kind == "snapshot":
                    with closing(get_db(history)) as db:
                        prior = baselines.snapshot(db, payload.get("snapshot_id"))
                info = standards.prepare(workbook, payload, kind, prior)
                if preview:
                    self.send_json(info)
                    return
            exporting = self.path == "/api/baselines/export"
            baseline_query = None
            if kind == "cloud":
                profile_id, settings = baselines.settings(history, payload.get("baseline_profile_id"))
                keys = session.keys(workbook, payload["version"], profile_id, active)
                baseline_query = session.generator(history, settings, keys, payload.get("baseline_cache_only") is True)
            generator = model.sql_generator(workbook, cloud) if enabled else None
            top_n = payload.get("top_n", 20)
            outputs = {}
            result = audit.run_audit(workbook, payload["rules"], mode, generator, top_n=top_n,
                                     report_sql=None if exporting else payload.get("report_sql"), isolate=payload.get("isolate"),
                                     business_values=outputs if kind == "business" else None, preview=preview or exporting,
                                     baseline_query=baseline_query,
                                     allow_missing_report=kind == "external")
            result["reports_hash"] = original_hash
            result["comparison_key"] = audit.fingerprint([workbook["name"].casefold(), workbook["file_digest"]])
            result["mapping_hash"] = audit.fingerprint(workbook["layout"])
            result["session_id"] = None
            result["dataset"] = datasets.requires_preview(datasets.source_paths(workbook["path"]))
            snapshots = {k: m["cloud_baseline"] for k, m in result["metrics"].items() if "cloud_baseline" in m}
            if snapshots:
                reused = sum(m["reused"] for m in snapshots.values())
                usage = ("沿用检查结果，未调用 API" if reused == len(snapshots) else
                         f"新生成 {len(snapshots) - reused} 项，沿用 {reused} 项" if reused else "首次生成检查结果")
                differences = sum(len(m["findings"]) for m in snapshots.values())
                if differences:
                    usage += f" · 口径可复现性差异 {differences} 组"
                scopes = {k: m["isolation"] for k, m in snapshots.items()}
                scope = "，".join(f"{LABELS[k]}首次检查隔离 {v['count']} 行" for k, v in scopes.items())
                result["cloud_origin"] = {"model": settings[1], "digest": workbook["file_digest"],
                                          "usage": usage, "scope": scope, "isolation": scopes}
                result["engine"] = settings[1] + " · " + usage
            if exporting:
                with closing(get_db(history)) as db, db:
                    exported = baselines.export(db, getattr(self.server, "reports_dir", ROOT / "reports"), result)
                self.send_json(exported)
                return
            custom = reference = None
            if bounded:
                reference = info
            elif kind == "external":
                checksum = baselines.digest(baseline_path)
                baseline = audit.load_baseline(baseline_path, workbook, active,
                                               allow_different_period="baseline_type" in payload,
                                               mapping=payload.get("baseline_mapping"))
                if checksum != baselines.digest(baseline_path):
                    raise ValueError("基线文件在读取时发生变化，请重新选择。")
                source_manifest.add_baseline(result["quality"], baseline, checksum)
                baseline["quality"] = {**workbook["quality"], "files": result["quality"]["files"],
                                       "warnings": result["quality"]["warnings"]}
                with closing(get_db(history)) as db:
                    origin = baselines.file_origin(db, checksum)
                source_conditions = set(result["isolation"]["conditions"]) & {
                    token for i in result["issues"] if i["role"] in audit.SOURCES
                    for token in (i["condition"], i["condition"] + " · " + i["cell"])}
                custom = audit.run_audit(baseline, payload["rules"], "custom_base", reference=result,
                                         top_n=top_n, isolate=sorted(source_conditions), preview=preview)
                # Older exports have no record of a model call.
                if origin:
                    kind = "cloud" if origin.get("cloud_origin") else "recompute"
                custom["baseline_origin"] = baselines.EXPORTED_MODEL_SOURCE if kind == "cloud" else baselines.TYPES[kind]
                custom["legacy_file_selection"] = "baseline_type" not in payload
                custom["file_digest"] = checksum
                custom["provenance"] = baseline_mapping.provenance(payload, baseline, checksum)
                custom["report_months"] = origin["months"] if origin else baseline["baseline_months"]
                reference = {**custom, "months": baseline["baseline_months"]}
                if origin:
                    reference.update(months=origin["months"], metric_snapshot=origin["metric_snapshot"])
            elif kind == "snapshot":
                with closing(get_db(history)) as db:
                    reference = baselines.snapshot(db, payload.get("snapshot_id"))
                if reference.get("session_id") != result["session_id"]:
                    reference["id"] = None
            elif kind != "history":
                reference = baselines.computed_reference(result, kind, outputs)
            if preview:
                if not reference:
                    raise ValueError("自动历史按分组匹配，运行后查看。")
                summary = baselines.describe(result, reference, kind)
                if baseline_query:
                    summary["values"] = {k: m["cloud_baseline"]["values"] for k, m in result["metrics"].items()
                                         if m.get("cloud_baseline")}
                elif custom:
                    summary["values"] = {k: {r["bucket"]: r["reported"] for r in m.get("rows", [])}
                                         for k, m in custom["metrics"].items() if m.get("rows")}
                self.send_json(summary)
                return
            result["issues_total"] = len(result["issues"])
            operations.stage("生成报告，保存运行记录")
            result["input_ref"] = {"path": workbook["path"], "digest": workbook["file_digest"],
                                   "layout": {k: workbook["layout"].get(k) for k in audit.ROLE_FIELDS}}
            if custom:
                custom["input_ref"] = result["input_ref"]
            saved = save_run(history, result, custom=custom, report_sql=payload.get("report_sql"),
                             choice=(kind, reference) if reference else None)
            # History and exports need every issue. Limit only the HTTP response.
            self.send_json({**saved, **issue_preview(saved["issues"])})
        except MemoryError:
            self.send_json({"error": "本机可用内存不足，操作已停止。请关闭其他大型程序，按月份拆分明细和对应报表后重试。"}, 503)
        except (ValueError, TypeError, OSError, BadZipFile, InvalidFileException) as error:
            self.send_json({"error": str(error)}, 400)
        except sqlite3.Error as error:
            self.send_json({"error": f"保存运行记录失败：{error}"}, 500)
        except Exception:
            print(traceback.format_exc(), file=sys.stderr, end="")
            self.send_json({"error": "工作台内部错误，详见启动窗口日志。"}, 500)

    def require_export(self, run, kind, selection=None):
        stamp = self.headers.get("X-Audit-Confirmed")
        if not stamp or stamp != export_manifest(run, kind, selection)["stamp"]:
            raise ValueError("请先查看敏感内容清单并确认导出。报告或筛选变化后需要重新确认。")
        run["replay"] = reproduction.script(run, {k for k, _ in selection} if kind == "xlsx" else None)
        run.pop("input_ref", None)

    def report_action(self, payload):
        if not isinstance(payload, dict) or type(payload.get("run_id")) is not int:
            raise ValueError("缺少运行编号。")
        history = self.server.history_path
        if self.path == "/api/export":
            run = export_context(history, payload["run_id"])
            kind = payload.get("kind", "xlsx")
            if kind not in ("xlsx", "html"):
                raise ValueError("请选择导出格式。")
            self.require_export(run, kind, payload.get("selection"))
            review = run.pop("accepted_review")
            if kind == "html":
                run["issues_total"] = len(run.get("issues", []))
                run.update(issue_preview(run.get("issues", [])))
                self.send_json({"report": run, "review": review})
                return
            content = excel_export.build_export(run, payload.get("selection"), review)
            self.send_content(content, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                              filename=f"audit-filtered-{run['id']}.xlsx")
            return
        run = get_history(history, payload["run_id"], preview=True)
        if self.path == "/api/verdict":
            self.send_json(save_verdict(history, run, payload))
        elif self.path == "/api/agent/run":
            provider = payload.get("provider", "cloud")
            cloud = payload.get("cloud")
            if provider == "cloud" and cloud is None:
                active = next((p for p in cloud_profiles.profiles(self.server.history_path) if p["active"]), None)
                if not active:
                    raise ValueError("请先启用全局模型，或在高级选项中选择本次诊断工具。")
                cloud = cloud_profiles.resolve(self.server.history_path, active)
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
    try:
        load_calamine()
    except ImportError as error:
        logging.warning("%s .xls 和 .xlsb 暂不可用，现代 Excel 文件改用 openpyxl，CSV 和 TSV 不受影响。", error)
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
                legacy = DashboardServer(("127.0.0.1", 8765), Dashboard, shared=server)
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
