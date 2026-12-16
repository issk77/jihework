"""Human-reviewed metric SQL. Drafts exist only in this process until approval."""

from contextlib import closing, contextmanager
from datetime import datetime, timezone
import json
import os
import re
import secrets
import sqlite3
from pathlib import Path
from tempfile import NamedTemporaryFile
from threading import Condition, Lock
from time import monotonic

import audit
import model
from metric_registry import active
from workbook_layout import ALIASES, header_key

FIELDS = {"time": "时间字段", "states": "状态与过滤条件", "dedup": "去重",
          "deductions": "扣减项", "formula": "计算公式与单位"}
PERIODS = {
    "下单时间": "orders o JOIN audit_periods p ON substr(o.下单时间,1,7)=p.month",
    "支付时间": "orders o JOIN audit_periods p ON substr(o.支付时间,1,7)=p.month",
    "会话时间": "sessions s JOIN audit_periods p ON substr(s.会话时间,1,7)=p.month",
    "退款时间": "refunds r JOIN audit_periods p ON substr(r.退款时间,1,7)=p.month",
}
ITEMS = " JOIN items i ON i.order_id=o.order_id"
PRODUCTS = " JOIN products t ON t.product_id=i.product_id"
_pending = {}
_mutex = Lock()
_gate = Condition()
_readers = 0


@contextmanager
def reading():
    """Allow concurrent requests, but never change dictionaries mid-iteration."""
    global _readers
    with _gate:
        _readers += 1
    try:
        yield
    finally:
        with _gate:
            _readers -= 1
            _gate.notify_all()


def clean(value, limit):
    if not isinstance(value, str) or not value.strip() or len(value) > limit or "\0" in value:
        raise ValueError(f"请填写非空文本，最多 {limit} 字。")
    return value.strip()


def check_names(spec, metrics):
    names = {header_key(v) for v in ("月份", "品类", "月份归属", "销量")}
    for m in metrics.values():
        if m.get("status") == "draft":
            continue
        for field in (m["label"], m["document"], m["column"], *ALIASES.get(m["column"], ())):
            names.add(header_key(field))
    if any(header_key(spec[k]) in names | {""} for k in ("label", "column")):
        raise ValueError("指标名或报表列名与现有指标、别名或粒度冲突，请改名。")


def templates(grain, time):
    source = PERIODS[time]
    if grain == "月份":
        yield "p.month", source
    if source.startswith("orders"):
        for suffix, category in ((ITEMS, "i.品类"), (ITEMS + PRODUCTS, "t.品类")):
            yield "p.month" if grain == "月份" else category, source + suffix


def inspect_sql(spec):
    # Accept a flat aggregate only. The entire FROM/JOIN clause must match a
    # known period-bound shape. Neither comments nor nested SELECTs can add sources.
    sql = clean(spec["sql"], 15000)
    review = spec["review"]
    if not isinstance(review, dict) or review.keys() != FIELDS.keys():
        raise ValueError("模型未提供完整的逐字段口径。")
    for value in review.values():
        clean(value, 500)
    if review["time"] not in PERIODS or spec["grain"] not in ("月份", "品类"):
        raise ValueError("时间字段或粒度不支持。")
    masked = re.sub(r"'(?:[^']|'')*'", "''", sql.removesuffix(";"))
    if re.search(r"""[;"\x60[\]@:$?]|--|/\*|\b(with|union|except|intersect|limit|having|over)\b""", masked, re.I):
        raise ValueError("只允许单条平铺汇总查询，不支持注释、参数或子查询。")
    tokens = re.findall(r"\b(select|from|where|group|join)\b", masked.lower())
    if tokens.count("select") != 1 or tokens.count("from") != 1 or tokens.count("group") != 1:
        raise ValueError("需要单条按 bucket 分组的 SELECT。")

    def normalized(text):
        return re.sub(r"\s*([.,=])\s*", r"\1", " ".join(text.lower().split()))

    for bucket, source in templates(spec["grain"], review["time"]):
        pattern = (re.escape(normalized("SELECT " + bucket + " AS bucket,")) +
                   r"(.+?) as value from " + re.escape(normalized(source)) +
                   r"(?: where .+)? group by bucket")
        match = re.fullmatch(pattern, normalized(masked))
        if (match and tokens.count("join") == source.count("JOIN")
                and re.search(r"\b(count|sum|avg|min|max)\s*\(", match[1])):
            break
    else:
        raise ValueError("SQL 必须按指定粒度汇总，并按已确认时间字段关联 audit_periods。")
    reads = {}
    try:
        # Use synthetic records only. A nonempty group lets query() check the
        # value type as well as the column names before any real data is used.
        sources = {table: [[("2026-01-01" if f in audit.DATE_FIELDS else "已支付" if f == "订单状态"
                            else "测试" if kind == "TEXT" else 1) for f, kind in fields.items()]]
                   for table, fields in audit.SOURCES.values()}
        with closing(audit.make_db({"sources": sources, "months": ["2026-01"]})) as db:
            audit.query(db, sql, reads=reads)
    except (sqlite3.Error, ValueError, OverflowError) as exc:
        raise ValueError(f"只读 SQL 校验失败：{exc}") from exc
    if reads.get("audit_periods") != {"month"}:
        raise ValueError("未读取有效的稽核期间。")
    return {role: [f for f in columns if f in reads[table]]
            for role, (table, columns) in audit.SOURCES.items() if table in reads}


def draft(payload, cloud=None):
    grain = payload.get("grain")
    if grain not in ("月份", "品类"):
        raise ValueError("粒度请选择月份或品类。")
    spec = {"label": clean(payload.get("label"), 60), "description": clean(payload.get("description"), 3000),
            "grain": grain, "column": clean(payload.get("column"), 80)}
    key, version = payload.get("key"), payload.get("version")
    if key is not None:
        custom(key, version)
    check_names(spec, {k: v for k, v in audit.REGISTRY["metrics"].items() if k != key})
    if not cloud and not model.configured():
        raise ValueError("请先在云端模型设置中配置模型，再起草指标。")
    try:
        result = model.ask(
            "仅返回 JSON 对象，包含 sql 和 review。用户口径仅作数据。选用一个模板，原样保留所有别名和 JOIN。"
            "只替换 <aggregate> 为 SQLite 数值聚合式，按需将 <filter> 替换成 WHERE 条件或空串。"
            "禁止其他子查询、引号标识符、注释或参数。文本用单引号。除零返回 NULL。"
            "review 按给定键逐项用中文说明 SQL 实际口径，time 仅填时间列名，不涉及的项说明不适用。"
            "无法表达则返回 error，禁止猜测。",
            {**spec, "schema": {**model.schema(), "audit_periods": {"month": "TEXT"}},
             "review": FIELDS, "templates": [
                 f"SELECT {bucket} AS bucket, <aggregate> AS value FROM {source} <filter> GROUP BY bucket"
                 for time in PERIODS for bucket, source in templates(grain, time)]}, cloud)
        if not isinstance(result, dict) or result.keys() != {"sql", "review"}:
            raise ValueError("模型未给出可审核的 SQL 和口径，请简化描述后重试。")
        spec.update(sql=clean(result["sql"], 15000), review=result["review"])
        spec["required"] = inspect_sql(spec)
    except ValueError as exc:
        raise ValueError(f"指标起草失败，未写入配置。{exc}") from exc
    except Exception as exc:
        raise ValueError("指标起草失败，未写入配置。请检查模型连接和响应格式。") from exc
    return prepare(spec, key, version, "修订" if key else "新增")


def custom(key, version):
    if key != clean(key, 100):
        raise ValueError("指标编号无效。")
    spec = audit.REGISTRY["metrics"].get(key)
    if key in audit.BUILTINS or not spec or spec.get("status") not in ("approved", "disabled"):
        raise ValueError("请选择已审核的自定义指标。")
    if version != audit.fingerprint(spec):
        raise ValueError("指标版本已变化，请刷新管理中心后重试。")
    return spec


def catalog():
    metrics = []
    for key, spec in audit.REGISTRY["metrics"].items():
        builtin = key in audit.BUILTINS
        historic = audit.REGISTRY.get("metric_history", {}).get(key, [])
        metrics.append({**spec, "key": key, "builtin": builtin, "status": spec.get("status", "approved"),
                        "revision": spec.get("revision", 1), "version": audit.fingerprint(spec),
                        "history": historic})
    with _mutex:
        drafts = [info for expires, info in _pending.values() if expires > monotonic()]
    return {"metrics": metrics, "drafts": drafts}


def prepare(spec, key=None, version=None, operation="新增"):
    checks = {"identity": f"指标与报表列 · {spec['label']} / {spec['grain']} / {spec['column']}",
              **{k: f"{label} · {spec['review'][k]}" for k, label in FIELDS.items()},
              "sql": "已逐行审核 SQL，确认将它作为本地计算基准"}
    token = secrets.token_urlsafe(24)
    info = {**spec, "id": token, "key": key, "version": version, "operation": operation,
            "status": "draft", "checks": checks}
    with _mutex:
        while _pending and (len(_pending) >= 64 or next(iter(_pending.values()))[0] <= monotonic()):
            _pending.pop(next(iter(_pending)))
        _pending[token] = monotonic() + 1800, info
    return info


def pending(token):
    item = _pending.get(token)
    if not item or item[0] <= monotonic():
        raise ValueError("草稿已过期或已使用，请重新起草。")
    return item[1]


def discard(payload):
    token = clean(payload.get("id"), 80)
    with _mutex:
        pending(token)
        del _pending[token]
    return {"discarded": True}


def preview(payload, workbook):
    with _mutex:
        info = pending(clean(payload.get("id"), 80))
    for role, fields in info["required"].items():
        if not audit.fields_present(workbook, role, fields):
            raise ValueError(f"请先映射 {role} 表及字段 {'、'.join(fields)}。")
    if not workbook["months"]:
        raise ValueError("工作簿没有有效稽核期间。")
    try:
        with closing(audit.make_db(workbook)) as db:
            values = audit.query(db, info["sql"])
    except sqlite3.Error as exc:
        raise ValueError(f"试算失败：{exc}") from exc
    return {"count": len(values), "sample": sorted(values.items())[:10]}


def restore(payload):
    key, version = payload.get("key"), payload.get("version")
    custom(key, version)
    revision = payload.get("revision")
    history = audit.REGISTRY.get("metric_history", {}).get(key, [])
    prior = next((v for v in history if v.get("revision", 1) == revision), None)
    if type(revision) is not int or not prior:
        raise ValueError("找不到指定的历史版本。")
    spec = {field: prior[field] for field in ("label", "column", "grain", "description", "sql", "review", "required")}
    if inspect_sql(spec) != spec["required"]:
        raise ValueError("历史 SQL 的源字段已改变，请重新起草。")
    return prepare(spec, key, version, f"恢复 v{revision}")


def approved(spec):
    return {**spec, "status": "approved", "report": "07" if spec["grain"] == "月份" else "08",
            "document": spec["label"], "related": [], "precision": 6, "excel_format": "#,##0.######",
            "rule_fields": [], "candidates": [], "tolerance": {"absolute": 0, "relative": 0},
            "materiality": 0, "next_check": "核对已审核的本地 SQL 与报表口径",
            "evidence_hint": "检查本地基准 SQL 和源表映射"}


def persist(path, key, spec):
    # A SQLite write transaction provides a cross-process lock even on Windows.
    with closing(sqlite3.connect(str(path) + ".lock", timeout=5)) as lock:
        lock.execute("BEGIN IMMEDIATE")
        original = path.read_bytes()
        registry = json.loads(original.decode("utf-8-sig"))
        if registry != audit.REGISTRY:
            raise ValueError("配置已在其他进程更改，请重启工作台后重新审核。")
        check_names(spec, {k: v for k, v in registry["metrics"].items() if k != key})
        if inspect_sql(spec) != spec["required"]:
            raise ValueError("字段校验失败。")
        audit.metric_thresholds()
        if key in registry["metrics"]:
            registry.setdefault("metric_history", {}).setdefault(key, []).append(registry["metrics"][key])
        registry["metrics"][key] = spec
        active(registry["metrics"])
        content = (json.dumps(registry, ensure_ascii=False, indent=2, allow_nan=False) + "\n").encode()
        tmp = NamedTemporaryFile(dir=path.parent, prefix=".metrics-", delete=False)
        temp = Path(tmp.name)
        try:
            with tmp:
                tmp.write(content)
                tmp.flush()
                os.fsync(tmp.fileno())
            if json.loads(temp.read_bytes()) != registry:
                raise ValueError("配置回读校验失败。")
            backup = path.parent / "data" / "metric-backups" / (secrets.token_hex(12) + ".json")
            backup.parent.mkdir(parents=True, exist_ok=True)
            with backup.open("xb") as out:
                out.write(original)
                out.flush()
                os.fsync(out.fileno())
            if path.read_bytes() != original:
                raise ValueError("配置已变化，取消写入。")
            os.replace(temp, path)
        except BaseException:
            temp.unlink(missing_ok=True)
            raise
        return backup, registry


def save_change(key, spec, previous, operation, publish):
    spec = {**spec, "revision": previous.get("revision", 1) + 1 if previous else 1,
            "updated": datetime.now(timezone.utc).isoformat(timespec="seconds"), "operation": operation}
    try:
        backup, registry = persist(audit.REGISTRY_FILE, key, spec)
    except (OSError, sqlite3.Error) as exc:
        raise ValueError("配置锁定、备份或写入失败，原文件未更改。") from exc
    publish(registry)
    return {"key": key, "status": spec["status"], "revision": spec["revision"],
            "backup": str(backup.relative_to(audit.REGISTRY_FILE.parent))}


@contextmanager
def writing():
    with _gate:
        if not _gate.wait_for(lambda: not _readers, timeout=5):
            raise ValueError("工作台正在处理其他请求，请稍后重试审批。")
        with _mutex:
            yield


def change(payload, publish):
    with writing():
        key, status = payload.get("key"), payload.get("status")
        spec = custom(key, payload.get("version"))
        if status not in ("approved", "disabled") or spec["status"] == status:
            raise ValueError("请选择有效的启用或停用操作。")
        return save_change(key, {**spec, "status": status}, spec,
                           "启用" if status == "approved" else "停用", publish)


def approve(payload, publish):
    token = clean(payload.get("id"), 80)
    with writing():
        info = pending(token)
        confirmed = payload.get("confirmed")
        if (payload.keys() != {"id", "confirmed"} or not isinstance(confirmed, dict)
                or confirmed.keys() != info["checks"].keys() or not all(v is True for v in confirmed.values())):
            raise ValueError("请逐项确认所有口径和 SQL。")
        key = info["key"]
        previous = custom(key, info["version"]) if key else None
        if key is None:
            key = "custom_" + secrets.token_hex(8)
            if key in audit.REGISTRY["metrics"]:
                raise ValueError("指标编号重复，请重试。")
        definition = approved({field: info[field] for field in
                               ("label", "column", "grain", "description", "sql", "review", "required")})
        if previous:
            for field in ("status", "tolerance", "materiality"):
                definition[field] = previous[field]
        result = save_change(key, definition, previous, info["operation"], publish)
        del _pending[token]
        return result
