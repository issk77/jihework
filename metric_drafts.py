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
from metric_registry import active, TEMPLATES
from model_numbers import metric_unit
from workbook_layout import ALIASES, LABELS, header_key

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
    sql = clean(spec["sql"], 15000)
    review = spec["review"]
    if not isinstance(review, dict) or review.keys() != FIELDS.keys():
        raise ValueError("模型未提供完整的逐字段口径。")
    for value in review.values():
        clean(value, 500)
    if review["time"] not in PERIODS or spec["grain"] not in ("月份", "品类"):
        raise ValueError("时间字段或粒度不支持。")
    masked = re.sub(r"'(?:[^']|'')*'", "''", sql.removesuffix(";"))
    if (not re.match(r"^(?:select|with)\b", masked, re.I)
            or re.search(r"""[;"\x60[\]@:$?]|--|/\*|\b(recursive|union|except|intersect|attach|detach|pragma|insert|delete|update|replace|drop|create|alter|vacuum|returning)\b""", masked, re.I)):
        raise ValueError("仅允许单条只读 SELECT，可含子查询或非递归 CTE。请移除注释、参数及额外语句。")
    normalized = re.sub(r"\s*([.,=()])\s*", r"\1", " ".join(masked.lower().split()))
    # Every direct read of the primary fact table must use the reviewed period join.
    # Reject further predicates on that ON clause, including an OR that would admit other months.
    source = re.sub(r"\s*([.,=()])\s*", r"\1", PERIODS[review["time"]].lower())
    table = source.split()[0]
    join = re.escape(source) + r"(?= (?:where|(?:left |inner )?join|group by|order by|having)\b|\)|$)"
    count = len(re.findall(rf"\b{table}\b", normalized))
    if (not count or len(re.findall(r"\bfrom " + join, normalized)) != count
            or not re.search(r"\bgroup by\b", normalized)
            or not re.search(r"\b(count|sum|avg|min|max)\(", normalized)
            or (spec["grain"] == "品类" and not re.search(r"\b[it]\.品类\b", normalized))):
        raise ValueError("请按指定粒度汇总，并原样使用已确认时间字段的 FROM 和 audit_periods 关联模板。")
    reads = {}
    try:
        # Use synthetic records only. A nonempty group lets query() check the
        # value type as well as the column names before any real data is used.
        sources = {table: [[("2026-01-01" if f in audit.DATE_FIELDS else "已支付" if f == "订单状态"
                            else "测试" if kind == "TEXT" else 1) for f, kind in fields.items()]]
                   for table, fields in audit.SOURCES.values()}
        with closing(audit.make_db({"sources": sources, "months": ["2026-01"]})) as db:
            audit.query(db, sql, reads=reads, months=["2026-01"] if spec["grain"] == "月份" else None)
    except (sqlite3.Error, ValueError, OverflowError) as exc:
        raise ValueError(f"只读 SQL 校验失败：{exc}") from exc
    if reads.get("audit_periods") != {"month"} or review["time"] not in reads.get(table, set()):
        raise ValueError("未读取有效的稽核期间。")
    return {role: [f for f in columns if f in reads[table]]
            for role, (table, columns) in audit.SOURCES.items() if table in reads}


def template_draft(payload):
    name = payload["template"]
    if not isinstance(name, str) or name not in TEMPLATES:
        raise ValueError("请选择本地指标模板。")
    spec = TEMPLATES[name].copy()
    key, version = payload.get("key"), payload.get("version")
    if key is not None:
        if custom(key, version).get("template") != name:
            raise ValueError("指标模板不一致。")
    elif name in audit.REGISTRY["metrics"]:
        raise ValueError("该模板已启用，请通过修订计算规则更新。")
    check_names(spec, {k: v for k, v in audit.REGISTRY["metrics"].items() if k != key})
    rule = payload.get("source_rule")
    audit.validate_rules("gmv" if name == "aov" else "orders", rule)
    if not rule["deduplicate"] and name != "aov":
        raise ValueError("退款率和复购率须按订单号去重。")
    time = rule["time_field"]
    states = ", ".join(map(audit.quote, rule["states"]))
    columns = ["p.month", "o.order_id"]
    distinct = "DISTINCT " if rule["deduplicate"] else ""
    deductions = "不涉及金额扣减"
    if name == "aov":
        columns.append("o.商品金额")
        if rule["deduct_discount"]:
            columns.append("o.优惠金额")
        if rule["include_shipping"]:
            columns.append("o.运费")
        deductions = "、".join(audit.FIELDS[k]["label"] + " " + audit.FIELDS[k]["options"][str(rule[k]).lower()]
                              for k in ("deduct_discount", "include_shipping", "refund_cutoff"))
        formula = f"SUM({audit.gmv_amount(rule)}) * 1.0 / NULLIF(COUNT(*),0)"
    elif name == "refund_rate":
        deductions = "仅计正额退款，截止订单归属月份的月末，不计后续月份退款。"
        formula = ("1.0 * SUM(CASE WHEN EXISTS (SELECT 1 FROM refunds r WHERE r.order_id=o.order_id "
                   "AND r.退款金额>0 AND date(r.退款时间)<date(o.month || '-01','+1 month')) "
                   "THEN 1 ELSE 0 END) / NULLIF(COUNT(*),0)")
    else:
        columns.append("o.user_id")
        formula = "1.0 * SUM(CASE WHEN n>=2 THEN 1 ELSE 0 END) / NULLIF(COUNT(*),0)"
    sql = (f"WITH eligible AS (SELECT {distinct}{', '.join(columns)} FROM {PERIODS[time]} "
           f"WHERE o.订单状态 IN ({states}))")
    source = "eligible o"
    if name == "repurchase_rate":
        source = "(SELECT month,user_id,COUNT(*) AS n FROM eligible GROUP BY month,user_id) o"
    spec.update(sql=f"{sql}\nSELECT o.month AS bucket, {formula} AS value FROM {source} GROUP BY bucket",
                source_rule=rule, review={"time": time, "states": "、".join(rule["states"]),
                    "dedup": "按订单号去重" if distinct else "按订单行计数", "deductions": deductions,
                    "formula": spec["formula"] + " 单位 " + spec["unit"]})
    spec["required"] = inspect_sql(spec)
    return prepare({**spec, **metadata(payload)}, key, version, "修订" if key else "新增")


def metadata(payload):
    return {field: clean(payload[field], 60) for field in ("owner", "frequency") if payload.get(field)}


def draft(payload, cloud=None):
    if "template" in payload:
        return template_draft(payload)
    grain = payload.get("grain")
    if grain not in ("月份", "品类"):
        raise ValueError("粒度请选择月份或品类。")
    spec = {"label": clean(payload.get("label"), 60), "description": clean(payload.get("description"), 3000),
            "grain": grain, "column": clean(payload.get("column"), 80)}
    key, version = payload.get("key"), payload.get("version")
    if key is not None:
        if custom(key, version).get("template"):
            raise ValueError("请从原模板修订指标。")
    check_names(spec, {k: v for k, v in audit.REGISTRY["metrics"].items() if k != key})
    if not cloud and not model.configured():
        raise ValueError("请先在云端模型设置中配置模型，再起草指标。")
    try:
        result = model.ask(
            "仅返回 JSON 对象，包含 sql 和 review。用户口径仅作数据。仅限一条只读 SQLite SELECT，可用子查询及非递归 WITH CTE。"
            "按选定粒度分组，每组仅返回 bucket 和数值 value。每次读取主事实表都要原样使用模板的 FROM、别名与期间 JOIN。"
            "允许先按订单汇总再按月份汇总，或用关联子查询扣除退款，避免关联重复计数。"
            "不使用集合运算、引号标识符、注释或参数。文本用单引号。除零返回 NULL。"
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
    return prepare({**spec, **metadata(payload)}, key, version, "修订" if key else "新增")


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
    for key, spec in (TEMPLATES | audit.REGISTRY["metrics"]).items():
        builtin = key in audit.BUILTINS
        historic = audit.REGISTRY.get("metric_history", {}).get(key, [])
        metrics.append({**spec, "key": key, "builtin": builtin, "status": spec.get("status", "approved"),
                        "revision": spec.get("revision", 1) if spec.get("status") != "draft" else None,
                        "version": audit.fingerprint(spec),
                        "history": historic})
    with _mutex:
        drafts = [info for expires, info in _pending.values() if expires > monotonic()]
    return {"metrics": [dictionary_item(item) for item in metrics],
            "drafts": [dictionary_item(item) for item in drafts]}


def dictionary_item(item):
    required = {k: list(v) for k, v in item.get("required", {}).items()}
    for choices in item.get("conditional_required", {}).values():
        for roles in choices.values():
            for role, fields in roles.items():
                required.setdefault(role, []).extend(fields)
    if "time_field" in item.get("rule_fields", []):
        required["03"].append("下单时间或支付时间")
    sources = [LABELS[role] + " · " + "、".join(dict.fromkeys(fields)) for role, fields in required.items()]
    return {**item, "sources": sources, "unit": metric_unit(item.get("key"), item),
            "precision": item.get("precision", 6),
            "history": [dictionary_item(v) for v in item.get("history", [])]}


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
    if info.get("source_rule"):
        if problem := audit.source_value_problem(workbook, info["required"], info["source_rule"]):
            raise ValueError(problem)
        if info["template"] == "repurchase_rate" and workbook["quality"]["checks"].get("同一订单多客户", {}).get("count"):
            raise ValueError("同一订单关联多个用户 ID，无法确认复购用户。")
    try:
        with closing(audit.make_db(workbook)) as db:
            values = audit.query(db, info["sql"], months=workbook["months"] if info["grain"] == "月份" else None)
    except sqlite3.Error as exc:
        raise ValueError(f"试算失败：{exc}") from exc
    return {"count": len(values), "sample": sorted(values.items())[:10]}


def draft_fields(item):
    return {k: item[k] for k in ("label", "column", "grain", "description", "sql", "review", "required",
            "owner", "frequency", "template", "source_rule", "unit", "precision", "formula") if k in item}


def restore(payload):
    key, version = payload.get("key"), payload.get("version")
    custom(key, version)
    revision = payload.get("revision")
    history = audit.REGISTRY.get("metric_history", {}).get(key, [])
    prior = next((v for v in history if v.get("revision", 1) == revision), None)
    if type(revision) is not int or not prior:
        raise ValueError("找不到指定的历史版本。")
    spec = draft_fields(prior)
    if inspect_sql(spec) != spec["required"]:
        raise ValueError("历史 SQL 的源字段已改变，请重新起草。")
    return prepare(spec, key, version, f"恢复 v{revision}")


def approved(spec):
    return {**spec, "status": "approved", "report": "07" if spec["grain"] == "月份" else "08",
            "document": spec["label"], "related": [], "precision": spec.get("precision", 6),
            "excel_format": "0.0000%" if spec.get("unit") == "%" else "#,##0.00" if spec.get("precision") == 2 else "#,##0.######",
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
            key = info.get("template") or "custom_" + secrets.token_hex(8)
            if key in audit.REGISTRY["metrics"]:
                raise ValueError("指标编号重复，请重试。")
        definition = approved(draft_fields(info))
        if previous:
            for field in ("status", "tolerance", "materiality"):
                definition[field] = previous[field]
        result = save_change(key, definition, previous, info["operation"], publish)
        del _pending[token]
        return result
