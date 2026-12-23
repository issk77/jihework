"""Map external report columns independently of the current source workbook."""
from contextlib import closing
import json

import audit
import baselines
import datasets
import history_store
import standards
import workbook_layout as layout


def fields(standard):
    if standard not in ("exact", "interval", "minimum", "maximum"):
        raise ValueError("请选择有效的基线类型。")
    return {role: [*columns, *([c+"上限" for c in columns[1:]] if standard == "interval" else [])]
            for role, columns in audit.REPORTS.items()}


def resolve(book, catalog, mapping, standard):
    if not isinstance(mapping, dict) or not mapping or any(
            x is not None and (not isinstance(x, dict) or x.get("shards")) for x in mapping.values()):
        raise ValueError("请核对基线文件的工作表与列映射。")
    chosen = layout.resolve(catalog, fields(standard), {**dict.fromkeys(audit.REPORTS), **mapping},
                            lambda name, row: layout.peek_header(book, name, row))
    if not chosen:
        raise ValueError("请选择至少一张基线报表。")
    for role, item in chosen.items():
        grain, *values = audit.REPORTS[role]
        selected = item["fields"]
        if grain not in selected or not any(c in selected for c in values):
            raise ValueError(f"基线{layout.LABELS[role]}需要映射{grain}和至少一个指标。")
        if standard == "interval" and any((c in selected) != (c+"上限" in selected) for c in values):
            raise ValueError("区间基线每个指标需同时选择上下限。")
    return chosen


def configure(history, payload):
    path = audit.excel_path(payload["path"])
    standard = payload.get("standard", "exact")
    columns = fields(standard)
    checksum = baselines.digest(str(path))
    key = "baseline-layout:" + audit.fingerprint([datasets.pattern(path.name), standard])
    save = payload.get("save") is True
    if save and payload.get("digest") != checksum:
        raise ValueError("文件已变化，请重新读取基线表头。")
    with closing(history_store.connect(history)) as db, db, audit.open_workbook(path) as book:
        catalog = layout.available_sheets(book)
        def signature(items):
            return audit.fingerprint({role: layout.peek_header(book, item["sheet"], item["header"])
                                      for role, item in items.items()})

        if save:
            items = resolve(book, catalog, payload.get("mapping"), standard)
            saved = {"mapping": items, "signature": signature(items)}
            message = "基线映射已保存。"
        else:
            items = layout.infer(standards.catalog(catalog, standard) if standard != "exact" else catalog, audit.REPORTS)
            if standard == "interval":
                for role, item in items.items():
                    head = layout.peek_header(book, item["sheet"], item["header"])
                    for col in set(item["fields"]).intersection(audit.REPORTS[role][1:]):
                        try:
                            standards.add_upper_columns(item, head, [col])
                        except ValueError:
                            continue
            message = "请核对基线表头及列映射。"
            row = db.execute("SELECT value FROM dashboard_settings WHERE name=?", (key,)).fetchone()
            if row:
                saved = json.loads(row[0])
                try:
                    previous = resolve(book, catalog, saved["mapping"], standard)
                    if signature(previous) != saved["signature"]:
                        raise ValueError
                except ValueError:
                    message = "表头或指标已变化，未复用旧映射，请重新核对。"
                else:
                    items, message = previous, "已复用同名模式和相同表头的基线映射，请核对。"
        if baselines.digest(str(path)) != checksum:
            raise ValueError("读取期间基线文件已变化，请重新读取。")
        if save:
            db.execute("INSERT OR REPLACE INTO dashboard_settings(name,value) VALUES (?,?)", (key, audit.encode(saved)))
        return {"catalog": catalog, "mapping": items, "fields": columns, "message": message, "digest": checksum}


def provenance(payload, book, checksum):
    if payload.get("baseline_digest") and payload["baseline_digest"] != checksum:
        raise ValueError("映射后基线文件已变化，请重新读取基线表头。")
    meta = payload.get("baseline_meta", {})
    if not isinstance(meta, dict):
        raise ValueError("基线来源信息格式无效。")
    details = {"digest": checksum, "mapping": book["baseline_mapping"]}
    for key, limit in (("provider", 100), ("version", 100), ("note", 500)):
        value = meta.get(key, "")
        if not isinstance(value, str) or len(value) > limit:
            raise ValueError(f"基线来源字段格式有误或超过 {limit} 字。")
        details[key] = value.strip() or "未提供"
    return details
