"""Render stored queries and an offline replay script without opening the input or running SQL."""
from pprint import pformat

import audit


def queries(run):
    items = []
    for key, spec in audit.run_definitions(run).items():
        result = run["metrics"][key]
        def add(title, sql):
            items.append({"key": key, "label": spec["label"], "title": title,
                          "sql": sql, "fingerprint": audit.fingerprint(sql) if sql else ""})

        if result.get("compiled_sql"):
            add("本地规则 SQL（编译原文）", result["compiled_sql"])
        sql = result.get("sql") or spec.get("approved_sql")
        if not sql:
            add("未保存校验 SQL，无法复现", "")
            continue
        title = "已审批 SQL" if key not in audit.BUILTINS else "本次校验 SQL"
        if "rows" not in result:
            title += "（未完成重算）"
        add(title, sql)
    return items


def script(run, selected=None):
    """Only for confirmed exports. Never include local paths, raw rows or business SQL."""
    ref = run.get("input_ref") or {}
    demo = run.get("demo")
    if not demo and not (ref.get("layout") and ref.get("digest") and run.get("source_hash")):
        return {"reason": "历史记录缺少源文件指纹或字段映射，无法生成清洗脚本。"}
    conditions = run.get("isolation", {}).get("conditions", [])
    chosen = set(conditions)
    # Use frozen locations, even when a custom metric has since been retired.
    excluded = [{k: i[k] for k in ("sheet", "row", "cell", "field", "condition")}
                for i in run.get("issues", []) if i.get("isolated") and
                (i["condition"] in chosen or i["condition"] + " · " + i["cell"] in chosen)]
    sql, hashes, monthly = {}, {}, []
    for key, spec in audit.run_definitions(run).items():
        result = run["metrics"][key]
        if selected is not None and key not in selected:
            continue
        if "rows" not in result or not result.get("sql"):
            continue
        sql[key] = result["sql"]
        hashes[key] = spec.get("sql_hash") or audit.fingerprint(sql[key])
        if key not in audit.BUILTINS and spec.get("grain") == "月份":
            monthly.append(key)
    # Recompute from source tables only. A custom report column need no longer be registered.
    layout = {k: ref.get("layout", {}).get(k) if k in audit.SOURCES else None for k in audit.ROLE_FIELDS}
    load = '''from pathlib import Path
from server import demo_book
book = demo_book(Path.cwd() / "demo")''' if demo else f'''import datasets
layout = {pformat(layout)}
paths = "\\n".join(sys.argv[1:])
if datasets.digest(audit.source_paths(paths)).hex() != {ref["digest"]!r}:
    raise ValueError("源文件内容或顺序不一致")
book = audit.load_input(paths, layout)'''
    usage = "python replay.py" if demo else "python replay.py 原文件1 [原文件2 ...]（按原导入顺序，保留文件名）"
    return {"script": f'''# 在同版本工作台目录保存为 replay.py，使用已安装项目依赖的 Python。
# {usage}
# 仅复算有重算记录的指标，输出各组重算值，不执行报表 SQL，不生成稽核判定。
import sys
from contextlib import closing
import audit

# 表头及列号从 1 起。load_input 按字段类型调用 canonical_date 和 numeric。
# date_order 为 dmy（日/月/年）或 mdy（月/日/年），decimal 为 dot（点）或 comma（逗号），未指定时沿用自动解析。
{load}
if book["source_hash"] != {run["source_hash"]!r}:
    raise ValueError("解析后的明细指纹不一致，请核对字段和解析版本")
book["months"] = {run["months"]!r}
book = audit.map_statuses(book, {pformat(run.get("state_mapping", {}).get("mapping", {}))})

# 按原排除条件和已核对的工作表行号隔离，不携带原始问题值。
conditions = {pformat(conditions)}
issues = {pformat(excluded)}
book, isolation = audit.isolate_rows(book, issues, conditions)
if isolation["count"] != {run.get("isolation", {}).get("count", 0)}:
    raise ValueError("排除行数不一致")

# 已确认的取数及去重规则。实际筛选、商品排除、订单或会话去重均由下方原 SQL 完成。
rules = {pformat({k: run["rules"][k] for k in sql})}
item_policy = {pformat({k: v for k, v in run.get("item_policy", {}).items() if k in sql})}
queries = {pformat(sql)}
fingerprints = {pformat(hashes)}
monthly_custom = {monthly!r}
with closing(audit.make_db(book)) as db:
    for key, sql in queries.items():
        if audit.fingerprint(sql) != fingerprints[key]:
            raise ValueError("SQL 指纹不一致")
        values = audit.query(db, sql, months=book["months"] if key in monthly_custom else None)
        print(key, audit.encode(values))
'''}
