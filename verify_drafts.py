"""在临时副本上验证自定义指标草稿的审批、并发、写入失败、迁移、备份恢复与历史导出，含重启验证。"""
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from http.server import ThreadingHTTPServer
import json
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from threading import Thread
from unittest.mock import patch
from urllib.error import HTTPError

from openpyxl import Workbook


def verify_rollback(run_id, key):
    """Exercise history with the original registry restored in a fresh process."""
    from io import BytesIO
    from openpyxl import load_workbook
    import agent_review
    import audit
    import excel_export
    import report_md
    import server

    assert key not in audit.METRICS and key not in server.LABELS
    history = Path("history.sqlite3")
    run = server.get_history(history, run_id)
    spec = audit.run_definitions(run)[key]
    assert spec["label"] == "测试月金额" and spec["precision"] == 6 and spec["version"]
    assert spec["sql_hash"] == audit.fingerprint(run["metrics"][key]["sql"])
    assert spec["tolerance"] == {"absolute": "0", "relative": "0"} and spec["materiality"] == "0"
    assert spec["review"]["time"] == "下单时间" and spec["unit"] == "元"
    for legacy in (False, True):
        if legacy:
            with closing(server.get_db(history)) as db, db:
                db.execute("UPDATE runs SET result=json_remove(result,'$.metric_snapshot') WHERE id=?", (run_id,))
            run = server.get_history(history, run_id)
            assert audit.run_definitions(run)[key]["legacy"]
        assert "测试月金额" in report_md.render(run)
        assert "测试品类汇总" in report_md.render(run)
        task = agent_review.task(run)
        assert task["metrics"][key]["label"] == "测试月金额"
        assert task["metrics"][key]["example_deltas"][0]["difference"] == "2.000000"
        ref = next(ref for ref in task["evidence"] if ref["metric"] == key)
        if not legacy:
            item = {"metric": key, "assessment": "差额2元", "next_check": "核对", "evidence_ids": [ref["id"]]}
            reply = {"run_id": run_id, "task_id": task["task_id"], "items": [item]}
            assert agent_review.validate(reply, task, definitions=audit.run_definitions(run))["items"]
        data = excel_export.build_export(run, [[key, "2026-01"]])
        with closing(load_workbook(BytesIO(data))) as book:
            assert book["筛查结果"]["B8"].value == "测试月金额"
            assert book["筛查结果"]["G8"].value == 2
            assert book["筛查结果"]["G8"].number_format == spec["excel_format"]
        assert key not in audit.METRICS


def verify_migration(run_id, key):
    import history_store
    import server
    import sqlite3

    path = Path("legacy.sqlite3")
    shutil.copyfile("history.sqlite3", path)
    with closing(sqlite3.connect(path)) as db, db:
        db.execute("PRAGMA user_version=0")
        db.execute("DROP TABLE model_checks")
        db.execute("DROP TABLE agent_decisions")
        db.execute("INSERT OR REPLACE INTO human_verdicts VALUES(?,?,?,?,?,?)",
                   (run_id, key, "2026-01", "待查", "保留备注", "2026-01-01"))
        db.execute("INSERT OR REPLACE INTO business_sql VALUES(?,?,?)", (run_id, key, "SELECT 1"))
        count = db.execute("SELECT count(*) FROM runs").fetchone()[0]
    with patch.object(history_store, "backup", side_effect=PermissionError("备份不可写")):
        try:
            server.get_db(path)
            raise AssertionError("upgrade without backup")
        except ValueError as error:
            assert "备份不可写" in str(error)
    def fail(db):
        history_store.initial_schema(db)
        raise sqlite3.OperationalError("模拟迁移失败")
    with patch.object(history_store, "MIGRATIONS", (fail,)):
        try:
            server.get_db(path)
            raise AssertionError("migration not rolled back")
        except ValueError as error:
            assert "备份" in str(error) and "重启" in str(error)
    with closing(sqlite3.connect(path)) as db:
        assert db.execute("PRAGMA user_version").fetchone()[0] == 0
        assert not db.execute("SELECT 1 FROM sqlite_master WHERE name='agent_decisions'").fetchone()
    with closing(server.get_db(path)) as db:
        assert db.execute("PRAGMA user_version").fetchone()[0] == len(history_store.MIGRATIONS)
        assert db.execute("SELECT count(*) FROM model_checks").fetchone()[0] == 0
        assert db.execute("SELECT count(*) FROM runs").fetchone()[0] == count
        db.execute("INSERT INTO runs SELECT NULL,created,name,mode,source_hash,rule_hash,engine,result FROM runs WHERE id=?", (run_id,))
        db.commit()
    backups = list(path.parent.glob("legacy.sqlite3.v0.*.sqlite3"))
    assert len(backups) == 2
    for copy in backups:
        with closing(sqlite3.connect(copy)) as db:
            assert db.execute("PRAGMA user_version").fetchone()[0] == 0
            assert db.execute("SELECT count(*) FROM runs").fetchone()[0] == count
    restored = Path("restored.sqlite3")
    shutil.copyfile(backups[-1], restored)
    config = Path("metrics.json").read_bytes()
    with closing(server.get_db(restored)) as db:
        assert db.execute("SELECT count(*) FROM runs").fetchone()[0] == count
        assert db.execute("SELECT sql FROM business_sql WHERE run_id=? AND metric=?", (run_id, key)).fetchone()[0] == "SELECT 1"
    assert server.get_history(restored, run_id)["metrics"][key]["rows"][0]["judgment"]["note"] == "保留备注"
    assert Path("metrics.json").read_bytes() == config and key in json.loads(config)["metrics"]
    preview = history_store.cleanup(path, 1)
    assert not preview["backup"] and preview["count"] > 0
    done = history_store.cleanup(path, 1, True)
    assert done["count"] == preview["count"] and Path(done["backup"]).is_file()
    result = server.get_history(path, run_id)
    assert result["metrics"][key]["rows"][0]["judgment"]["note"] == "保留备注"
    assert any(m["key"] == key and m["sql_hash"] for m in result["metric_snapshot"])
    with closing(server.get_db(path)) as db:
        assert db.execute("SELECT sql FROM business_sql WHERE run_id=? AND metric=?", (run_id, key)).fetchone()[0] == "SELECT 1"


def verify_templates(call, confirm, rejected):
    import audit
    base = {"time_field": "下单时间", "states": ["已支付"], "deduplicate": True}
    gmv = dict(base, deduct_discount=True, include_shipping=False, refund_cutoff="month_end")
    keys = ("aov", "refund_rate", "repurchase_rate")
    assert not set(keys).intersection(audit.METRICS)
    for key in keys:
        item = call("metrics/draft", {"template": key, "source_rule": gmv if key == "aov" else base,
                                      "owner": "测试人员", "frequency": "每月"})
        rejected("metrics/approve", {"id": item["id"], "confirmed": {"sql": True}})
        assert confirm(item)["key"] == key
    with closing(Workbook()) as book:
        orders = book.active
        orders.title = "订单主表"
        orders.append(["order_id", "下单时间", "订单状态", "商品金额", "优惠金额", "用户ID"])
        for oid, user in (("a","甲"), ("b","甲"), ("c","乙"), ("c","乙"), ("d","丙")):
            orders.append([oid, "2026-01-01", "已取消" if oid == "d" else "已支付", 110, 10, user])
        refunds = book.create_sheet("退款记录")
        refunds.append(["order_id", "退款时间", "退款金额"])
        refunds.append(["a", "2026-01-31", 20])
        refunds.append(["a", "2026-01-31", 10])
        refunds.append(["b", "2026-02-01", 20])
        report = book.create_sheet("月报")
        report.append(["月份", "客单价", "退款率", "复购率"])
        report.append(["2026-01", 90, 1/3, 0.5])
        book.save("derived.xlsx")
    book = audit.load_input("derived.xlsx")
    run = audit.run_audit(book, {k: {} for k in keys}, "excel")
    for key, expected in zip(keys, (90, 1/3, 0.5)):
        row, = run["metrics"][key]["rows"]
        assert row["expected"] == expected and row["status"] == "通过", row
        assert audit.run_definitions(run)[key]["owner"] == "测试人员"
    assert "缺字段不可算" in audit.workbook_readiness(audit.load_input("fixture.xlsx"))["repurchase_rate"]["source"]
    mismatch = audit.run_audit(book, {"aov": {}, "orders": dict(base, deduplicate=False)}, "excel")
    assert "已审批规则" in mismatch["metrics"]["aov"]["blocked"]
    aligned = audit.run_audit(book, {"aov": {}, "orders": base, "gmv": gmv}, "source")
    values = {k: aligned["metrics"][k]["rows"][0]["expected"] for k in ("aov", "gmv", "orders")}
    assert values["aov"] == values["gmv"] / values["orders"]
    def current():
        return next(s for s in call("metrics")["metrics"] if s["key"] == "aov")
    changed = call("metrics/draft", {"template": "aov", "key": "aov", "version": current()["version"],
                                     "source_rule": dict(gmv, deduct_discount=False)})
    assert confirm(changed)["revision"] == 2
    assert confirm(call("metrics/restore", {"key": "aov", "version": current()["version"], "revision": 1}))["revision"] == 3
    assert current()["precision"] == 2 and current()["owner"] == "测试人员" and current()["source_rule"] == gmv


def verify_eligible_ratios():
    import audit
    import metric_drafts as drafts
    from copy import deepcopy

    # 首行不合格、相同有效行和同单不同金额，能区分先筛选与先取首行。
    book = {"months": ["2026-02"], "sources": {"orders": [
        ["o1", "2026-02-01", None, "作废", 170, 0, 0, "a"],
        ["o1", "2026-02-02", None, "已支付", 50, 5, 1, "a"],
        ["o1", "2026-02-03", None, "已支付", 50, 5, 1, "a"],
        ["o1", "2026-02-04", None, "已支付", 60, 5, 1, "a"],
        ["o2", "2026-02-05", None, "已支付", 20, 0, 0, "a"]],
        "refunds": [["1", "o1", "2026-02-28", 5], ["2", "o1", "2026-02-25", 2],
                    ["3", "o2", "2026-03-01", 10], ["4", "o2", "2026-02-24", 0]]}}
    orders = dict(time_field="下单时间", states=["已支付"], deduplicate=True)
    gmv = dict(orders, deduct_discount=True, include_shipping=True, refund_cutoff="month_end")
    with closing(audit.make_db(book)) as db:
        for key, rule, expected in (("aov", gmv, 36), ("aov", dict(gmv, deduplicate=False), 36.75),
                                    ("refund_rate", orders, 0.5)):
            spec = drafts.configured_spec(dict(audit.REGISTRY["examples"][key], defaults=rule))
            sql = audit.configured_query(spec, rule, book["months"])
            assert audit.query(db, sql) == {"2026-02": expected}
            for kind in ("detail", "lineage"):
                sql = audit.configured_query(spec, rule, book["months"], **{kind: True})
                assert sum(row[-1] for row in db.execute(sql)) == expected

    registry = deepcopy(audit.REGISTRY)
    metrics = registry["metrics"]
    for key in ("aov", "refund_rate", "repurchase_rate"):
        spec = metrics[key]
        spec.pop("calculation", None)
        spec.pop("special", None)
        spec.pop("defaults", None)
        spec.update(template=key, sql=spec.get("sql", "SELECT 1"))
    metrics["refund_rate"].update(status="disabled", label="已停用退款率")
    history = deepcopy(metrics["aov"])
    registry["metric_history"] = {"aov": [deepcopy(history)]}
    drafts.upgrade(registry)
    assert registry["metric_history"]["aov"] == [history]
    assert "sql" not in metrics["aov"] and metrics["aov"]["defaults"] == history["source_rule"]
    assert metrics["repurchase_rate"]["special"] == "repurchase_rate"
    assert "refund_rate" not in audit.active(metrics) and metrics["refund_rate"]["label"] == "已停用退款率"
    assert metrics["refund_rate"]["calculation"]["numerator"]["event"] == "positive_refund_month_end"
    missing = audit.load_input("fixture.xlsx")
    msg = "缺少退款记录，可在工作表映射中指定。"
    assert audit.workbook_readiness(missing)["refund_rate"]["source"] == msg
    result = audit.run_audit(missing, {"refund_rate": orders}, "source")["metrics"]["refund_rate"]
    assert result["blocked"] == msg and "rows" not in result
    pending = drafts.prepare(drafts.draft_fields(metrics["refund_rate"]))
    try:
        drafts.preview({"id": pending["id"]}, missing)
        raise AssertionError("缺表不能试算退款率")
    except ValueError as error:
        assert str(error) == "请先映射 05 表及字段 order_id、退款时间、退款金额。"
    finally:
        drafts.discard({"id": pending["id"]})


def verify_configured(call, rejected):
    path = str(Path("configured.xlsx").resolve())
    with closing(Workbook()) as book:
        orders = book.active
        orders.title = "订单主表"
        orders.append(["order_id", "下单时间", "订单状态", "商品金额", "用户ID", "运费"])
        for row in [("a", "Completed", 10, "u"), ("b", "Completed", 20, "u"), ("c", "Returned", 60, "v")]:
            orders.append([row[0], "2026-01-01", *row[1:], 0])
        monthly = book.create_sheet("月报")
        refunds = book.create_sheet("05_退款")
        refunds.append(["order_id", "退款时间", "退款金额"])
        refunds.append(["c", "2026-01-31", 2])
        refunds.append(["c", "2026-01-31", 1])
        refunds.append(["b", "2026-02-01", 3])
        refunds.append(["a", "2026-01-20", 0])
        monthly.append(["月份", "按单均价", "退货占比", "购买人数"])
        monthly.append(["2026-01", 30, 1, 2])
        book.save(path)

    def context():
        data = call("import", {"path": path})
        return {"path": path, "version": data["version"], "months": data["months"]}, data

    def approve(item, source):
        return call("metrics/approve", {"id": item["id"], "confirmed": dict.fromkeys(item["checks"], True),
                                        "input": source})

    examples = call("config")["examples"]
    # This fixture's comparison population includes returned orders as well as completed orders.
    assert examples["refund_rate"]["calculation"]["numerator"]["event"] == "positive_refund_month_end"
    examples["refund_rate"]["defaults"]["states"] = ["Completed", "Returned"]
    spec = {**examples["aov"], "label": "按单均价", "column": "按单均价"}
    source, _ = context()
    calc = spec["calculation"]
    for change in ({"type": "formula"}, {"sql": "SELECT 1"}, {"denominator": {"type": "sum", "field": "运费"}},
                   {"numerator": {"type": "sum", "field": "虚构金额"}},
                   {"numerator": {"type": "sum", "field": "订单状态"}}):
        rejected("metrics/draft", {"definition": {**spec, "calculation": {**calc, **change}}, "input": source})
    rejected("metrics/draft", {"definition": {**spec, "defaults": {**spec["defaults"], "deduct_discount": True}},
                               "input": source})
    users = {"type": "distinct", "source": "orders", "filter": "states", "key": "user_id"}
    keys = []
    for definition in (spec, {**examples["refund_rate"], "label": "退货占比", "column": "退货占比"},
                       {**spec, "calculation": users, "defaults": {"time_field": "下单时间", "states": ["Completed"],
                        "deduplicate": True}, "label": "购买人数", "column": "购买人数", "unit": "人", "precision": 0}):
        source, before = context()
        item = call("metrics/draft", {"definition": definition, "input": source})
        assert "sql" not in item and item["preview"]["count"] == 1
        assert call("metrics/preview", {**source, "id": item["id"]}) == item["preview"]
        assert call("config")["metrics"] == before["metrics"]
        rejected("metrics/approve", {"id": item["id"], "confirmed": {}, "input": source})
        rejected("metrics/approve", {"id": item["id"], "confirmed": dict.fromkeys(item["checks"], True),
                                     "input": {**source, "version": "stale"}})
        keys.append(approve(item, source)["key"])
    source, data = context()
    rules = {key: data["rules"][key] for key in keys}
    result = call("run", {**source, "rules": rules, "mode": "excel", "confirmed_fields": rules})
    for key, expected in zip(keys, [15, 1/3, 1]):
        metric = result["metrics"][key]
        row, = metric["rows"]
        assert row["expected"] == expected and row["status"] == "数值偏差", row
        assert any(t["matched"] for t in metric["trials"]) and row["drilldown"]["items"]
        assert row["distribution"]["dimensions"]["订单状态"]["values"]
        exported = call("group-export", {"run_id": result["id"], "metric": key, "bucket": "2026-01", "confirm": True})
        assert Path(exported["path"]).is_file()

    def identity():
        item = next(m for m in call("metrics")["metrics"] if m["key"] == keys[0])
        return {"key": item["key"], "version": item["version"]}

    revised = {**spec, "precision": 3, "materiality": 100, "tolerance": {"absolute": 1, "relative": 0.1}}
    change = call("metrics/draft", {**identity(), "definition": revised, "input": source})
    assert approve(change, source)["revision"] == 2
    source, data = context()
    assert data["thresholds"][keys[0]] == {"absolute": "1", "relative": "0.1", "materiality": "100"}
    frozen = call(f"history/{result['id']}")
    assert frozen["metric_snapshot"] == result["metric_snapshot"] and frozen["metrics"] == result["metrics"]
    assert next(m for m in frozen["metric_snapshot"] if m["key"] == keys[0])["revision"] == 1
    assert approve(call("metrics/restore", {**identity(), "revision": 1}), source)["revision"] == 3


def exercise():
    import audit
    import model
    import server
    from verify import fetch

    path = Path("metrics.json")
    original = path.read_bytes()
    assert "unfinished" not in audit.METRICS
    assert "unfinished" not in audit.metric_thresholds()
    book = Workbook()
    sheet = book.active
    sheet.title = "订单主表"
    sheet.append(["order_id", "下单时间", "订单状态", "商品金额"])
    sheet.append(["a", "2026-01-01", "已支付", 10])
    sheet.append(["b", "2026-02-01", "已支付", 999])
    monthly = book.create_sheet("月报")
    monthly.append(["月份", "测试金额", "有效订单数"])
    monthly.append(["2026-01", 10, 1])
    items = book.create_sheet("订单明细")
    items.append(["order_id", "数量", "品类", "行金额"])
    items.append(["a", 1, "食品", 10])
    items.append(["b", 1, "食品", 999])
    categories = book.create_sheet("品类报表")
    categories.append(["品类", "测试品类额"])
    categories.append(["食品", 10])
    workbook = str(Path("fixture.xlsx").resolve())
    book.save(workbook)
    book.close()
    payload = {"label": "测试月金额", "column": "测试金额", "grain": "月份", "description": "按下单时间统计已支付金额"}
    response = {
        "sql": "SELECT p.month AS bucket, SUM(o.商品金额) AS value FROM orders o JOIN audit_periods p "
               "ON substr(o.下单时间,1,7)=p.month WHERE o.订单状态='已支付' GROUP BY bucket",
        "review": {"time": "下单时间", "states": "已支付", "dedup": "不去重",
                   "deductions": "不扣减", "formula": "商品金额（元）求和"}}
    with ThreadingHTTPServer(("127.0.0.1", 0), server.Dashboard) as http:
        http.history_path = Path("history.sqlite3")
        thread = Thread(target=http.serve_forever, daemon=True)
        thread.start()

        def call(endpoint, params=None):
            return fetch(f"http://127.0.0.1:{http.server_port}", "/api/" + endpoint, params)

        def reject(endpoint, params):
            try:
                call(endpoint, params)
            except HTTPError as exc:
                assert exc.code == 400 and json.load(exc)["error"]
                assert path.read_bytes() == original
                return
            raise AssertionError("unexpected acceptance")

        try:
            assert "unfinished" not in call("config")["labels"]
            imported = call("import", {"path": workbook})
            run = {"path": workbook, "months": ["2026-01"], "confirmed_fields": imported["rules"], "version": imported["version"], "mode": "excel", "baseline_type": "history"}
            old = call("run", {**run, "rules": {"orders": imported["rules"]["orders"]}})
            reject("run", {**run, "rules": {"unfinished": {}}})
            with patch.object(model, "configured", return_value=True), patch.object(model, "ask") as ask:
                ask.side_effect = TimeoutError()
                reject("metrics/draft", payload)
                ask.side_effect = None
                for sql in ("DELETE FROM orders", "SELECT 1 AS bucket, 1 AS value",
                            response["sql"].replace("o.商品金额", "o.不存在"),
                            response["sql"].replace("=p.month", "=p.month OR 1"),
                            response["sql"].replace("AS value", "AS wrong")):
                    ask.return_value = {**response, "sql": sql}
                    reject("metrics/draft", payload)
                with closing(Workbook()) as sample:
                    source = sample.active
                    source.append(["order_id", "下单时间", "订单状态", "商品金额"])
                    source.append(["a", "2026-01-01", "已支付", 100])
                    source.append(["b", "2026-01-02", "已支付", 60])
                    source.append(["c", "2026-02-01", "已支付", 999])
                    refunds = sample.create_sheet("退款表")
                    refunds.append(["refund_id", "order_id", "退款时间", "退款金额"])
                    refunds.append(["r1", "a", "2026-01-15", 20])
                    refunds.append(["r2", "a", "2026-02-02", 10])
                    monthly = sample.create_sheet("月报")
                    monthly.append(["月份", "净额核对值", "平均订单核对值"])
                    monthly.append(["2026-01", 130, 80])
                    sample.save("nested.xlsx")
                opened = call("import", {"path": "nested.xlsx"})
                join = " FROM orders o JOIN audit_periods p ON substr(o.下单时间,1,7)=p.month "
                net = ("SELECT p.month AS bucket, SUM(o.商品金额-COALESCE((SELECT SUM(r.退款金额) "
                       "FROM refunds r WHERE r.order_id=o.order_id),0)) AS value" + join + "GROUP BY bucket")
                average = ("WITH totals AS (SELECT p.month AS m, SUM(o.商品金额) AS amt, COUNT(*) AS n" + join +
                           "GROUP BY p.month) SELECT m AS bucket, 1.0*amt/NULLIF(n,0) AS value FROM totals")
                for query, answer in ((net, 130), (average, 80)):
                    ask.return_value = {**response, "sql": query}
                    test = call("metrics/draft", payload)
                    preview = call("metrics/preview", {"id": test["id"], "months": ["2026-01"],
                                                       "path": "nested.xlsx", "version": opened["version"]})
                    assert preview == {"count": 1, "sample": [["2026-01", answer]]}
                    call("metrics/discard", {"id": test["id"]})
                for query in (average + "; SELECT 1", net + "; DELETE FROM orders", "ATTACH 'test' AS x",
                              average.replace("1.0*amt", "load_extension('x')"), average.replace("=p.month", "=p.month OR 1")):
                    ask.return_value = {**response, "sql": query}
                    reject("metrics/draft", payload)
                ask.return_value = response
                draft = call("metrics/draft", payload)
                assert draft["sql"] == response["sql"] and path.read_bytes() == original
                assert payload["label"] not in call("config")["labels"].values()
                confirmation = {"id": draft["id"], "confirmed": dict.fromkeys(draft["checks"], True)}
                reject("metrics/approve", {**confirmation, "confirmed": {"sql": True}})
                reject("metrics/approve", {**confirmation, "sql": "changed"})
                with patch("metric_drafts.os.replace", side_effect=PermissionError()):
                    reject("metrics/approve", confirmation)
                assert not list(Path(".").glob(".metrics-*"))

                def approve(_):
                    try:
                        return call("metrics/approve", confirmation)
                    except HTTPError as exc:
                        assert exc.code == 400
                        return None

                with ThreadPoolExecutor(2) as pool:
                    answers = [item for item in pool.map(approve, range(2)) if item]
                assert len(answers) == 1
                key = answers[0]["key"]
                assert Path(answers[0]["backup"]).read_bytes() == original
                assert json.loads(path.read_bytes())["metrics"][key]["status"] == "approved"
                assert call("config")["labels"][key] == payload["label"]
                imported = call("import", {"path": workbook})
                assert imported["rules"][key] == {}
                ask.reset_mock()
                result = call("run", {**run, "version": imported["version"], "rules": {key: {}}, "model": True})
                ask.assert_not_called()
                metric = result["metrics"][key]
                assert metric["sql"] == draft["sql"] and len(metric["rows"]) == 1, metric
                assert metric["rows"][0]["status"] == "通过", metric
                assert metric["rows"][0]["expected"] == 10
                http.reports_dir = Path.cwd() / "reports"
                detail = call("group-export", {"run_id": result["id"], "metric": key, "bucket": "2026-01", "confirm": True})
                assert detail["included"] == 1 and detail["reasons"] == {"期间外": 1}
                reject_name = {**payload, "label": "重复列"}
                try:
                    call("metrics/draft", reject_name)
                except HTTPError as exc:
                    assert exc.code == 400
                else:
                    raise AssertionError("duplicate column")
                ask.return_value = {**response, "sql": response["sql"].replace("p.month AS", "i.品类 AS")
                                    .replace("o.商品金额", "i.行金额")
                                    .replace(" WHERE", " JOIN items i ON i.order_id=o.order_id WHERE")}
                category = call("metrics/draft", {**payload, "grain": "品类", "column": "测试品类额",
                                                  "label": "测试品类汇总"})
                other = call("metrics/approve", {"id": category["id"], "confirmed": dict.fromkeys(category["checks"], True)})
                imported = call("import", {"path": workbook})
                assert len(imported["metrics"]) == 6
                both = call("run", {**run, "version": imported["version"], "rules": {key: {}, other["key"]: {}}})
                grouped = both["metrics"][other["key"]]
                assert grouped["rows"][0]["bucket"] == "食品" and grouped["rows"][0]["expected"] == 10, grouped
                assert grouped["rows"][0]["status"] == "通过"
                frozen = call("baselines/freeze", {"run_id": both["id"], "confirmed_by": "测试"})
                with closing(server.get_db(http.history_path)) as db:
                    recorded = server.baselines.snapshot(db, frozen["id"])
                    assert server.baselines.definitions(recorded)[key]["sql_hash"] == audit.fingerprint(draft["sql"])
                assert call(f"history/{old['id']}")["metrics"] == old["metrics"]
                def current():
                    return next(m for m in call("metrics")["metrics"] if m["key"] == key)

                def confirm(item):
                    return call("metrics/approve", {"id": item["id"], "confirmed": dict.fromkeys(item["checks"], True)})

                def rejected(action, params):
                    before = path.read_bytes()
                    try:
                        call(action, params)
                    except HTTPError as exc:
                        assert exc.code == 400 and path.read_bytes() == before
                        return
                    raise AssertionError("Unexpected change")

                identity = {"key": key, "version": current()["version"]}
                rejected("metrics/change", {"key": "orders", "status": "disabled", "version": ""})
                ask.return_value = {**response, "sql": response["sql"].replace("SUM(o.商品金额)", "SUM(o.商品金额)*2")}
                edit = call("metrics/draft", {**identity, **payload, "description": "金额翻倍"})
                assert any(item["id"] == edit["id"] for item in call("metrics")["drafts"])
                count = len(call("history"))
                preview = call("metrics/preview", {"months": ["2026-01"], "id": edit["id"], "path": workbook, "version": imported["version"]})
                assert preview == {"sample": [["2026-01", 20]], "count": 1}
                assert len(call("history")) == count and current()["sql"] == response["sql"]
                stale = call("metrics/draft", {**identity, **payload, "description": "并行修订"})
                assert confirm(edit)["revision"] == 2
                updated = call("import", {"path": workbook})
                revised_result = call("run", {**run, "version": updated["version"], "rules": {key: {}}})
                assert "无法安全分摊" in revised_result["metrics"][key]["rows"][0]["distribution_error"]
                raw = call("group-export", {"run_id": revised_result["id"], "metric": key, "bucket": "2026-01", "confirm": True})
                assert raw["included"] == 1 and "留空" in raw["note"]
                rejected("metrics/approve", {"id": stale["id"], "confirmed": dict.fromkeys(stale["checks"], True)})
                call("metrics/discard", {"id": stale["id"]})
                rejected("metrics/change", {**identity, "status": "disabled"})
                rejected("run", {**run, "version": imported["version"], "rules": both["rules"]})
                disabled = {"key": key, "version": current()["version"], "status": "disabled"}
                with patch("metric_drafts.os.replace", side_effect=PermissionError()):
                    rejected("metrics/change", disabled)
                assert call("metrics/change", disabled)["revision"] == 3
                assert key not in call("config")["labels"] and key not in call("import", {"path": workbook})["rules"]
                assert call(f"history/{both['id']}") == both
                query = next(q for q in both["conclusion"]["queries"] if q["key"] == key)
                assert query["title"] == "已审批 SQL" and query["sql"] == draft["sql"]
                assert query["fingerprint"] == audit.fingerprint(draft["sql"])
                historic = {"key": key, "version": current()["version"], "revision": 1}
                pending = call("metrics/restore", historic)
                rejected("metrics/approve", {"id": pending["id"], "confirmed": {"sql": True}})
                call("metrics/discard", {"id": pending["id"]})
                rejected("metrics/approve", {"id": pending["id"], "confirmed": dict.fromkeys(pending["checks"], True)})
                assert confirm(call("metrics/restore", historic))["status"] == "disabled"
                assert current()["sql"] == response["sql"]
                assert call("metrics/change", {"key": key, "status": "approved",
                                               "version": current()["version"]})["revision"] == 5
                assert len(current()["history"]) == 4
                assert other["key"] in call("config")["labels"] and key in call("config")["labels"]
                subprocess.run([sys.executable, "-B", "-c",
                                f"import audit; assert '{key}' in audit.METRICS; assert 'unfinished' not in audit.METRICS; "
                                f"assert audit.run_audit(audit.load_input('fixture.xlsx'), {{'{key}': {{}}}}, 'excel')"
                                f"['metrics']['{key}']['rows'][0]['expected'] == 10"], check=True)
                from openpyxl import load_workbook
                changed = load_workbook(workbook)
                changed["月报"]["B2"] = 12
                changed["订单主表"].append(["b", "2026-02-01", "已支付", 998])
                changed.save(workbook)
                changed.close()
                imported = call("import", {"path": workbook})
                revised = call("run", {**run, "version": imported["version"], "rules": both["rules"]})
                assert all(revised["metrics"][k]["rows"] for k in both["rules"])
                feb = call("run", {**run, "months": ["2026-02"], "version": imported["version"], "rules": both["rules"]})
                assert all("按下单时间" in feb["metrics"][k]["blocked"] for k in both["rules"])
                for sql, label, column, expected in ((net, "净额核对", "净额核对值", 130),
                                                     (average, "平均订单核对", "平均订单核对值", 80)):
                    ask.return_value = {**response, "sql": sql}
                    approved = confirm(call("metrics/draft", {**payload, "label": label, "column": column}))
                    refreshed = call("import", {"path": "nested.xlsx"})
                    nested = call("run", {**run, "path": "nested.xlsx", "version": refreshed["version"],
                                          "rules": {approved["key"]: {}}})
                    item = nested["metrics"][approved["key"]]
                    assert item["sql"] == sql
                    actual, = item["rows"]
                    assert actual["expected"] == expected and actual["status"] == "通过"
                    assert audit.run_definitions(nested)[approved["key"]]["sql_hash"] == audit.fingerprint(sql)
                ask.reset_mock()
                verify_templates(call, confirm, rejected)
                verify_eligible_ratios()
                verify_configured(call, rejected)
                ask.assert_not_called()
        finally:
            http.shutdown()
            thread.join()
    verify_migration(revised["id"], key)
    path.write_bytes(original)
    subprocess.run([sys.executable, "-B", "-c",
                    f"import verify_drafts; verify_drafts.verify_rollback({revised['id']}, '{key}')"], check=True)
    print("Draft API, rollback, concurrency, approved SQL, restart and historical exports passed.")


if __name__ == "__main__":
    root = Path(__file__).resolve().parent
    if sys.argv[1:] == ["--isolated"] and (root / ".test-copy").exists() and root == Path.cwd():
        exercise()
    else:
        with TemporaryDirectory(dir=root) as folder:
            target = Path(folder)
            (target / ".test-copy").touch()
            for file in root.glob("*.py"):
                shutil.copyfile(file, target / file.name)
            shutil.copytree(root / "web", target / "web")
            config = json.loads((root / "metrics.json").read_bytes())
            config["metrics"] = {k: v for k, v in config["metrics"].items() if k in ("gmv", "orders", "conversion", "units")}
            config["metrics"]["unfinished"] = {"status": "draft"}
            (target / "metrics.json").write_text(json.dumps(config), encoding="utf-8")
            subprocess.run([sys.executable, "-B", "verify_drafts.py", "--isolated"], cwd=folder, check=True)
