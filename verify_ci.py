"""Self-contained regression suite. No local workbooks, API keys or network services."""
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing, contextmanager, redirect_stderr
from io import BytesIO, StringIO
import difflib
import json
import os
from urllib.error import HTTPError
from urllib.parse import quote
from urllib.request import Request, urlopen
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory
from threading import Thread
from unittest.mock import patch
from zipfile import ZipFile, ZIP_STORED

from openpyxl import Workbook, load_workbook

import audit
import audit_summary
import excel_export
import report_md
import server
import verify
import verify_formats
import workbook_reader


def fixture(folder):
    path = folder / "sample.xlsx"
    with closing(Workbook()) as book:
        orders = book.active
        orders.title = "订单主表"
        orders.append([None, "order_id", "订单状态", "下单时间", "商品金额", "优惠金额", "运费"])
        for i in range(1800):
            orders.append([None, f"A{i:04}", "已支付", "2026-01-05", 20.25, None, 2])
        report = book.create_sheet("月报")
        report.append(["月份", "有效订单数"])
        report.append(["2026-01", 1800])
        book.save(folder / "base.xlsx")
    # Stored entries let the invalidation test preserve file length and modification time.
    with ZipFile(folder / "base.xlsx") as src, ZipFile(path, "w", ZIP_STORED) as dest:
        for name in src.namelist():
            dest.writestr(name, src.read(name))
    return path


SNAPSHOTS = Path(__file__).parent / "tests" / "snapshots"


def snapshot_json(data):
    return json.dumps(data, ensure_ascii=False, indent=2, sort_keys=True) + "\n"


def check_snapshot(name, data):
    # Read only. A reviewer must approve any change to the checked-in baseline.
    expected = (SNAPSHOTS / (name + ".json")).read_text(encoding="utf8")
    actual = snapshot_json(data)
    if actual != expected:
        diff = difflib.unified_diff(expected.splitlines(True), actual.splitlines(True), name, "当前识别")
        raise AssertionError("识别快照变化，需人工确认。\n" + "".join(diff))


def ambiguous_fixture(folder):
    path = folder / "ambiguous.xlsx"
    with closing(Workbook()) as book:
        book.active.title = "华东"
        for sheet in (book.active, book.create_sheet("华北")):
            sheet.append(["交易清单"])
            sheet.append(["订单编号", "交易状态", "下单日期", "商品总额"])
            sheet.append(["A", "已支付", "错误日期", "无金额"])
        report = book.create_sheet("财务")
        report.append(["年月", "有效单量"])
        report.append(["未知月份", 1])
        book.save(path)
    return path


def verify_preflight(base, http, path):
    other = ambiguous_fixture(path.parent)
    result = verify.fetch(base, "/api/preflight", {"path": str(other)})
    assert not http.history_path.exists() and not hasattr(http, "workbook_cache")
    check_snapshot("ambiguous", result)
    choices = result["ambiguous"]["03"]["candidates"]
    assert [row["sheet"] for row in choices] == ["华东", "华北"]
    assert "03" not in result["layout"] and result["parse_risks"][0]["raw"] == "未知月份"
    for payload in ({"path": str(path)}, {"path": str(other), "mapping": {"03": choices[0]}}):
        result = verify.fetch(base, "/api/preflight", payload)
        if "mapping" in payload:
            assert {risk["cell"] for risk in result["parse_risks"]} == {"C3", "D3", "A2"}
            assert http.workbook_cache.workbook["name"] == path.name
        else:
            check_snapshot("sample", result)
        assert result["layout"] == verify.fetch(base, "/api/import", payload)["layout"]
    with patch.dict(audit.layout.ALIASES, {"订单状态": ()}):
        try:
            check_snapshot("ambiguous", audit.preflight(str(other)))
        except AssertionError as exc:
            assert "交易状态" in str(exc) or "订单状态" in str(exc)
        else:
            raise AssertionError("别名丢失未被快照捕获")


def verify_isolation(base, folder):
    path = folder / "issues.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "流水"
        sheet.append(["订单编号", "交易状态", "下单日期", "商品总额", "运费"])
        sheet.append(["A", "已支付", "2026-01-02", 100, "待定"])
        sheet.append([])
        sheet.append(["B", "已支付", "2026-01-02", "=坏金额", "待定"])
        sheet["D4"].data_type = "s"
        sheet.append(["C", None, "2026-01-02", 10, 1])
        sheet.append(["D", "未知码", "2026-01-02", 10, 1])
        report = book.create_sheet("月报")
        report.append(["月份", "GMV"])
        report.append(["2026-01", 100])
        report.append(["错误月份", 101])
        book.save(path)
    opened = verify.fetch(base, "/api/import", {"path": str(path)})
    payload = {"path": str(path), "mode": "excel", "baseline_type": "history", "version": opened["version"],
               "months": opened["months"], "confirmed_fields": {"gmv": verify_formats.RULE},
               "rules": {"gmv": verify_formats.RULE}}
    response = verify.fetch(base, "/api/issues", payload)
    issues = response["issues"]
    for name, count in response["group_rows"].items():
        assert count == len({(i["sheet"], i["row"]) for i in issues if i["condition"] == name})
        assert set(response["group_row_ids"][name]) == {i["row_id"] for i in issues if i["condition"] == name}
    assert sum(response["groups"].values()) == len(issues)
    assert {(i["cell"], i["severity"]) for i in issues} == {
        ("E2", "警告"), ("D4", "阻断"), ("E4", "警告"), ("B5", "阻断"), ("B6", "警告"), ("A3", "阻断")}
    original = verify.fetch(base, "/api/run", payload)
    assert original["issues_total"] == len(original["issues"]) == len(issues)
    assert "D4" in original["metrics"]["gmv"]["blocked"] and original["isolation"]["count"] == 0
    selected = [i["condition"] + (" · A3" if i["cell"] == "A3" else "") for i in issues if i["severity"] == "阻断"]
    run = verify.fetch(base, "/api/run", {**payload, "isolate": selected})
    assert run["metrics"]["gmv"]["rows"][0]["status"] == "通过"
    impact = run["diagnostics"]["impact"][0]
    assert impact["before"] is None and impact["after"] == 100 and impact["direction"] == "不可量化"
    assert "D4" in impact["basis"]
    assert run["isolation"]["count"] == 3 and set(run["isolation"]["fields"]) == {"商品金额", "运费", "订单状态", "月份"}
    assert sum(i["isolated"] for i in run["issues"]) == 4
    saved = verify.fetch(base, f'/api/history/{run["id"]}')
    assert saved["issues"] == run["issues"]
    assert "已隔离 3 行" in server.report_md.render(saved)
    data = server.excel_export.build_export(saved, [["gmv", "2026-01"]])
    with closing(load_workbook(BytesIO(data))) as export:
        assert "已隔离 3 行" in export.active["B4"].value
        value = export["行级问题"]["F8"]
        assert value.value == "=坏金额" and value.data_type == "s"
    reference = folder / "reference.xlsx"
    with closing(Workbook()) as book:
        book.active.title = "月报"
        book.active.append(["月份", "GMV"])
        book.active.append(["2026-01", 100])
        book.save(reference)
    custom = verify.fetch(base, "/api/run", {**payload, "isolate": selected, "baseline_type":"external", "baseline_path": str(reference)})
    baseline = verify.fetch(base, f'/api/history/{custom["baseline"]}')
    assert baseline["isolation"]["count"] == 2
    assert baseline["metrics"]["gmv"]["rows"][0]["status"] == "通过"
    assert verify.fetch(base, "/api/run", payload)["metrics"]["gmv"]["blocked"] == original["metrics"]["gmv"]["blocked"]

    # Cover a group beyond the preview, overlapping cells and row 4 on two sheets.
    with closing(load_workbook(path)) as book:
        for n in range(205):
            book.active.append([f"X{n}", "已支付", "2026-01-02", 1, "待定"])
        book.active.append(["OK", "已支付", "2026-01-02", 100, 0])
        book["月报"].append(["错误月份", 102])
        book.save(path)
    payload["version"] = verify.fetch(base, "/api/import", {"path": str(path)})["version"]
    preview = verify.fetch(base, "/api/issues", payload)
    assert len(preview["issues"]) == 200 and preview["total"] == 212
    cells = {i["cell"]: i for i in preview["issues"]}
    freight = cells["E4"]["condition"]
    ids = set(preview["group_row_ids"][freight])
    assert len(ids) == 207 and cells["D4"]["row_id"] in ids and cells["A4"]["row_id"] not in ids
    chosen = [freight, cells["A4"]["condition"], cells["D4"]["condition"] + " · D4", cells["B5"]["condition"]]
    run = verify.fetch(base, "/api/run", {**payload, "isolate": chosen})
    assert run["isolation"]["count"] == 210 and run["issues_total"] == 212
    saved = verify.fetch(base, f'/api/history/{run["id"]}')
    assert run["issues"] == saved["issues"][:200] and len(saved["issues"]) == saved["issues_total"] == 212
    data = server.excel_export.build_export(saved, [["gmv", "2026-01"]])
    with closing(load_workbook(BytesIO(data))) as export:
        assert export["行级问题"].max_row == 7 + 212


def scope_fixture(path, other_state="已取消", unit="GBP"):
    with closing(Workbook()) as book:
        orders = book.active
        orders.title = "交易"
        orders.append(["订单编号", "交易状态", "下单日期", "商品总额"])
        orders.append(["A", "已支付", "20260112", "£100"])
        orders.append(["B", other_state, "2026-01-13", -15])
        orders.append(["C", "已支付", "2026-02-13", 40])
        items = book.create_sheet("明细")
        items.append(["订单编号", "品类", "数量"])
        items.append(["A", "食品", 8])
        items.append(["B", "食品", -1])
        items.append(["C", "食品", 3])
        report = book.create_sheet("月报")
        report.append(["月份", f"GMV({unit})", "有效订单数"])
        report.append(["2026-01", 85, 2])
        categories = book.create_sheet("品类报表")
        categories.append(["品类", "销量（件）"])
        categories.append(["食品", 7])
        book.save(path)


@contextmanager
def test_cloud():
    profile = {"active":1, "profile_id":"offline", "url":"https://example.com/v1", "model":"test"}
    def reply(provider, settings, instruction, task):
        assert provider == "cloud" and settings[1:] == ("test", "test-secret")
        assert "file_digest" in task and task["data"] and "reports" not in task
        return {"queries":{k:audit.compile_query(k, spec["confirmed_rule"], task["months"])
                           for k, spec in task["metrics"].items()}}
    with patch("cloud_profiles.profiles", return_value=[profile]), \
         patch("cloud_profiles.resolve", return_value={**profile, "api_key":"test-secret"}), \
         patch("model.run_adapter", side_effect=reply) as adapter:
        yield adapter


def verify_file_baselines(base, folder):
    def call(route, data):
        return verify.fetch(base, "/api/" + route, data)

    def reject(route, data, *messages):
        try:
            call(route, data)
        except HTTPError as exc:
            error = json.load(exc)["error"]
            assert exc.code == 400 and all(m in error for m in messages), error
        else:
            raise AssertionError("Invalid baseline accepted")

    damaged = folder / "damaged.xlsx"
    reject("import", {"path": str(damaged)}, "文件读取失败", damaged.name)
    damaged.write_bytes(b"invalid")
    reject("import", {"path": str(damaged)}, "文件读取失败", damaged.name)
    packets = []
    for n in (1, 2):
        path = folder / f"file{n}.xlsx"
        with closing(Workbook()) as book:
            book.active.title = "订单主表"
            book.active.append(["订单号", "订单状态", "下单时间"])
            for i in range(n):
                book.active.append([f"PRIVATE{i}", "已支付", "2026-01-01"])
            sheet = book.create_sheet("月报")
            sheet.append(["月份","有效订单数"])
            sheet.append(["2026-01",9])
            book.save(path)
        data = call("import", {"path":str(path)})
        rules = {"orders":data["rules"]["orders"]}
        packets.append({"path":str(path),"version":data["version"],"mode":"excel","months":data["months"],
                        "rules":rules,"confirmed_fields":rules})
    first, second = packets
    with test_cloud() as adapter:
        default = call("run", first)
        assert default["group_baselines"]["orders"]["2026-01"]["source"] == "自动历史"
        assert call("run", first)["baseline"] == default["id"]
        adapter.assert_not_called()
    with patch("audit.row_issues", side_effect=KeyError("test-key")), redirect_stderr(StringIO()) as log:
        try:
            call("issues", first)
        except HTTPError as error:
            assert error.code == 500 and json.load(error) == {"error": "工作台内部错误，详见启动窗口日志。"}
        else:
            raise AssertionError("Missing internal error response")
        assert "Traceback" in log.getvalue() and "KeyError: 'test-key'" in log.getvalue()
    # Manual paths and browser uploads must work without any cloud profile.
    file = folder / "对照.xlsx"
    with closing(Workbook()) as book:
        book.active.title = "月报"
        book.active.append(["月份", "有效订单数"])
        book.active.append(["2026-01", 1])
        book.save(file)
    request = Request(base + "/api/files/upload", data=file.read_bytes(),
                      headers={"Content-Type":"application/octet-stream", "X-Filename":quote(file.name)})
    with urlopen(request) as response:
        uploaded = json.load(response)["path"]
    for path in [str(file), uploaded]:
        params = {**first, "baseline_type":"external", "baseline_path":path}
        assert call("baselines/preview", params)["values"]["orders"] == {"2026-01":1}
        checked = call("run", params)
        assert checked["group_baselines"]["orders"]["2026-01"]["reported"] == 1
        trace = next(i for i in checked["diagnostics"]["locations"] if i["kind"] == "基线差异")
        assert trace["file"] == file.name and trace["cell"] == "B2" and "减自选基线为 8" in trace["basis"]
    for packet in packets:
        packet["baseline_type"] = "cloud"
    reject("run", first, "检查接口配置错误")
    reject("baselines/export", first, "检查接口配置错误")
    reject("run", {**first, "mode":"simulation_changed"}, "当前报表")
    with test_cloud() as adapter:
        reject("run", {**first, "baseline_profile_id":"stale"}, "已切换")
        for n, packet in enumerate(packets,1):
            run = call("run", packet)
            assert run["group_baselines"]["orders"]["2026-01"]["reported"] == n
            assert "test-secret" not in audit.encode(run)
            assert run["metrics"]["orders"]["rows"][0]["difference"] == str(9-n)
            assert any(t["row"] == 2 and "订单状态" in t["field"] and t["file"] == Path(packet["path"]).name
                       for t in run["diagnostics"]["locations"])
        tasks = [c.args[3] for c in adapter.call_args_list]
        assert len(tasks) == 2 and tasks[0]["file_digest"] != tasks[1]["file_digest"]
        assert [t["data"]["orders"]["rows"] for t in tasks] == [1,2] and "PRIVATE" not in audit.encode(tasks)
        latest = run["id"]
        assert call("issues", {**first,"baseline_profile_id":"offline"})["baseline_cached"]
        cached = call("baselines/preview", first)
        assert cached["values"]["orders"] == {"2026-01":1} and adapter.call_count == 2
        # A changed rule cannot reuse a successful baseline. Failed requests must never populate the cache.
        revised = {"orders":{**first["rules"]["orders"], "deduplicate":not first["rules"]["orders"]["deduplicate"]}}
        first = {**first, "rules":revised, "confirmed_fields":revised}
        reject("run", {**first, "baseline_cache_only":True}, "失效")
        adapter.side_effect = ValueError("HTTP 503")
        reject("run", first, "file1.xlsx", "检查调用失败", "503")
        reject("baselines/export", first, "检查调用失败")
        adapter.side_effect = None
        for reply, error in [({}, "响应无效"), ({"sql":"DELETE FROM orders"}, "查询失败"),
                             ({"sql":"SELECT '2026-01' AS bucket, 1 AS value"}, "未读取")]:
            adapter.return_value = {"queries":{"orders":reply["sql"]}} if reply else reply
            reject("baselines/preview", first, "file1.xlsx", error)
        assert verify.fetch(base, "/api/history")[0]["id"] == latest
        changed = {**second, "rules":revised, "confirmed_fields":revised, "baseline_profile_id":"offline"}
        sql = "SELECT substr(下单时间,1,7) AS bucket, COUNT(*)+1 AS value FROM orders GROUP BY bucket"
        adapter.return_value = {"queries":{"orders":sql}}
        different = call("run", changed)
        check = different["metrics"]["orders"]["cloud_baseline"]
        assert not check["reused"] and check["metric"] == "orders"
        assert check["sql"] == sql and check["sql_hash"] == audit.fingerprint(sql)
        assert check["findings"] == audit.compare({"2026-01":2}, {"2026-01":3}, 0)
        assert not different["drift"] and different["group_baselines"]["orders"]["2026-01"]["reason"]
    with test_cloud() as adapter, ThreadPoolExecutor(2) as pool:
        list(pool.map(lambda _: call("baselines/preview", first), range(2)))
        assert adapter.call_count == 1
        path = Path(first["path"])
        with closing(load_workbook(path)) as book:
            book.active.append(["NEW", "已支付", "2026-01-01"])
            book.save(path)
        first["version"] = call("import", {"path":str(path)})["version"]
        assert call("baselines/preview", first)["values"]["orders"]["2026-01"] == 2
        assert adapter.call_count == 2
    return changed, check


def verify_scope(base, folder, run_store):
    def call(route, payload=None):
        return verify.fetch(base, "/api/" + route, payload)

    def submit(**override):
        return call("run", {**payload, **override})

    def reject(message, **override):
        try:
            submit(**override)
        except HTTPError as exc:
            assert exc.code == 400 and message in json.load(exc)["error"]
        else:
            raise AssertionError("未确认仍可运行")

    path = folder / "scope.xlsx"
    other = folder / "renamed.xlsx"
    scope_fixture(path)
    opened = call("import", {"path": str(path)})
    assert opened["recognition"]["07"]["status"] == "已识别"
    assert opened["units"]["07"]["GMV(元)"] == "GBP"
    assert opened["period"]["detail_only"] == ["2026-02"]
    assert opened["period"]["report"] == ["2026-01"]
    rules = {k: opened["rules"][k] for k in ("gmv", "orders", "units")}
    rules["gmv"]["refund_cutoff"] = "none"
    payload = {"path": str(path), "version": opened["version"], "rules": rules, "mode": "excel", "baseline_type": "history",
               "timing": {"timezone": "UTC+08:00", "status": "2026-02-28T20:00"}}
    reject("稽核期间")
    payload["months"] = opened["months"]
    reject("逐项确认")
    strict = submit(strict_evidence=True)
    assert all("无依据即阻断" in strict["metrics"][k]["blocked"] for k in rules)
    assert strict["gaps"] and strict["strict_evidence"]
    payload["confirmed_fields"] = rules
    full = submit()
    assert full["metrics"]["orders"]["rows"][1]["status"] == "报表缺行"
    payload["months"] = ["2026-01"]
    jan = submit()
    assert jan["period"]["excluded"] == ["2026-02"]
    assert "跨期" in jan["group_baselines"]["units"]["食品"]["reason"]
    assert not any(d["metric"] == "units" for d in jan["drift"])
    assert audit.run_definitions(jan)["gmv"]["unit"] == "GBP"
    assert "无文档依据" in server.report_md.render(jan) and "UTC+08:00" in server.report_md.render(jan)
    for key, change in (("orders", "1"), ("gmv", "15.00"), ("units", "1")):
        trial = next(t for t in jan["metrics"][key]["trials"] if "已确认状态+已取消" in t["title"])
        assert trial["state"] == "可复现" and trial["reductions"][trial["matched"][0]] == change
        assert len(jan["metrics"][key]["trials"]) <= audit.MAX_TRIALS
    assert jan["rules"] == rules
    with test_cloud() as adapter:
        out = call("baselines/export", {**payload, "model": True})
        assert adapter.call_count == 1 and adapter.call_args.args[3]["metrics"].keys() == rules.keys()
    with closing(load_workbook(out["path"])) as book:
        assert book["07_月度基线"]["B1"].value == "GMV(GBP)"
        assert book["07_月度基线"]["B2"].value == 100
        assert book["08_品类基线"]["B2"].value == 8
        assert "云端模型基线" in book["基线说明"]["B1"].value
    paired = submit(baseline_path=out["path"], baseline_type="external")
    ref = call("history/" + str(paired["baseline"]))
    assert "云端模型基线" in paired["group_baselines"]["gmv"]["2026-01"]["source"]
    with closing(load_workbook(BytesIO(server.excel_export.build_export(paired, [["gmv", "2026-01"]])))) as book:
        assert book["筛查结果"]["O8"].value == "GBP"
        assert "云端模型基线" in book["筛查结果"]["P8"].value
        assert "排除明细月份 2026-02" in book["筛查结果"]["B5"].value
        summary = list(book["运行说明"].values)
        assert any("缺少文档依据" in row for row in summary) and any("UTC+08:00" in row for row in summary)
    assert "云端模型基线" in server.report_md.render(paired)
    for key in rules:
        row = ref["metrics"][key]["rows"][0]
        assert row["status"] == "通过" and row["expected"] == jan["metrics"][key]["rows"][0]["expected"]
    with test_cloud() as adapter:
        one = call("baselines/export", {**payload, "rules": {"orders": rules["orders"]}})
        adapter.assert_not_called()
    with closing(load_workbook(one["path"])) as book:
        assert "08_品类基线" not in book.sheetnames and book["07_月度基线"].max_column == 2
    with test_cloud() as adapter:
        local = submit(baseline_type="cloud")
        adapter.assert_not_called()
    assert local["group_baselines"]["orders"]["2026-01"]["reported"] == 1
    sql = {"orders": "SELECT '2026-01' AS bucket, 2 AS value"}
    business = submit(baseline_type="business", report_sql=sql)
    assert business["group_baselines"]["orders"]["2026-01"]["reported"] == 2
    assert business["group_baselines"]["units"]["食品"]["reason"]
    absent = submit(baseline_type="business", report_sql={"units": "SELECT '其他' AS bucket, 0 AS value"})
    assert absent["group_baselines"]["units"]["食品"]["reason"] == "无基线"
    assert not any(d["metric"] == "units" and d["bucket"] == "食品" for d in absent["drift"])
    snap = call("baselines/freeze", {"run_id": jan["id"], "confirmed_by": "复核员", "note": "一月"})
    assert call("baselines")[0]["id"] == snap["id"]
    scope_fixture(other, "撤销交易")
    second = call("import", {"path": str(other)})
    payload.update(path=str(other), version=second["version"], baseline_type="snapshot", snapshot_id=snap["id"])
    preview = call("baselines/preview", payload)
    assert preview["metrics"]["gmv"]["coverage"] == 1 and preview["frozen"]["confirmed_by"] == "复核员"
    same = submit()
    assert same["baseline"] == jan["id"] and not same["drift"]
    assert any("撤销交易" in t["title"] for t in same["metrics"]["orders"]["trials"])
    later = submit(months=["2026-02"])
    assert not later["drift"] and "跨期/不可比" in later["group_baselines"]["units"]["食品"]["reason"]
    assert "2026-02" in later["baseline_info"]["metrics"]["orders"]["reason"]
    revised = submit(rules={**rules, "orders": {**rules["orders"], "deduplicate": False}})
    assert "口径变更" in revised["group_baselines"]["orders"]["2026-01"]["reason"]
    assert not revised["drift"]
    with closing(server.get_db(run_store)) as db, db:
        old = db.execute("""INSERT INTO runs(created,name,mode,source_hash,rule_hash,engine,result)
            SELECT created,name,mode,source_hash,rule_hash,engine,
            json_remove(result,'$.group_baselines','$.reports_hash','$.metric_snapshot')
            FROM runs WHERE id=?""", (jan["id"],)).lastrowid
    legacy = call("history/" + str(old))
    reason = legacy["group_baselines"]["gmv"]["2026-01"]["reason"]
    assert "不可验证" in reason and "报表指纹" in reason and "口径版本" in reason
    assert "不可验证" in server.report_md.render(legacy)
    with closing(server.get_db(run_store)) as db:
        assert "group_baselines" not in json.loads(db.execute("SELECT result FROM runs WHERE id=?", (old,)).fetchone()[0])
    with closing(load_workbook(other)) as book:
        book["月报"]["D1"] = "GMV（元）"
        book.save(other)
    conflict = call("import", {"path": str(other)})
    assert "GMV(元)" not in conflict["layout"]["07"]["fields"]
    fields = conflict["recognition"]["07"]["conflicts"][0]["fields"]
    assert [c["unit"] for c in fields["GMV(元)"]["columns"]] == ["GBP", "元"]
    ties = call("import", {"path": str(folder / "ambiguous.xlsx")})["recognition"]
    assert ties["03"]["status"] == "歧义" and len(ties["03"]["candidates"]) == 2
    assert ties["04"]["status"] == "未识别" and "数量" in ties["04"]["missing"]


def retail_fixture(path):
    with closing(Workbook()) as book:
        orders = book.active
        orders.title = "订单主表"
        orders.append(["订单编号", "交易状态", "下单日期", "商品总额(元)", "国家", "币种", "客户ID"])
        orders.append(["A", "已支付", "2026-01-01", 125, "中国", "CNY", "甲"])
        orders.append(["B", "未知渠道", "2026-03-01", 0, "美国", "USD", "乙"])
        items = book.create_sheet("订单明细")
        items.append(["订单编号", "商品编号", "数量", "品类", "行金额(元)", "单价", "country", "currency", "customer_id"])
        items.append(["A", "111", 5, "食品", 100, 20, "中国", "CNY", "甲"])
        items.append(["A", "POST", 2, "食品", 20, 10, "美国", "USD", "乙"])
        items.append(["A", "M", -1, "食品", -5, 0])
        items.append(["A", "DOT", 1, "食品", 10, None])
        for _ in range(2):
            items.append(["X", "SKU-A", 1, "孤儿", 1, 1])
        refunds = book.create_sheet("退款记录")
        refunds.append(["订单号", "退款时间", "退款金额"])
        refunds.append(["Y", "无法解析", 10])
        refunds.append(["Z", "2099-01-01", 3])
        report = book.create_sheet("月报")
        report.append(["月份", "GMV(元)", "有效订单数"])
        report.append(["2026-01", 100, 1])
        categories = book.create_sheet("品类报表")
        categories.append(["品类", "销量（件）"])
        categories.append(["食品", 5])
        book.save(path)


def verify_quality(base, folder):
    path = folder / "quality.xlsx"
    retail_fixture(path)
    def call(route, payload=None):
        return verify.fetch(base, "/api/" + route, payload)

    opened = call("import", {"path": str(path)})
    q = opened["quality"]
    assert not q["repeat"] and call("import", {"path": str(path)})["quality"]["repeat"]
    assert q["statuses"] == {"已支付": 1, "未知渠道": 1}
    assert q["paid"] == {"明细": 4, "零或空单价": 2, "负数量": 1, "POST": 1}
    assert q["numbers"]["数量"]["min"] == -1 and q["dates"]["下单时间"]["gaps"] == ["2026-02"]
    for name in ("负数量", "负金额", "零单价", "空单价", "孤儿明细", "孤儿退款", "未来日期", "日期解析失败",
                 "月份缺口", "未知或空状态", "同一订单多国家", "同一订单多客户", "同一订单多币种", "重复明细行"):
        check = q["checks"][name]
        assert check["count"] == (2 if name in ("孤儿明细", "孤儿退款") else 1), check
        assert check["samples"][0]["cell"] and check["samples"][0]["condition"]
    assert {k:v[0] for k,v in q["codes"].items()} == {"M":"调整", "DOT":"运费", "POST":"运费", "SKU-A":"商品"}
    rules = {k:opened["rules"][k] for k in ("gmv", "units")}
    rules["gmv"]["refund_cutoff"] = "none"
    rules["units"]["category_source"] = "items"
    packet = {"path":str(path), "rules":rules, "version":opened["version"], "months":["2026-01"],
              "confirmed_fields":rules, "mode":"excel", "baseline_type":"history"}
    skip = ["运费", "调整", "费用"]
    def run(**policy):
        return call("run", {**packet, "item_policy":policy})
    def values(result):
        return tuple(result["metrics"][key]["rows"][0]["expected"] for key in ("gmv", "units"))
    original = run()
    assert values(original) == (125, 7) and original["quality"]["repeat"]
    assert values(run(gmv=skip)) == (100, 7)
    assert values(run(units=skip)) == (125, 5)
    assert values(run(gmv=skip, units=skip, classes={"DOT":"商品"})) == (110, 6)
    passed = run(gmv=skip, units=skip)
    assert values(passed) == (100, 5) and "100.0%" in passed["conclusion"]["summary"]
    assert "未覆盖" in passed["conclusion"]["scope"] and "未选指标" in passed["conclusion"]["scope"]
    assert len(original["conclusion"]["top"]) == 2
    with test_cloud() as adapter:
        first = {**packet, "baseline_type":"cloud","baseline_profile_id":"offline"}
        assert not call("issues", first)["baseline_cached"]
        assert call("baselines/preview", first)["values"]["units"]["食品"] == 7
        assert adapter.call_count == 1
        selected = [i["condition"] for i in original["issues"] if i["cell"] == "C4"]
        isolated = {**first, "isolate":selected, "baseline_cache_only":True}
        assert call("issues", isolated)["baseline_cached"]
        compared_ids = []
        for params, expected in [(isolated,8), (first,7), (isolated,8)]:
            compared = call("run", params)
            compared_ids.append(compared["id"])
            assert compared["group_baselines"]["units"]["食品"]["reported"] == 7
            assert compared["metrics"]["units"]["rows"][0]["expected"] == expected
            assert "未调用 API" in compared["engine"]
            if expected == 8:
                drift = next(row for row in compared["drift"] if row["metric"] == "units")
                assert drift["before_expected"] == 7 and drift["after_expected"] == 8
        matrix = call("history/compare", {"run_ids": compared_ids})
        assert matrix["ids"] == [compared_ids[1], compared_ids[0], compared_ids[2]]
        units = next(row for row in matrix["rows"] if row["metric"] == "units")
        before, after, again = units["values"]
        assert before["expected"].startswith("7") and after["expected"].startswith("8"), units
        assert after == again and after["change"].startswith("+1") and after["gap"].startswith("扩大 1"), units
        other_policy = call("history/compare", {"run_ids": [original["id"], passed["id"]]})
        assert all(row["values"][1].get("reason") == "指标口径不同" for row in other_policy["rows"]), other_policy
        out = call("baselines/export", isolated)
        with closing(load_workbook(out["path"])) as book:
            assert book["08_品类基线"]["B2"].value == 7
            assert any(r[0] == "品类销量基线" and r[1] == "未隔离" for r in book["基线说明"].values)
        assert adapter.call_count == 1
        # New period, first calculation with isolation. Reversing the choice must keep that first value.
        other = {**first, "months":opened["months"]}
        initial = call("run", {**other, "isolate":selected})
        restored = call("run", other)
        for run_data in [initial, restored]:
            assert run_data["group_baselines"]["units"]["食品"]["reported"] == 8
            assert run_data["cloud_origin"]["isolation"]["units"]["count"] == 1
        assert restored["metrics"]["units"]["rows"][0]["expected"] == 7
        periods = call("history/compare", {"run_ids": [compared_ids[1], restored["id"]]})
        assert any(row["values"][1].get("reason") == "期间不同" for row in periods["rows"])
        history = call("history")
        different = next(r for r in history if r["name"] != original["name"] and r["mode"] == "excel")
        for invalid in [[original["id"], different["id"]], [original["id"]]*2, [original["id"]], [1, 999999]]:
            try:
                call("history/compare", {"run_ids": invalid})
            except HTTPError as error:
                assert error.code == 400
            else:
                raise AssertionError(invalid)
        assert adapter.call_count == 2
    isolated_only = call("history/compare", {"run_ids": [compared_ids[2], compared_ids[0]]})
    assert isolated_only["ids"] == [compared_ids[0], compared_ids[2]]
    for cell, before, after, change, delta in [("C4",7,8,"上升","1"), ("F5",7,6,"下降","-1")]:
        issue = next(i for i in original["issues"] if i["cell"] == cell)
        selected = [issue["condition"] + " · " + cell]
        diagnostic = call("run", {**packet, "isolate":selected})
        impact, = diagnostic["diagnostics"]["impact"]
        matrix = call("history/compare", {"run_ids": [original["id"], diagnostic["id"]]})
        values = next(row["values"] for row in matrix["rows"] if row["metric"] == "units")
        assert values[1]["gap"].startswith("扩大 1" if cell == "C4" else "缩小 1"), values
        assert [impact[k] for k in ("metric","before","after","direction","delta")] == ["units",before,after,change,delta]
        assert cell in impact["basis"] and len(impact["basis"]) < 36
        assert ("抵减了 1 件" if change == "上升" else "计入 1 件") in impact["basis"]
        assert any(i["file"] == path.name and i["sheet"] == "品类报表" and i["cell"] == "B2"
                   and i["value"] == 5 for i in diagnostic["diagnostics"]["locations"])
        assert "偏差定位" in report_md.render(diagnostic)
        with closing(load_workbook(BytesIO(excel_export.build_export(diagnostic, [["units","食品"]])))) as export:
            assert export["隔离影响"]["G8"].value == change and export["偏差定位"]["E8"].value == path.name
            assert all(r[1] == "品类销量" for r in export["偏差定位"].iter_rows(min_row=8,values_only=True))
    def report(identity):
        return call(f"history/{identity}")
    def row(result):
        return result["metrics"]["gmv"]["rows"][0]
    call("verdict", {"run_id":original["id"], "metric":"gmv", "bucket":"2026-01", "verdict":"已修复"})
    marked = report(original["id"])
    assert row(marked)["retest"]["status"] == "待复验"
    assert marked["conclusion"]["awaiting"] == 1 and "复跑" in marked["conclusion"]["action"]
    assert "retest" not in row(run(gmv=skip))
    assert run(gmv=skip)["unverifiable"][0]["status"] == "无法复验"
    assert row(report(original["id"]))["retest"]["status"] == "无法复验"
    assert "retest" not in row(call("run", {**packet, "months":opened["months"]}))
    again = run()
    assert row(again)["retest"]["status"] == "复验未通过"
    assert row(report(original["id"]))["retest"]["run_id"] == again["id"]
    with closing(load_workbook(path)) as book:
        book["月报"]["B2"] = 125
        book.save(path)
    packet["version"] = call("import", {"path":str(path)})["version"]
    final = run()
    assert final["comparison_key"] != original["comparison_key"]
    try:
        call("history/compare", {"run_ids": [original["id"], final["id"]]})
    except HTTPError as error:
        assert error.code == 400
    else:
        raise AssertionError("同名文件内容发生变化后不能混合对比")
    assert row(final)["retest"] == row(report(original["id"]))["retest"] == {
        "status":"已复验", "original":original["id"], "run_id":final["id"]}
    assert row(report(again["id"]))["retest"]["status"] == "复验未通过"
    with closing(load_workbook(path)) as book:
        book["订单明细"]["E2"] = 94
        book.save(path)
    packet["version"] = call("import", {"path":str(path)})["version"]
    assert "明细合计不符" in run(gmv=skip)["metrics"]["gmv"]["blocked"]
    from urllib.request import urlopen
    with urlopen(base + "/api/markdown/" + str(final["id"])) as response:
        text = response.read().decode()
        assert "已复验" in text and "建议动作" in text and "复验条件" in text and "稽核结论" in text
        assert all(f"#run-{identity}" in text for identity in (final["id"], original["id"]))


def verify_datasets(base, folder):
    def call(route, data):
        return verify.fetch(base, "/api/" + route, data)

    def sources(month, change=False):
        orders = folder / f"订单{month}月.csv"
        amount = "新金额" if change else "收款"
        orders.write_text(f"订单号,下单时间,订单状态,{amount}\n"
                          f'001,2026{month}02,１,"1,234.56"\n002,2026{month}02,2,10\n'
                          f"003,2026{month}02,3,3\n004,2026{month}02,ＰａＩＤ,1\n", encoding="gb18030")
        items = folder / f"明细{month}月.tsv"
        items.write_text("订单号\t品类\t数量\n001\t食品\t3\n004\t食品\t1\n", encoding="utf-8-sig")
        report = folder / f"月报{month}月.csv"
        report.write_text(f"月份,GMV,有效订单数\n2026-{month},1235.56,2\n", encoding="utf-8")
        files = {"path":"\n".join(map(str, (orders, items, report)))}
        preview = call("files/preview", files)
        assert [s["reader"] for s in preview["sheets"]] == ["gb18030", "utf-8-sig", "utf-8"]
        assert preview["sheets"][0]["rows"][1] == ["001", f"2026{month}02", "１", "1,234.56"]
        return {**files, "preview_digest":preview["digest"]}

    data = sources("01")
    try:
        call("import", {**data, "preview_digest":"old"})
    except HTTPError as e:
        assert "预览" in json.load(e)["error"]
    else:
        raise AssertionError("未确认文本来源")
    opened = call("import", data)
    assert call("preflight", data)["layout"] == opened["layout"]
    assert opened["layout"]["04"]["fields"]["数量"] == 3
    layout = opened["layout"]
    layout["03"]["fields"]["商品金额"] = 4
    opened = call("import", {**data, "mapping":layout, "save_mapping":True})
    states = {"1":"已支付", "2":"已取消", "3":"已退款", "paid":"已支付"}
    rules = {"gmv":verify_formats.RULE, "orders":{k:verify_formats.RULE[k] for k in ("time_field","states","deduplicate")}}
    packet = {**data, "mapping":layout, "version":opened["version"], "mode":"excel", "baseline_type":"history", "rules":rules,
              "months":opened["months"], "confirmed_fields":rules, "state_mapping":states, "gmv_unit":"GBP"}
    run = call("run", packet)
    assert run["state_mapping"]["after"] == {"已支付":2, "已取消":1, "已退款":1}
    assert run["state_mapping"]["before"]["ＰａＩＤ"] == 1 and run["state_mapping"]["mapping"] == states
    assert audit.run_definitions(run)["gmv"]["unit"] == "GBP"
    assert [(run["metrics"][k]["rows"][0]["status"],run["metrics"][k]["rows"][0]["expected"])
            for k in rules] == [("通过",1235.56),("通过",2)]
    assert "映射后" in server.report_md.render(run)
    with test_cloud():
        cloud_run = call("run", {**packet, "baseline_type":"cloud"})
    exported = call("baselines/export", {"run_id":cloud_run["id"]})
    with closing(load_workbook(exported["path"])) as book:
        assert book["07_月度基线"]["B2"].value == 1235.56
        assert any(row[0] == "映射后行数" for row in book["基线说明"].values)
    changed = call("run", {**packet,"state_mapping":{**states,"2":"已退款"}})
    assert "口径变更" in changed["group_baselines"]["gmv"]["2026-01"]["reason"] and not changed["drift"]
    again = call("import", data)
    assert again["quality"]["statuses"] == run["state_mapping"]["before"]
    feb = sources("02")
    second = call("import", feb)
    assert call("preflight", feb)["layout"] == second["layout"]
    assert second["layout"]["03"]["fields"]["商品金额"] == 4 and "复用" in second["plan_status"]
    changed = call("import", sources("03", True))
    assert changed["mapping_changed"] == ["订单主表"] and not changed["version"]
    assert "商品金额" not in changed["layout"]["03"]["fields"]
    items = folder / "items.csv"
    items.write_text("订单编号,品类,数量\n001,办公用品,3\n004,办公用品,2", encoding="utf-8")
    files = {"path":data["path"].splitlines()[0] + "\n" + str(items)}
    files["preview_digest"] = call("files/preview",files)["digest"]
    opened = call("import",files)
    rule = {"units":{"time_field":"下单时间","states":["已支付"],"deduplicate":True,"category_source":"items"}}
    packet = {**files,"version":opened["version"],"months":opened["months"],"state_mapping":states,
              "rules":rule,"confirmed_fields":rule}
    with test_cloud():
        summary = call("baselines/preview",{**packet,"mode":"source","baseline_type":"cloud"})
    assert summary["values"]["units"]["办公用品"] == 5
    assert "品类报表" in call("run",{**packet,"mode":"excel", "baseline_type":"history"})["metrics"]["units"]["blocked"]


def verify_confirmations(base, folder):
    path = folder / "dates.xlsx"
    verify_formats.make_case(path, day="03/04/2026", amount="1,234", month="2026-03", reported=1234)

    def call(route, data):
        return verify.fetch(base, "/api/" + route, {"path":str(path), **data})

    def rejected(payload, text):
        try:
            call("run", payload)
        except HTTPError as error:
            assert text in json.load(error)["error"]
        else:
            raise AssertionError("未确认的格式或口径被接受")

    opened = call("import", {})
    assert {s["cell"] for s in opened["format_risks"]["03"].values()} == {"C3", "D3"}
    rules = {"gmv":verify_formats.RULE}
    packet = {"rules":rules, "confirmed_fields":rules, "mode":"excel", "baseline_type":"history", "months":["2026-03"],
              "version":opened["version"]}
    rejected(packet, "格式有歧义")
    layout = opened["layout"]
    layout["03"].update(decimal="dot", date_order="mdy")
    opened = call("import", {"mapping":layout})
    packet.update(mapping=layout, version=opened["version"])
    assert not opened["format_risks"]
    sql = "SELECT '2026-03' AS bucket,1234 AS value UNION ALL SELECT '2026-04',99"
    run = call("run", {**packet,"report_sql":{"gmv":sql}})
    assert run["metrics"]["gmv"]["rows"][0]["status"] == "通过"
    assert run["metrics"]["gmv"]["sql_checks"]["business"]["rule"]["different"] == 0
    assert "月/日/年" in server.report_md.render(run)
    layout["03"].update(decimal="comma",date_order="dmy")
    opened = call("import", {"mapping":layout})
    assert opened["period"]["detail"] == ["2026-04"]
    run = call("run", {**packet,"version":opened["version"],"months":["2026-04"]})
    assert run["metrics"]["gmv"]["rows"][0]["expected"] == 1.234
    assert run["period"]["excluded_report"] == ["2026-03"]
    assert audit.numeric("1.234,56","dot") == "1.234,56"
    assert audit.numeric("1.234,56","comma") == 1234.56
    assert audit.layout.split_unit("成交金额(净额)") == ("成交金额(净额)", "")
    assert audit.layout.split_unit("成交金额(NET)") == ("成交金额(NET)", "")
    verify_formats.make_case(path, amount=1234.56)
    note = "GMV：按下单时间归属；状态仅含「已支付」；不扣退款。"
    opened = call("import", {"document":note})
    assert opened["extracted"]["gmv"]["refund_cutoff"]["state"] == "已识别"
    revised = {"gmv":{**verify_formats.RULE, "refund_cutoff":"snapshot"}}
    rejected({"months":opened["months"],"version":opened["version"],"rules":revised,"confirmed_fields":rules,
              "mode":"excel", "baseline_type":"history","document":note}, "逐项确认")

    with closing(load_workbook(path)) as book:
        book["交易"]["E1"] = "币种"
        book["交易"]["E3"] = "GBP"
        book["交易"].append(["Y", "已支付", "2026-01-02", 0, "USD"])
        book.save(path)
    opened = call("import", {})
    result = call("run", {"months":opened["months"],"version":opened["version"],"rules":rules,
                          "confirmed_fields":rules,"mode":"excel", "baseline_type":"history","gmv_unit":"GBP"})
    assert "跨币种" in result["metrics"]["gmv"]["blocked"]


def verify_cache(path):
    original = audit.load_input(str(path))
    cache = server.WorkbookCache()
    with patch.object(workbook_reader, "FAST_BYTES", 0), patch.object(audit, "load_input", wraps=audit.load_input) as read:
        assert workbook_reader.plain_workbook(path)
        with ThreadPoolExecutor(3) as pool:
            books = list(pool.map(cache.load, [str(path)] * 3))
        assert read.call_count == 1 and all(book == original for book in books)
        books[0]["documents"]["test"] = {}
        mapping = {key: original["layout"].get(key) for key in audit.ROLE_FIELDS}
        assert cache.load(str(path), mapping) == original and read.call_count == 1
        assert "03" not in cache.load(str(path), {"03": None})["layout"]
        assert cache.load(str(path)) == original and read.call_count == 3
        stat = path.stat()
        with ZipFile(path) as src, ZipFile(path.with_suffix(".tmp"), "w", ZIP_STORED) as dest:
            for name in src.namelist():
                dest.writestr(name, src.read(name).replace(b"A0001", b"B0001"))
        path.with_suffix(".tmp").replace(path)
        os.utime(path, ns=(stat.st_atime_ns, stat.st_mtime_ns))
        assert path.stat().st_size == stat.st_size
        assert cache.load(str(path))["source_hash"] != original["source_hash"] and read.call_count == 4
        with patch.dict(audit.DEFINITIONS["orders"], {"revision": 99}):
            cache.load(str(path))
            assert read.call_count == 5
        with patch.object(server, "file_digest") as digest:
            digest.return_value.digest.side_effect = [b"before", b"after"]
            try:
                cache.load(str(path))
            except ValueError as exc:
                assert "读取期间" in str(exc)
            else:
                raise AssertionError("Changed file cached during parsing")
    error_path = path.with_name("errors.xlsx")
    with closing(Workbook()) as book:
        book.active.append(["order_id", "订单状态", "下单时间", "商品金额"])
        book.active.append(["B1", "已支付", "2026-01-05", "#N/A"])
        book.save(error_path)
    with patch.object(workbook_reader, "FAST_BYTES", 0):
        assert audit.load_input(str(error_path))["sources"]["orders"][0][4] == "#N/A"
    with closing(audit.make_db(original)) as db:
        assert db.execute("PRAGMA query_only").fetchone() == (1,)
        assert {r[0] for r in db.execute("SELECT name FROM sqlite_master WHERE type='index'")} >= {
            "idx_products_product_id", "idx_items_order_id", "idx_items_product_id", "idx_orders_order_id"}
        for sql in ("DELETE FROM orders", "SELECT sql FROM sqlite_master", "ATTACH DATABASE ':memory:' AS other"):
            try:
                audit.query(db, sql)
            except sqlite3.DatabaseError:
                continue
            raise AssertionError("Unexpected query accepted")


def verify_report_outputs():
    bucket = "2026-01"
    metric = {"rows": [{**row, "cells": ["月报!B2"]} for row in
                       audit.compare({bucket: 0.039657}, {bucket: 0.357985}, 6)]}
    run = {"id": 1, "mode": "excel", "created": "2026-02-01", "engine": "本地", "name": "测试",
           "months": [bucket], "metrics": {"conversion": metric}, "rules": {"conversion": {}},
           "risks": [], "drift": [], "issues": [
               {"severity": "提示", "sheet": "月报", "cell": f"B{i}", "field": "状态", "raw": "原始内容",
                "problem": "检查状态", "action": "核对", "isolated": False} for i in range(1, 11)]}
    card = audit_summary.conclusion(run)
    assert card["status"] == "存在偏差" and card["important"] == 1
    assert card["metrics"][0]["delta"] == card["top"][0][2] == "+31.8328 个百分点"
    text = report_md.render(run)
    assert "+31.8328 个百分点" in text and "35.7985%" in text and "原始内容" not in text
    assert "检查状态 | 10" in text and "B4" not in text and text.index("建议动作") < text.index("附录")
    content = excel_export.build_export(run, [["conversion", bucket]])
    with closing(load_workbook(BytesIO(content))) as book:
        sheet = book["筛查结果"]
        assert sheet["G8"].value == 0.318328 and sheet.column_dimensions["G"].hidden
        assert sheet["R8"].value == 31.8328 and "百分点" in sheet["R8"].number_format
        assert sheet["E8"].number_format == "0.0000%" and book["行级问题"].max_row == 17
    metric["rows"].extend(audit.compare({"2026-02": 0.1}, {}, 6))
    card = audit_summary.conclusion(run)
    assert card["status"] == "存在阻断" and card["stopped"] == 1 and "2026-02" in card["actions"][0]
    assert sorted(metric["rows"], key=audit_summary.row_priority)[0]["status"] == "报表缺行"
    run["metrics"]["conversion"] = {"blocked": "口径未确认"}
    card = audit_summary.conclusion(run)
    assert card["status"] == "无法完成" and not card["groups"] and "口径未确认" in card["blocked"][0]


def main():
    if not __debug__:
        raise RuntimeError("Run with assertions enabled")
    with TemporaryDirectory(dir=Path.cwd()) as d, server.DashboardServer(("127.0.0.1", 0), server.Dashboard) as http:
        folder = Path(d)
        path = fixture(folder)
        verify_report_outputs()
        verify_cache(path)
        verify_formats.matrix(folder)
        http.reports_dir = folder / "reports"
        http.history_path = history = folder / "test.sqlite3"
        base = f"http://127.0.0.1:{http.server_port}"
        thread = Thread(target=http.serve_forever, daemon=True)
        thread.start()
        try:
            verify_preflight(base, http, path)
            changed, check = verify_file_baselines(base, folder)
            verify_isolation(base, folder)
            verify_scope(base, folder, http.run_store)
            verify_quality(base, folder)
            verify_datasets(base, folder)
            verify_confirmations(base, folder)
            verify.verify_model_numbers(history)
            verify.verify_cloud(base, verify.verify_flexible_input(base, history), history)
            verify.verify_unmapped_workbook(base, history)
            verify.verify_cloud_workbook(base, str(path), history)
            verify.verify_deepseek(base, history)
            verify.verify_cloud_profiles(base, http, history)
            assert server.get_history(http.run_store) and not server.get_history(history)
        finally:
            http.shutdown()
            thread.join()
        with server.DashboardServer(("127.0.0.1", 0), server.Dashboard) as fresh, test_cloud() as adapter:
            fresh.history_path = history
            assert not server.get_history(fresh.run_store)
            base = f"http://127.0.0.1:{fresh.server_port}"
            thread = Thread(target=fresh.serve_forever, daemon=True)
            thread.start()
            try:
                assert verify.fetch(base, "/api/issues", changed)["baseline_cached"]
                reused = verify.fetch(base, "/api/run", {**changed, "baseline_cache_only":True})
                assert "未调用 API" in reused["engine"]
                assert reused["metrics"]["orders"]["cloud_baseline"] == {**check, "reused":True}
                adapter.assert_not_called()
            finally:
                fresh.shutdown()
                thread.join()
    print("Generated workbook, cache, SQL, HTTP, AI citations, retries and cloud tests passed.")


if __name__ == "__main__":
    main()
