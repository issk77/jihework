"""无外部数据依赖的主回归套件：识别快照、格式、多文件分片、口径、基线、复验、HTTP 与离线模型检查。"""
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
import subprocess
import sys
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


def verify_replay(base, run, paths):
    """Only the separate recipient process may open source files or run saved SQL."""
    payload = {"kind": "html", "run_id": run["id"]}
    with patch("audit.query", side_effect=AssertionError), patch("audit.load_input", side_effect=AssertionError):
        info = verify.fetch(base, "/api/export/preview", payload)
        assert set(info) == {"stamp", "lines"} and "清洗脚本" in "".join(info["lines"])
        request = Request(base + "/api/export", headers={"Content-Type": "application/json",
                          "X-Audit-Confirmed": info["stamp"]}, data=audit.encode(payload).encode())
        with urlopen(request) as response:
            data = json.load(response)
        with urlopen(verify.confirmed_export(base, run["id"])) as response:
            md = response.read().decode()
    report = data["report"]
    assert "input_ref" not in report and "replay" not in run
    script = report["replay"]["script"]
    assert script in md and str(Path(paths[0]).parent) not in script
    for q in report["conclusion"]["queries"]:
        assert q["sql"] in md and q["fingerprint"] == audit.fingerprint(q["sql"]) and q["fingerprint"] in md
    result = subprocess.run([sys.executable, "-B", "-X", "utf8", "-", *paths], input=script.encode(),
                            stdout=subprocess.PIPE, check=True)
    actual = {key: json.loads(values) for key, values in
              (line.split(" ", 1) for line in result.stdout.decode().splitlines())}
    assert actual == {k: {r["bucket"]: r["expected"] for r in v["rows"] if r["expected"] is not None}
                      for k, v in run["metrics"].items() if "rows" in v}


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
    blocked = verify.fetch(base, "/api/run", payload)
    assert blocked["conclusion"]["groups"] == 0 and blocked["issues_total"] == 212
    request = verify.confirmed_export(base, blocked["id"], [])
    with urlopen(request, timeout=10) as response, closing(load_workbook(BytesIO(response.read()))) as export:
        assert export.active.title == "行级问题" and export.active.max_row == 7 + 212
    chosen = [freight, cells["A4"]["condition"], cells["D4"]["condition"] + " · D4", cells["B5"]["condition"]]
    run = verify.fetch(base, "/api/run", {**payload, "isolate": chosen})
    assert run["isolation"]["count"] == 210 and run["issues_total"] == 212
    verify_replay(base, run, [path])
    saved = verify.fetch(base, f'/api/history/{run["id"]}')
    assert run["issues"] == saved["issues"][:200] and len(saved["issues"]) == saved["issues_total"] == 212
    compact = verify.fetch(base, f'/api/history/{run["id"]}?view=report')
    assert compact == {**saved, "issues": saved["issues"][:200]}
    try:
        excel_export.build_export(saved, [])
    except ValueError as exc:
        assert "至少选择一行" in str(exc)
    else:
        raise AssertionError("有可选分组时不能导出空筛选")
    data = server.excel_export.build_export(saved, [["gmv", "2026-01"]])
    with closing(load_workbook(BytesIO(data))) as export:
        assert export["行级问题"].max_row == 7 + 212


    # A second warning type after 200 repeated statuses must still be visible.
    with closing(Workbook()) as book:
        book.active.append(["订单编号", "交易状态", "下单日期", "商品总额", "运费"])
        book.active.append(["A", "已支付", "2026-01-01", 10, "待定"])
        for n in range(205):
            book.active.append([str(n), "Pending" if n < 201 else "Held", "2026-01-02", 1, 0])
        report = book.create_sheet("月报")
        report.append(["月份", "GMV"])
        report.append(["2026-01", 10])
        book.save(path)
    payload["version"] = verify.fetch(base, "/api/import", {"path": str(path)})["version"]
    preview = verify.fetch(base, "/api/issues", payload)
    assert preview["total"] == 206 and preview["issues_display_total"] == len(preview["issues"]) == 3
    pending, held, freight = preview["issues"]
    assert (pending["raw"], pending["count"], held["raw"], held["count"], freight["cell"]) == ("Pending", 201, "Held", 4, "E2")
    assert [x["row"] for x in pending["examples"]] == [3, 4, 5]
    assert len({x["row_id"] for x in pending["examples"]}) == 3
    run = verify.fetch(base, "/api/run", {**payload, "isolate": [pending["condition"] + " · B4"]})
    assert run["issues_total"] == 206 and run["isolation"]["count"] == 1
    assert run["issues"][0]["isolated_count"] == 1
    assert "行级问题 · 共 206 项" in report_md.render(run) and "状态不在已知清单 | 205" in report_md.render(run)
    assert verify.fetch(base, f'/api/history/{run["id"]}?view=report')["issues"] == run["issues"]
    assert len(verify.fetch(base, f'/api/history/{run["id"]}')["issues"]) == 206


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

    aux = folder / "aux.xlsx"
    scope_fixture(aux)
    with closing(load_workbook(aux)) as wb:
        wb["交易"]["E1"] = "支付时间"
        wb["交易"]["E2"] = "2026-03-01"
        wb.save(aux)
    preview = call("import", {"path": str(aux)})
    assert preview["months"] == ["2026-01", "2026-02"]
    assert "支付时间（2026-03）" in preview["quality"]["auxiliary_warning"]
    assert "2026-03" in preview["period"]["available"]
    by_payment = call("import", {"path": str(aux), "document": "月份归属：按支付时间归月。"})
    assert by_payment["months"] == ["2026-01", "2026-03"]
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
    assert any("品类报表没有月份列" in note for note in jan["conclusion"]["review_notes"])
    assert not any("品类报表没有月份列" in note for note in full["conclusion"]["review_notes"])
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


def verify_order_conflicts(base, folder):
    path = folder / "order-conflicts.xlsx"
    jan, feb, mar = "2026-01", "2026-02", "2026-03"
    with closing(Workbook()) as book:
        orders = book.active
        orders.title = "订单主表"
        orders.append(["订单编号", "下单时间", "支付时间", "订单状态", "商品金额"])
        orders.append(["A", "2026-01-01", "2026-01-01", "已支付", 10])
        orders.append(["A", "2026-01-01", "2026-01-01", "已支付", 10])
        orders.append(["B", "2026-02-27", "2026-02-28", "已支付", 20])
        orders.append(["B", "2026-02-27", "2026-03-01", "已支付", 25])
        orders.append(["C", "2026-03-03", "2026-03-03", "已支付", 30])
        monthly = book.create_sheet("月报")
        monthly.append(["月份", "GMV", "有效订单数"])
        for month, value in ((jan, 10), (feb, 20), (mar, 31)):
            monthly.append([month, value, 1])
        items = book.create_sheet("订单明细")
        items.append(["订单编号", "数量", "品类"])
        items.append(["A", 5, "食品"])
        categories = book.create_sheet("品类报表")
        categories.append(["品类", "销量"])
        categories.append(["食品", 5])
        book.save(path)

    def submit(months, rules, **options):
        opened = verify.fetch(base, "/api/import", {"path": str(path)})
        return verify.fetch(base, "/api/run", {"path": str(path), "version": opened["version"], "months": months,
                            "mode": "excel", "baseline_type": "history", "rules": rules, "confirmed_fields": rules, **options})

    rule = dict(time_field="下单时间", states=["已支付"], deduplicate=True)
    rules = {"orders": rule, "gmv": verify_formats.RULE, "units": dict(rule, category_source="items")}
    first = submit([jan], rules)
    assert [first["metrics"][k]["rows"][0]["expected"] for k in rules] == [1, 10, 5]
    assert first["conclusion"]["status"] == "数值通过"
    assert submit([jan], {"orders": dict(rule, deduplicate=False)})["metrics"]["orders"]["rows"][0]["expected"] == 2
    for months in ([feb], [jan, feb], [jan, feb, mar]):
        run = submit(months, rules)
        assert all("涉及 1 个订单号" in run["metrics"][k]["blocked"] for k in rules)

    mixed = submit([jan, mar], {"gmv": rules["gmv"], "orders": dict(rule, time_field="支付时间")})
    assert "按支付时间" in mixed["metrics"]["orders"]["blocked"]
    gmv = mixed["metrics"]["gmv"]
    assert [r["expected"] for r in gmv["rows"]] == [10, 30]
    trial = next(t for t in gmv["trials"] if t["title"] == "按支付月归属")
    assert "按支付时间" in trial["skipped"] and not trial["matched"]
    risk = next(r for r in mixed["risks"] if r["title"] == audit.ORDER_CONFLICT)
    assert risk["count"] == 1 and risk["period_counts"] == {"下单时间": 0, "支付时间": 1}
    assert risk["scope"] in report_md.render(mixed)
    with closing(load_workbook(BytesIO(excel_export.build_export(mixed, [["gmv", jan]])))) as export:
        assert risk["scope"] in [c.value for c in export["运行说明"]["B"]]

    # The conflicting version is outside January but shares an ID with a January row.
    with closing(load_workbook(path)) as book:
        book.active.append(["A", "2026-02-01", "2026-02-01", "未知渠道", 40])
        book.save(path)
    cross = submit([jan], rules)
    assert all("按下单时间" in cross["metrics"][k]["blocked"] for k in rules)
    issue = next(i for i in cross["issues"] if i["cell"] == "D7")
    isolated = submit([jan], rules, isolate=[issue["condition"] + " · D7"])
    assert isolated["isolation"]["count"] == 1 and isolated["conclusion"]["status"] == "数值通过"
    assert any(row["metric"] == "gmv" and row["before"] is None and row["after"] == 10
               for row in isolated["diagnostics"]["impact"])


def verify_retest_scope(base, folder):
    path = folder / "remap.xlsx"
    with closing(Workbook()) as book:
        book.active.title = "订单主表"
        book.active.append(["订单编号", "下单时间", "订单状态", "商品金额", "备用金额"])
        book.active.append(["A", "2026-01-03", "已支付", 100, 90])
        monthly = book.create_sheet("月报")
        monthly.append(["月份", "GMV"])
        monthly.append(["2026-01", 90])
        book.save(path)
    opened = verify.fetch(base, "/api/import", {"path": str(path)})
    rules = {"gmv": verify_formats.RULE}
    packet = {"path": str(path), "mode": "excel", "baseline_type": "history", "version": opened["version"],
              "rules": rules, "confirmed_fields": rules, "months": opened["months"]}
    original = verify.fetch(base, "/api/run", packet)
    snap = verify.fetch(base, "/api/baselines/freeze", {"run_id": original["id"], "confirmed_by": "复核员"})
    verify.fetch(base, "/api/verdict", {"run_id": original["id"], "metric": "gmv", "bucket": "2026-01", "verdict": "已修复"})
    timed = verify.fetch(base, "/api/run", {**packet, "timing": {"timezone": "UTC"}})
    assert "时区" in timed["unverifiable"][0]["reason"]
    mapping = opened["layout"]
    mapping["03"]["fields"]["商品金额"] = 5
    mapped = verify.fetch(base, "/api/import", {"path": str(path), "mapping": mapping})
    packet.update(mapping=mapping, version=mapped["version"])
    comparison = verify.fetch(base, "/api/baselines/preview", {**packet, "baseline_type": "snapshot", "snapshot_id": snap["id"]})
    assert comparison["metrics"]["gmv"]["reason"] == "字段映射不同"
    changed = verify.fetch(base, "/api/run", {**packet,
                           "report_sql": {"gmv": "SELECT '2026-01' AS bucket, 91 AS value"}})
    assert changed["conclusion"]["status"] == "数值通过" and "retest" not in changed["metrics"]["gmv"]["rows"][0]
    assert changed["unverifiable"][0]["reason"] == changed["group_baselines"]["gmv"]["2026-01"]["reason"] == "字段映射不同"
    matrix = verify.fetch(base, "/api/history/compare", {"run_ids": [original["id"], changed["id"]]})
    assert matrix["rows"][0]["values"][1]["reason"] == "字段映射不同"
    prior = verify.fetch(base, f'/api/history/{original["id"]}?view=report')
    assert prior["metrics"]["gmv"]["rows"][0]["retest"]["reason"] == "字段映射不同"
    note = changed["conclusion"]["review_notes"][0]
    assert "业务 SQL" in note and "1/1" in note and note in report_md.render(changed)
    with closing(load_workbook(BytesIO(excel_export.build_export(changed, [["gmv", "2026-01"]])))) as export:
        assert note in [c.value for c in export["运行说明"]["B"]]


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
    verify_replay(base, passed, [path])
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
    export = {"kind":"html", "run_id":original["id"]}
    stamp = call("export/preview", export)["stamp"]
    call("verdict", {"run_id":original["id"], "metric":"gmv", "bucket":"2026-01", "verdict":"已修复"})
    stale = Request(base + "/api/export", data=audit.encode(export).encode(),
                    headers={"Content-Type":"application/json", "X-Audit-Confirmed":stamp})
    try:
        urlopen(stale).close()
    except HTTPError as err:
        assert err.code == 400 and "重新确认" in json.load(err)["error"]
    else:
        raise AssertionError("人工标注变化后仍能使用旧导出确认戳")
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
    with urlopen(verify.confirmed_export(base, final["id"])) as response:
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
    verify_replay(base, run, data["path"].splitlines())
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


def verify_session_contributions(base, folder):
    source = folder / "重复会话.xlsx"
    with closing(Workbook()) as wb:
        sheet = wb.active
        sheet.append(["会话ID", "会话时间", "会话结果", "渠道"])
        sheet.append(["001", "2026-01-01", "浏览", "广告"])
        sheet.append(["001", "2026-01-02", "下单成功", "搜索"])
        sheet.append(["002", "2026-01-03", "加购未下单", "广告"])
        monthly = wb.create_sheet("月报")
        monthly.append(["月份", "下单转化率"])
        monthly.append(["2026-01", 1])
        wb.save(source)
    data = verify.fetch(base, "/api/import", {"path": str(source)})
    rules = {"conversion": {"success": "下单成功", "all_sessions": True, "deduplicate": True}}
    run = verify.fetch(base, "/api/run", {"path": str(source), "mode": "excel", "months": data["months"],
                       "version": data["version"], "rules": rules, "confirmed_fields": rules})
    row, = run["metrics"]["conversion"]["rows"]
    assert row["expected"] == 0.5 and row["distribution"]["dimensions"]["渠道"]["largest"] == {"label": "广告", "delta": 0.5}
    result = verify.fetch(base, "/api/group-export", {"run_id": run["id"], "metric": "conversion",
                          "bucket": "2026-01", "confirm": True})
    assert result["reasons"] == {"去重": 1}
    with closing(load_workbook(result["path"])) as excel:
        assert excel["纳入行"]["C2"].value == 3 and excel["排除行"]["C2"].value == 2
        assert excel["纳入行"]["E2"].value == 0.5 and excel["纳入行"]["F3"].value == 0.5


def verify_shards(base, folder):
    def call(endpoint, data):
        return verify.fetch(base, "/api/" + endpoint, data)

    def source(*paths):
        spec = {"path": "\n".join(map(str, paths))}
        return {**spec, "preview_digest": call("files/preview", spec)["digest"]}

    def rejected(route, payload, message):
        try:
            call(route, payload)
        except HTTPError as error:
            assert error.code == 400 and message in json.load(error)["error"]
        else:
            raise AssertionError(message)

    first, second, copy = [folder / f"分店{i}.csv" for i in (1, 2, 3)]
    month = folder / "各店合计.csv"
    month.write_text("月份,GMV,有效订单数\n2026-01,105,2\n", encoding="utf8")
    head = "订单号,下单时间,订单状态,商品金额,渠道,门店\n"
    first.write_text(head + "=1+1,20260101,已支付,100,线下,北京\nZ,20260102,已取消,5,线上,深圳\n", encoding="utf8")
    second.write_text(head + "B,20260101,已支付,错,线下,上海\n=1+1,20260101,已支付,100,线下,北京\n"
                      "F,20260201,已支付,9,线上,深圳\n", encoding="utf8")
    copy.write_bytes(second.read_bytes())
    spec = source(first, month)
    layout = call("import", spec)["layout"]
    layout["03"]["fields"].update(渠道=5, 门店=6)
    call("import", {**spec, "mapping": layout, "save_mapping": True})
    spec = source(first, second, copy, month)
    reused = call("import", spec)
    assert not reused["version"] and reused["mapping_changed"] == ["订单主表"]
    assert reused["layout"]["03"]["shards"] == [second.name, copy.name]
    spec["mapping"] = reused["layout"]
    data = call("import", spec)
    assert any("跳过重复分片" in w for w in data["quality"]["warnings"])
    rules = {"gmv": verify_formats.RULE}
    packet = {**spec, "version": data["version"], "months": ["2026-01"], "mode": "excel",
              "rules": rules, "confirmed_fields": rules}
    issue = next(i for i in call("issues", packet)["issues"] if i["field"] == "商品金额")
    assert (issue["sheet"], issue["row"]) == (second.name, 2)
    run = call("run", {**packet, "isolate": [issue["condition"]]})
    assert run["isolation"]["count"] == 1
    row, = run["metrics"]["gmv"]["rows"]
    assert row["expected"] == 100
    dims = row["distribution"]["dimensions"]
    assert dims["门店"]["largest"] == {"label": "深圳", "delta": 5}
    assert dims["渠道"]["largest"]["label"] == "线上"
    export = {"run_id": run["id"], "metric": "gmv", "bucket": "2026-01"}
    rejected("group-export", export, "确认")
    export["confirm"] = True
    result = call("group-export", export)
    assert result["reasons"] == {"订单状态不符": 1, "期间外": 1, "隔离": 1, "去重": 1}
    with closing(load_workbook(result["path"])) as excel:
        good, bad = excel["纳入行"], excel["排除行"]
        assert good.max_row == 2 and good["A2"].value == first.name and good["C2"].value == 2
        assert good["G2"].value == "=1+1" and good["G2"].data_type == "s"
        assert bad["A3"].value == second.name and bad["C3"].value == 2
    copy.write_text(head + "C,20260102,已支付,55,线上,深圳\n", encoding="utf8")
    rejected("group-export", export, "源文件")
    copy.write_text(head.replace("门店", "分区"), encoding="utf8")
    changed = source(first, second, copy, month)
    rejected("import", {**changed, "mapping": spec["mapping"]}, "第6列「门店」→「分区」")
    stale = call("import", changed)
    assert not stale["version"] and "第6列「门店」→「分区」" in stale["plan_status"]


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
    verify_replay(base, run, [path])
    layout["03"].update(decimal="comma",date_order="dmy")
    opened = call("import", {"mapping":layout})
    assert opened["period"]["detail"] == ["2026-04"]
    run = call("run", {**packet,"version":opened["version"],"months":["2026-04"]})
    assert run["metrics"]["gmv"]["rows"][0]["expected"] == 1.234
    verify_replay(base, run, [path])
    assert run["period"]["excluded_report"] == ["2026-03"]
    assert audit.numeric("1.234,56","dot") == "1.234,56"
    assert audit.numeric("1.234,56","comma") == 1234.56
    assert audit.layout.split_unit("成交金额(净额)") == ("成交金额(净额)", "")
    assert audit.layout.split_unit("成交金额(NET)") == ("成交金额(NET)", "")
    verify_formats.make_case(path, amount=1234.56)
    typo = "GMV：按下单时间归属；状态仅含「Shippedd」；不扣退款。"
    opened = call("import", {"document": typo})
    wrong = {"gmv": opened["rules"]["gmv"]}
    request = {"months": opened["months"], "version": opened["version"], "rules": wrong,
               "confirmed_fields": wrong, "mode": "excel", "baseline_type": "history", "document": typo}
    rejected(request, "状态 Shippedd 在明细中不存在，明细实际状态为：已支付（1 行）")
    confirmed = {"gmv": ["Shippedd"]}
    allowed = call("run", {**request, "confirmed_missing_states": confirmed})
    assert any("Shippedd" in w for w in allowed["quality"]["warnings"])
    changed = {"gmv": {**verify_formats.RULE, "states": ["已支付", "Shippedd"]}}
    rejected({**request, "rules": changed, "confirmed_fields": changed, "confirmed_missing_states": confirmed}, "Shippedd")
    corrected = call("run", {**request, "rules": rules, "confirmed_fields": rules})
    assert not any("不存在" in w for w in corrected["quality"]["warnings"])
    assert corrected["metrics"]["gmv"]["rows"][0]["status"] == "通过"
    mapped = call("run", {**request, "state_mapping": {"已支付": "Shippedd"}})
    assert mapped["metrics"]["gmv"]["rows"][0]["status"] == "通过"

    for separator in ("、", ",", "，", ";", "；", "/", " "):
        for quoted in (True, False):
            states = separator.join(["COMPLETE", "CLOSED"])
            text = f"「{states}」" if quoted else states
            opened = call("import", {"document": f"有效订单数：状态仅限{text}，按订单号去重。"})
            assert all(opened["rules"][key]["states"] == ["CLOSED", "COMPLETE"] for key in ("gmv", "orders", "units"))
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


def verify_monthly(folder):
    history = folder / "monthly.sqlite3"

    def record(month, amount, *, filename="monthly.xlsx", mapping="same", rule=verify_formats.RULE):
        book = verify_formats.make_case(folder / filename, day=month+"-12", month=month, amount=amount, reported=amount)
        run = audit.run_audit(book, {"gmv": rule}, "excel")
        run["mapping_hash"] = mapping
        return server.save_run(history, run)

    def change(run):
        return run["monthly"]["metrics"]["gmv"][run["months"][0]]

    first = record("2025-01", 100)
    assert change(first) == {"mom":"不可比", "yoy":"不可比", "signal":"历史不足"}
    for month in range(2, 13):
        if month != 5:
            last = record(f"2025-{month:02}", 100 + month % 2)
    assert change(last)["signal"] == "区间内"
    incomplete = record("2026-01", 200)
    assert change(incomplete)["mom"] == "+100.00%" and change(incomplete)["yoy"] == "不可比"
    record("2025-05", 101)
    record("2025-12", 13, mapping="different")
    record("2025-12", 14, rule=dict(verify_formats.RULE, deduplicate=False))
    record("2025-12", 15, filename="other.xlsx")
    spike = record("2026-01", 200)
    assert change(spike) == {"mom":"+100.00%", "yoy":"+100.00%", "signal":"高于上限", "level":"提示"}
    assert spike["conclusion"]["passed"] == 1 and spike["conclusion"]["notices"] == 0
    assert spike["metrics"]["gmv"]["rows"][0]["severity"] == "正常"
    assert "3σ" in report_md.render(spike) and "提示 · 高于上限" in report_md.render(spike)
    assert change(server.get_history(history, incomplete["id"])) == change(incomplete)
    assert change(record("2026-03", 90)) == {"mom":"不可比", "yoy":"不可比", "signal":"历史不足"}
    record("2026-04", 0)
    assert change(record("2026-05", 10))["mom"] == "不可比（基期为零）"


def verify_report_outputs():
    bucket = "2026-01"
    rounded = audit.compare({bucket: 100.02 + 0.005}, {bucket: 100.03}, 2)
    assert rounded[0]["difference"] == "0.01" and "舍入边界" in audit_summary.rounding_note(rounded)
    assert not audit_summary.rounding_note(audit.compare({bucket: 100.02}, {bucket: 100.03}, 2))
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
    sections = ["一、管理层摘要", "二、关键发现", "三、证据明细", "四、建议与局限"]
    assert [line[3:] for line in text.splitlines() if line.startswith("## ")] == sections
    assert "对得上 0 组，对不上 1 组，算不了 0 组" in text
    assert "报表偏高 +31.8328 个百分点" in text and "证据不足" in text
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
    assert card["actions"][0].index("转化率") < card["actions"][0].index("2026-02")
    assert sorted(metric["rows"], key=audit_summary.row_priority)[0]["status"] == "报表缺行"
    run["metrics"]["conversion"] = {"blocked": "口径未确认"}
    card = audit_summary.conclusion(run)
    assert card["status"] == "无法完成" and not card["groups"] and "口径未确认" in card["blocked"][0]


@contextmanager
def dashboard(history):
    with server.DashboardServer(("127.0.0.1", 0), server.Dashboard) as http:
        http.history_path = history
        thread = Thread(target=http.serve_forever, daemon=True)
        thread.start()
        try:
            yield lambda route, data=None: verify.fetch(f"http://127.0.0.1:{http.server_port}", "/api/" + route, data)
        finally:
            http.shutdown()
            thread.join()


def verify_persistent_standards(folder):
    import history_store
    from hashlib import sha256
    history = folder / "cross-day.sqlite3"
    path = folder / "source.xlsx"
    baseline = folder / "limits.xlsx"
    month = "2026-01"

    def source(total):
        with closing(Workbook()) as book:
            orders = book.active
            orders.title = "交易"
            orders.append(["订单号", "订单状态", "下单时间", "商品金额", "计算列"])
            orders.append([1234567890123456, "已支付", "2026-01-02", 50, "=D2+1"])
            orders.append(["0001", "已支付", "2026-01-03", 30, "=D3+1"])
            orders.append([123, "已支付", "2026-01-04", 20, "=D4+1"])
            orders["A4"].number_format = "0.00E+00"
            orders.row_dimensions[3].hidden = True
            sessions = book.create_sheet("访客")
            sessions.append(["会话ID", "会话时间", "会话结果"])
            sessions.append(["001", "2026-01-01", "下单成功"])
            sessions.append(["002", "2026-01-02", "浏览"])
            report = book.create_sheet("月报")
            report.append(["月份", "GMV", "下单转化率"])
            report.append([month, total, .5])
            book.save(path)

    def limits(low, high, rate=.5, period=month):
        with closing(Workbook()) as book:
            book.active.append(["月份", "GMV下限", "GMV上限", "下单转化率"])
            book.active.append([period, low, high, rate])
            book.save(baseline)

    def rejected(route, payload, message):
        try:
            call(route, payload)
        except HTTPError as error:
            assert error.code == 400 and message in json.load(error)["error"]
        else:
            raise AssertionError("未拒绝错误输入 " + message)

    def group(run, key="gmv"):
        return run["metrics"][key]["rows"][0]

    source(101)
    config = audit.REGISTRY_FILE.read_bytes()
    with dashboard(history) as call:
        data = call("import", {"path": str(path)})
        quality = data["quality"]
        file, = quality["files"]
        assert file["sha256"] == sha256(path.read_bytes()).hexdigest() and file["size"] == path.stat().st_size
        sheet = next(s for s in file["sheets"] if s["name"] == "交易")
        assert sheet["hidden"] == 1 and sheet["formulas"] == 3 and sheet["rows"] == 3
        assert "2026-01-02 至 2026-01-04" in sheet["dates"]
        warnings = " ".join(quality["warnings"])
        assert all(text in warnings for text in ("计入 1 行", "3 个公式", "重算并保存", "交易!A2", "15 位",
                                                  "交易!A4", "科学计数法", "前导零", "A3")) and "访客" not in warnings
        rules = {"gmv": {**data["rules"]["gmv"], "refund_cutoff": "none"}}
        packet = {"path": str(path), "version": data["version"], "rules": rules, "confirmed_fields": rules,
                  "months": [month], "baseline_type": "history", "mode": "excel"}
        initial = call("run", packet)
        assert group(initial)["status"] == "数值偏差" and group(initial)["severity"] == "重要"
        assert initial["quality"]["files"] == quality["files"] and file["sha256"] in report_md.render(initial)
        assert "前导零" in report_md.render(initial)
        with closing(load_workbook(BytesIO(excel_export.build_export(initial, [["gmv", month]])))) as out:
            assert out["源文件清单"]["D8"].value == file["sha256"]
        limits_config = {"absolute": "1", "relative": "0", "materiality": "0"}
        def override(**values):
            return {**packet, "thresholds": {"gmv": {**limits_config, **values}}}
        for invalid in ("", "-1", "NaN", "Infinity", True, None):
            rejected("run", override(absolute=invalid), "非负数")
        for settings in (override(), override(absolute=0, relative=".01")):
            within = call("run", settings)
            assert group(within)["status"] == "通过" and group(within)["difference"] == "1.00"
            assert within["conclusion"]["passed"] == 1 and "容差不同" in within["group_baselines"]["gmv"][month]["reason"]
            assert not within["drift"]
        assert "相对容差 0.01" in report_md.render(within)
        minor = call("run", override(absolute=0, materiality=2))
        assert group(minor)["severity"] == "提示" and minor["conclusion"]["notices"] == 1
        assert audit.compare({"a": 1}, {"a": 1.2}, 0, tolerance=limits_config)[0]["status"] == "数值格式错误"
        assert audit.REGISTRY_FILE.read_bytes() == config
        call("verdict", {"run_id": initial["id"], "metric": "gmv", "bucket": month, "verdict": "已修复", "note": "跨天复验"})
        snapshot = call("baselines/freeze", {"run_id": initial["id"], "confirmed_by": "测试"})
    with closing(sqlite3.connect(history)) as db, db:
        db.execute("PRAGMA user_version=2")
        db.execute("DROP INDEX runs_by_workbook")
        db.execute("DROP TABLE run_retests")
    with dashboard(history) as call:
        assert len(call("history")) == 4
        backup, = folder.glob("cross-day.sqlite3.v2.*.sqlite3")
        with closing(sqlite3.connect(backup)) as db:
            assert db.execute("PRAGMA user_version").fetchone()[0] == 2
        with closing(history_store.connect(history)) as db:
            assert db.execute("SELECT 1 FROM sqlite_master WHERE name='runs_by_workbook'").fetchone()
        original = "history/" + str(initial["id"])
        assert group(call(original))["judgment"]["note"] == "跨天复验"
        assert group(call(original))["retest"]["status"] == "待复验"
        source(100)
        opened = call("import", {"path":str(path)})
        packet["version"] = opened["version"]
        again = call("run", packet)
        assert again["baseline"] == initial["id"] and group(again)["retest"]["status"] == "已复验"
        assert group(call(original))["retest"]["run_id"] == again["id"]
        with closing(history_store.connect(history)) as db:
            assert db.execute("SELECT status FROM run_retests WHERE original_id=? AND run_id=?",
                              (initial["id"], again["id"])).fetchone()[0] == "已复验"
        frozen = {**packet, "baseline_type": "snapshot", "snapshot_id": snapshot["id"], "standard": "interval",
                  "half_widths": {"gmv": 1}}
        assert call("baselines/preview", frozen)["values"]["gmv"][month] == "[100.00, 102.00]"
        assert group(call("run", frozen))["outcome"] == "在区间内"
        assert group(call("run", {**frozen, "standard": "minimum"}))["outcome"] == "低于下限"
        bounded = {**packet, "baseline_type": "external", "baseline_path": str(baseline), "standard": "interval"}
        for low, high, state, distance in [(100,110,"在区间内","0.00"), (90,100,"在区间内","0.00"),
                                            (90,105,"在区间内","5.00"), (101,102,"低于下限","1.00"),
                                            (90,98,"高于上限","2.00")]:
            limits(low, high)
            preview = call("baselines/preview", bounded)
            assert "下限" in preview["version_note"] and preview["metrics"]["gmv"]["coverage"] == 1
            run = call("run", bounded)
            row = group(run)
            assert row["reported"] is None and row["outcome"] == state and row["difference"] == distance
            assert (row["status"] == "通过") == (state == "在区间内") and not run["drift"]
            assert "不可直接比较漂移" in report_md.render(run) and state in report_md.render(run)
            assert len(run["quality"]["files"]) == 2 and "retest" not in row
        with closing(load_workbook(BytesIO(excel_export.build_export(run, [["gmv", month]])))) as out:
            assert out["筛查结果"]["E8"].value == "[90.00, 98.00]"
        saved = call("baselines/freeze", {"run_id": run["id"], "confirmed_by": "复核人"})
        replay = call("run", {**frozen, "snapshot_id": saved["id"], "half_widths": {}})
        assert group(replay)["bounds"] == group(run)["bounds"] and group(replay)["outcome"] == "高于上限"
        limits(100, 90)
        rejected("run", bounded, "下限不能高于上限")
        limits(90, 100, period="2026-02")
        assert group(call("run", bounded))["status"] == "基线缺组"
        conversion = {"conversion": opened["rules"]["conversion"]}
        for rate, direction, outcome in [(.5, "minimum", "达到阈值"), (.51, "minimum", "低于下限"), (.49, "maximum", "高于上限")]:
            limits(90, 100, rate)
            run = call("run", {**bounded, "rules": conversion, "confirmed_fields": conversion, "standard": direction})
            assert group(run, "conversion")["outcome"] == outcome
        preview = call("history/cleanup", {"keep": 1})
        assert preview["count"] > 0 and not preview["backup"]
        rejected("history/cleanup", {"keep": 1, "confirm": True}, "重新预览")
        done = call("history/cleanup", {"keep": 1, "confirm": True, "preview": preview["preview"]})
        assert done["count"] == preview["count"] and Path(done["backup"]).is_file()
        assert group(call(original))["judgment"]["note"] == "跨天复验"
        assert {s["id"] for s in call("baselines")} == {snapshot["id"], saved["id"]}
        duplicate = folder / "copy.xlsx"
        duplicate.write_bytes(path.read_bytes())
        assert "重复选入" in " ".join(audit.load_input(str(path) + "\n" + str(duplicate))["quality"]["warnings"])
        assert not audit.load_input(str(folder / "sample.xlsx"))["quality"]["warnings"]
        with patch("source_manifest.EXCEL_ROWS", 3):
            assert any("Excel 上限" in msg for msg in audit.load_input(str(path))["quality"]["warnings"])
        with dashboard(history) as reopened:
            assert group(reopened(original))["retest"]["status"] == "无法复验"
            assert group(reopened(f"history/{again['id']}"))["retest"]["status"] == "已复验"


def verify_distribution(base, folder):
    # A failed all-state scan must not suppress checks on a subset that still contains bad rows.
    dirty = folder / "trial-states.xlsx"
    scope_fixture(dirty)
    with closing(load_workbook(dirty)) as wb:
        wb["交易"]["D3"] = "错误金额"
        wb["交易"].append(["D", "已完成", "2026-01-08", 30])
        wb.save(dirty)
    book = audit.select_period(audit.load_input(str(dirty)), ["2026-01"])
    trials = audit.run_audit(book, {"gmv": verify_formats.RULE}, "excel")["metrics"]["gmv"]["trials"]
    by_title = {t["title"]: t for t in trials}
    assert "D3" in by_title["全部状态"]["skipped"]
    assert "D3" in by_title["已确认状态+已取消 / 排除状态「已完成」"]["skipped"]
    assert "skipped" not in by_title["已确认状态+已完成 / 排除状态「已取消」"]

    with closing(load_workbook(dirty)) as wb:
        wb["交易"]["D3"] = 15
        wb.save(dirty)
    book = audit.select_period(audit.load_input(str(dirty)), ["2026-01"])
    with patch.object(audit, "source_value_problem", wraps=audit.source_value_problem) as validate:
        trials = audit.run_audit(book, {"gmv": verify_formats.RULE}, "excel")["metrics"]["gmv"]["trials"]
    assert len([t for t in trials if "状态" in t["title"] and "skipped" not in t]) == 4
    assert validate.call_count == 1

    lines = folder / "count-lines.xlsx"
    scope_fixture(lines)
    with closing(load_workbook(lines)) as wb:
        wb["明细"].append(["A", "食品", 15])
        wb["明细"].append(["A", "食品", 1])
        wb["月报"]["C2"] = 3
        wb.save(lines)
    book = audit.select_period(audit.load_input(str(lines)), ["2026-01"])
    run = audit.run_audit(book, {"orders": audit.proposals(book)["orders"]}, "excel")
    result = run["metrics"]["orders"]
    hit = next(t for t in result["trials"] if t["title"] == "按明细行计数")
    assert hit["matched"] == ["2026-01"] and hit["reductions"] == {"2026-01": "2"}
    assert next(t for t in result["trials"] if t["title"] == "按订单行计数")["reductions"] == {"2026-01": "0"}
    row, = result["rows"]
    assert row["drilldown"]["items"] == [{"id": "A", "value": 2}]
    assert row["distribution"]["trial"] == hit["title"]
    assert "3 行明细、1 个订单" in audit_summary.conclusion(run)["highlights"][0]["cause"]

    tie = folder / "tie.xlsx"
    scope_fixture(tie)
    with closing(load_workbook(tie)) as wb:
        wb["交易"]["E1"] = "支付时间"
        wb["交易"]["E2"] = "2026-01-15"
        wb["交易"]["E4"] = "2026-01-31"
        wb.save(tie)
    book = audit.select_period(audit.load_input(str(tie)), ["2026-01"])
    run = audit.run_audit(book, {"orders": audit.proposals(book)["orders"]}, "excel")
    result = run["metrics"]["orders"]
    row, = result["rows"]
    assert row["drilldown"]["items"] == [{"id": "B", "value": 1}]
    other, = row["alternatives"]
    assert other["trial"][0] == "按支付月归属"
    assert other["drilldown"]["items"] == [{"id": "C", "value": 1}]
    assert "多个可能原因都能复现，需人工区分" in row["reason"]
    card = audit_summary.conclusion(run)
    for text in (card["highlights"][0]["cause"], card["actions"][0]):
        assert text.index("已取消") < text.index("按支付月归属")
    assert "跨月" in card["highlights"][0]["advice"]

    def call(route, data=None):
        return verify.fetch(base, "/api/" + route, data)

    def reject(route, data=None):
        try:
            call(route, data)
        except HTTPError as err:
            assert err.code == 400
        else:
            raise AssertionError(route)

    before = call("history")
    demo = call("demo", {})
    row, = demo["metrics"]["orders"]["rows"]
    assert (row["expected"], row["reported"], float(row["difference"])) == (2, 3, 1)
    assert not demo["conclusion"]["refund_warning"] and "快照" in demo["conclusion"]["snapshot"]
    assert all(v == "未提供" for v in demo["timing"].values()) and len(demo["timing"]) == 4
    with patch("server.excel_export.build_export") as xlsx, patch("server.report_md.render") as markdown:
        reject("export", {"run_id": demo["id"], "selection": [["orders", "2026-01"]]})
        reject("export", {"run_id": demo["id"], "kind": "html"})
        reject(f"markdown/{demo['id']}")
        xlsx.assert_not_called()
        markdown.assert_not_called()
    assert "订单号" in " ".join(call("export/preview", {"kind":"xlsx", "run_id":demo["id"],
                                  "selection":[["orders", "2026-01"]]})["lines"])
    with urlopen(verify.confirmed_export(base, demo["id"], [["orders", "2026-01"]])) as response:
        with closing(load_workbook(BytesIO(response.read()))) as wb:
            assert wb["筛查结果"]["G8"].value == 1
            query = demo["metrics"]["orders"]["sql"]
            sheet = wb["可复现 SQL"]
            assert sheet["E8"].value == query and sheet["D8"].value == audit.fingerprint(query)
            assert "ROW_NUMBER()" in query and "audit.map_statuses" in sheet["E9"].value
    call("demo/clear", {"run_id": demo["id"]})
    assert before == call("history")

    path = folder / "跨期核对.xlsx"
    scope_fixture(path)
    with closing(load_workbook(path)) as wb:
        refunds = wb.create_sheet("退款记录")
        refunds.append(["退款单号","订单号","退款时间","退款金额"])
        refunds.append(["x1","A","2026-01-17",10])
        refunds.append(["x2","A","2026-02-01",25])
        secret = wb.create_sheet("未映射内部备注")
        secret.append(["订单号", "备注"])
        secret.append(["A", "业务备注"])
        secret.sheet_state = "veryHidden"
        wb.save(path)
    data = call("import", {"path": str(path)})
    preview = call("cloud/preview", {"path": str(path), "mapping": data["layout"], "question": "核对订单",
                                     "cloud": {"url": "https://model.example/v1", "model": "test"}})
    assert any("隐藏表" in line and secret.title in line for line in preview["sensitive"])
    assert any("未映射表" in line and secret.title in line for line in preview["sensitive"])
    assert "订单号" in preview["sensitive"][3] and "备注" in preview["sensitive"][3]
    rules = {"orders": {k: verify_formats.RULE[k] for k in ("states","time_field","deduplicate")}}
    packet = {"path": str(path), "version": data["version"], "rules": rules, "confirmed_fields": rules,
              "months": ["2026-01"], "mode": "excel", "baseline_type": "external",
              "baseline_meta": {"provider": "门店财务", "version": "v3", "note": "关账后复核"}}
    target = folder / "业务标准202601.xlsx"
    with closing(Workbook()) as wb:
        sheet = wb.active
        sheet.title = "华北"
        sheet.append(["一月关账标准"])
        sheet.append(["目标", "编号", "财务期", "最高"])
        sheet.append([1, "北京", "2026-01", 3])
        wb.save(target)
    layout = {"07": {"sheet": sheet.title, "header": 2, "fields": {"月份":3, "有效订单数":1}}}
    config = call("baselines/mapping", {"path":str(target)})
    call("baselines/mapping", {"path":str(target), "mapping":layout, "save": True, "digest":config["digest"]})
    copy = folder / "业务标准202602.xlsx"
    copy.write_bytes(target.read_bytes())
    restored = call("baselines/mapping", {"path":str(copy)})
    assert restored["mapping"] == layout and "复用" in restored["message"]
    packet.update(baseline_path=str(copy), baseline_mapping=restored["mapping"], baseline_digest=restored["digest"])
    summary = call("baselines/preview", packet)
    assert summary["values"]["orders"]["2026-01"] == 1
    assert summary["provenance"]["provider"] == "门店财务"
    run = call("run", packet)
    reject("demo/clear", {"run_id":run["id"]})
    assert call("history/"+str(run["id"]))["baseline_info"]["provenance"] == summary["provenance"]
    assert run["refund_timing"]["count"] == 1 and run["refund_timing"]["total"] == 2
    assert "25.00" in run["conclusion"]["refund_warning"] and "50.00%" in run["conclusion"]["refund_warning"]
    assert not call("run", {**packet, "refund_threshold":50})["conclusion"]["refund_warning"]
    reject("run", {**packet, "refund_threshold":101})
    md = report_md.render(run)
    assert all(token in md for token in ("门店财务","关账后复核","v3","跨期退款金额","50.00%"))
    with urlopen(verify.confirmed_export(base, run["id"], [["orders","2026-01"]])) as result:
        with closing(load_workbook(BytesIO(result.read()))) as wb:
            text = str(list(wb["运行说明"].values))
            assert "门店财务" in text and "跨期退款金额" in text
    layout["07"]["fields"]["有效订单数上限"] = 4
    interval = call("run", {**packet, "standard":"interval", "baseline_mapping":layout})
    assert interval["metrics"]["orders"]["rows"][0]["status"] == "通过"
    with closing(load_workbook(copy)) as wb:
        wb.active["A2"] = "不同目标"
        wb.save(copy)
    assert "未复用" in call("baselines/mapping", {"path":str(copy)})["message"]
    reject("run", packet)


def main():
    if not __debug__:
        raise RuntimeError("Run with assertions enabled")
    with TemporaryDirectory(dir=Path.cwd()) as d, server.DashboardServer(("127.0.0.1", 0), server.Dashboard) as http:
        folder = Path(d)
        path = fixture(folder)
        verify_monthly(folder)
        verify_report_outputs()
        verify_persistent_standards(folder)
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
            verify_scope(base, folder, history)
            verify_order_conflicts(base, folder)
            verify_retest_scope(base, folder)
            verify_quality(base, folder)
            verify_datasets(base, folder)
            verify_shards(base, folder)
            verify_session_contributions(base, folder)
            verify_distribution(base, folder)
            verify_confirmations(base, folder)
            verify.verify_model_numbers(history)
            verify.verify_cloud(base, verify.verify_flexible_input(base, history), history)
            verify.verify_unmapped_workbook(base, history)
            verify.verify_cloud_workbook(base, str(path), history)
            verify.verify_deepseek(base, history)
            verify.verify_cloud_profiles(base, http, history)
            records = server.get_history(history)
            assert records == verify.fetch(base, "/api/history") and records
        finally:
            http.shutdown()
            thread.join()
        with server.DashboardServer(("127.0.0.1", 0), server.Dashboard) as fresh, test_cloud() as adapter:
            fresh.history_path = history
            assert server.get_history(fresh.history_path) == records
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


def verify_calculations():
    calc = {"type": "ratio", "source": "orders", "filter": "numerator",
            "numerator": {"type": "distinct", "key": "user_id"},
            "denominator": {"type": "sum", "field": "商品金额"}}
    order = lambda key, state, amount: [key, "2026-01-02", None, state, amount, 0, 0, "u1"]
    book = {"months": ["2026-01"], "sources": {"orders": [
        order("1", "完成", 5), order("2", "完成", 2), order("3", "取消", 3)]}}
    rule = {"time_field": "下单时间", "states": ["完成"], "deduplicate": True}
    spec = {"grain": "月份", "calculation": calc}
    with closing(audit.make_db(book)) as db:
        for options in ({}, {"lineage": True}, {"detail": True}):
            sql = audit.configured_query(spec, rule, book["months"], **options)
            with audit.guarded_cursor(db, sql) as rows:
                assert sum(row[-1] for row in rows) == 0.1
    for change in ({"type": "avg"}, {"sql": "SELECT 1"}, {"denominator": {"type": "ratio"}},
                   {"numerator": {"type": "sum", "field": "不存在"}},
                   {"numerator": {"type": "sum", "field": "订单状态"}},
                   {"numerator": {"type": "distinct", "key": "商品金额"}}):
        try:
            audit.config.validate({**calc, **change}, "月份", audit.REGISTRY["sources"])
        except ValueError:
            continue
        raise AssertionError(change)
    try:
        audit.config.check_ratio(calc, {"2026-01": None})
    except ValueError as exc:
        assert "分母" in str(exc) and "2026-01" in str(exc)
    else:
        raise AssertionError("未拒绝零分母")


if __name__ == "__main__":
    verify_calculations()
    main()
