"""借助外部 2026H1 模拟工作簿走完整 HTTP API，检查云模型、下钻、阈值、漂移与 Agent 决策。"""

import argparse
from collections import Counter
from contextlib import closing
from datetime import date
from io import BytesIO
import json
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory
from threading import Thread
from time import sleep
from unittest.mock import Mock, patch
from urllib.error import HTTPError
from urllib.request import Request, urlopen
from http.server import ThreadingHTTPServer
from openpyxl import Workbook, load_workbook

import agent_review
import audit
from server import Dashboard, save_run


def fetch(base, path, data=None):
    request = Request(base + path, headers={"Content-Type": "application/json"},
                      data=audit.encode(data).encode() if data is not None else None)
    with urlopen(request, timeout=10) as response:
        return json.load(response) if path.startswith("/api/") else response.read().decode()


def confirmed_export(base, run_id, selection=None):
    kind = "markdown" if selection is None else "xlsx"
    info = fetch(base, "/api/export/preview", {"run_id": run_id, "kind": kind, "selection": selection})
    headers = {"Content-Type": "application/json", "X-Audit-Confirmed": info["stamp"]}
    if selection is None:
        return Request(base + f"/api/markdown/{run_id}", headers=headers)
    return Request(base + "/api/export", headers=headers,
                   data=audit.encode({"run_id": run_id, "selection": selection}).encode())


def verify_custom_baseline(base, payload, builtin, history, before):
    with TemporaryDirectory(dir=history.parent) as folder:
        baseline_path = Path(folder) / "报告基线.xlsx"
        with closing(Workbook()) as book:
            monthly = book.active
            monthly.title = "月度基线"
            monthly.append(["月份", "GMV(元)", "有效订单数", "下单转化率"])
            groups = {key: {row["bucket"]: row["expected"] for row in builtin["metrics"][key]["rows"]}
                      for key in ("gmv", "orders", "conversion")}
            for month in builtin["months"]:
                monthly.append([month, *(groups[key][month] for key in groups)])
            category = book.create_sheet("品类基线")
            category.append(["品类", "销量(件)"])
            for row in builtin["metrics"]["units"]["rows"]:
                if row["expected"] is None:
                    continue
                category.append([row["bucket"], row["expected"]])
            book.save(baseline_path)
            custom = fetch(base, "/api/run", {**payload, "mode": "excel", "baseline_path": str(baseline_path)})
            assert custom["baseline_name"] == baseline_path.name
            reference = fetch(base, f'/api/history/{custom["baseline"]}')
            assert reference["mode"] == "custom_base"
            assert all(row["status"] == "通过" for metric in reference["metrics"].values() for row in metric["rows"])
            assert len(custom["drift"]) == 29
            assert any("加购未下单" in change["reason"] for change in custom["drift"])
            assert custom["metrics"]["conversion"]["rows"][0]["reason"].startswith("可能原因")
            assert "已确认口径" in custom["prompt"] and "07_月度基线" in custom["prompt"]

            monthly["A2"] = "2025-01"
            book.save(baseline_path)
            try:
                fetch(base, "/api/run", {**payload, "mode": "excel", "baseline_path": str(baseline_path)})
            except HTTPError as error:
                assert error.code == 400 and "月份必须" in json.load(error)["error"]
            else:
                raise AssertionError("Mismatched baseline periods were accepted")
            assert fetch(base, "/api/history")[0]["id"] == custom["id"] == before + 2


def verify_flexible_input(base, history):
    with TemporaryDirectory(dir=history.parent) as folder:
        path = Path(folder) / "无固定模板.xlsx"
        with closing(Workbook()) as book:
            orders = book.active
            orders.title = "交易流水"
            orders.append(["订单编号", "下单日期", "交易状态"])
            orders.append(["D1", date(2026, 1, 7), "已支付"])
            orders.append(["D2", date(2026, 1, 8), "已支付"])
            orders.append(["D3", date(2026, 1, 9), "已取消"])
            monthly = book.create_sheet("财务核对")
            monthly.append(["月报"])
            monthly.append(["年月", "有效单量"])
            monthly.append([202601, 3])
            monthly.append(["合计", 3])
            other = book.create_sheet("额外报表")
            other["B15"], other["C15"] = "账期", "订单笔"
            other["B16"], other["C16"] = "2026/01", 5
            book.create_sheet("01_分部一")
            book.create_sheet("01_分部二")
            book.save(path)
        opened = fetch(base, "/api/import", {"path": str(path)})
        assert fetch(base, "/api/config")["last_path"] == str(path)
        assert opened["layout"]["03"]["sheet"] == "交易流水"
        assert opened["layout"]["07"]["sheet"] == "财务核对" and opened["layout"]["07"]["header"] == 2
        assert opened["readiness"]["orders"] == {"source": None, "report": None}
        assert opened["readiness"]["gmv"]["source"]
        assert fetch(base, "/api/headers", {"path": str(path), "sheet": "额外报表", "row": 15})["headers"] == [
            None, "账期", "订单笔"
        ]
        mapping = {"07": {"sheet": "额外报表", "header": 15, "fields": {"月份": 2, "有效订单数": 3}}}
        remapped = fetch(base, "/api/import", {"path": str(path), "mapping": mapping})
        run = fetch(base, "/api/run", {"path": str(path), "version": remapped["version"], "mapping": mapping,
                                     "months": remapped["months"], "confirmed_fields": remapped["rules"],
                                     "rules": {"orders": remapped["rules"]["orders"]}, "mode": "excel", "baseline_type": "history"})
        result = run["metrics"]["orders"]["rows"][0]
        assert (result["reported"], result["expected"], result["cells"]) == (5, 2, ["额外报表!C16"])
        assert run["metrics"]["conversion"]["blocked"].startswith("缺少")
        assert "列" in run["metrics"]["gmv"]["blocked"] or "商品金额" in run["metrics"]["gmv"]["blocked"]
        return run


def verify_unmapped_workbook(base, history):
    with TemporaryDirectory(dir=history.parent) as folder:
        path = Path(folder) / "通用数据.xlsx"
        with closing(Workbook()) as book:
            sheet = book.active
            sheet.title = "自定义事件"
            sheet.append(["活动日志"])
            sheet.append(["渠道", "促销编号", "深度"])
            sheet.append(["搜索", "活动A", 3])
            sheet.append(["搜索", "活动A", 3])
            sheet.append(["首页", None, 2])
            book.save(path)
        imported = fetch(base, "/api/import", {"path": f'"{path}"'})
        assert imported["sheet_names"] == ["自定义事件"]
        assert not imported["sheets"] and not imported["layout"]
        overview = fetch(base, "/api/profile", {"path": str(path), "sheet": "自定义事件"})
        assert (overview["header"], overview["rows"], overview["width"], overview["missing"],
                overview["duplicates"], overview["limited"]) == (2, 3, 3, 1, 1, False)
        assert overview["columns"][1]["name"] == "促销编号"
        assert overview["columns"][1]["missing"] == 1
        assert overview["columns"][2]["types"] == {"数值": 3}
        with closing(Workbook()) as book:
            book.active.title = "01_甲"
            book.active.append([1, 2])
            book.create_sheet("01_乙").append([3, 4])
            book.create_sheet("空白")
            book.save(path)
        imported = fetch(base, "/api/import", {"path": str(path)})
        assert imported["sheet_names"] == ["01_甲", "01_乙", "空白"]
        for name, count in zip(imported["sheet_names"], (1, 1, 0)):
            profile = fetch(base, "/api/profile", {"path": str(path), "sheet": name, "header": 0})
            assert profile["rows"] == count


def verify_cloud(base, run, history):
    client = Mock()
    key = "fixture-key-never-persist"

    def echo(request, timeout):
        assert request.full_url == "https://model.example/v1/chat/completions"
        assert request.get_header("Authorization") == "Bearer " + key
        assert key.encode() not in request.data
        message = json.loads(request.data)
        assert message["model"] == "demo-model"
        task = json.loads(message["messages"][1]["content"])
        evidence = next(item for item in task["evidence"] if item["metric"] == "orders")
        reply = {"run_id": task["run_id"], "task_id": task["task_id"], "items": [{
            "metric": "orders", "assessment": "需要核对订单数口径", "next_check": "对照订单去重键",
            "evidence_ids": [evidence["id"]],
        }]}
        return BytesIO(audit.encode({"choices": [{"message": {"content": audit.encode(reply)}}]}).encode())

    client.open.side_effect = echo
    config = {"url": "https://model.example/v1", "model": "demo-model", "api_key": key}
    with patch("agent_adapters.build_opener", return_value=client):
        fetch(base, "/api/agent/run", {"run_id": run["id"], "provider": "cloud", "cloud": config})
        for _ in range(30):
            status = fetch(base, f"/api/agent/status/{run['id']}")
            if status["status"] != "running":
                break
            sleep(.05)
        assert status["status"] == "done" and status["source"] == "自定义云端模型"
        assert client.open.call_count == 1
    assert key.encode() not in history.read_bytes()
    assert any(item["id"] == "cloud" for item in fetch(base, "/api/config")["agents"])


def verify_cloud_profiles(base, server, history):
    import sys
    if sys.platform != "win32":
        return
    route = "/api/cloud/profiles"
    first = {"url": "https://api.deepseek.com", "model": "deepseek-flash", "api_key": "offline-deepseek-key"}
    second = {"url": "https://api.openai.com/v1", "model": "gpt-5.4-mini", "api_key": "offline-gpt-key"}

    def save(data):
        rows = fetch(base, route, {**data, "action": "save"})
        assert rows == fetch(base, route)
        assert sum(p["active"] for p in rows) == 1 and rows[0]["active"]
        assert all(set(p) == {"url", "model", "profile_id", "active"} for p in rows)
        return rows[0]

    def reject(endpoint, data):
        try:
            fetch(base, endpoint, data)
        except HTTPError as error:
            assert error.code == 400
            return
        raise AssertionError("Invalid credential operation accepted")

    with TemporaryDirectory(dir=history.parent) as folder, patch("agent_adapters.run_adapter", return_value={"ok": True}) as call:
        path = Path(folder) / "test.sqlite3"
        with patch.object(server, "history_path", path):
            ds = save(first)
            gpt = save(second)
            assert len(fetch(base, route)) == 2 and not call.called
            for profile, original in ((ds, first), (gpt, second), (ds, first)):
                assert save(profile) == profile
                fetch(base, "/api/cloud/test", profile)
                assert call.call_args.args[1][2] == original["api_key"]
            pro = save({**ds, "model": "deepseek-v4-pro"})
            fetch(base, "/api/cloud/test", pro)
            assert call.call_args.args[1][2] == first["api_key"]
            call.reset_mock()
            reject("/api/cloud/test", {**ds, "url": "https://model.example/v1"})
            reject(route, {**ds, "url": "https://model.example/v1", "action": "save"})
            with patch("cloud_profiles.protect", side_effect=ValueError("test encryption error")):
                reject(route, {**gpt, "action": "save", "api_key": "replacement-key"})
            assert fetch(base, route)[0] == pro
            updated = save({**gpt, "api_key": "replacement-key"})
            reject("/api/cloud/test", gpt)
            assert not call.called
            fetch(base, "/api/cloud/test", updated)
            assert call.call_args.args[1][2] == "replacement-key"
            disabled = fetch(base, route, {"action": "disable"})
            assert len(disabled) == 3 and not any(p["active"] for p in disabled)
            save(ds)
            remaining = fetch(base, route, {"action": "delete", "profile_id": updated["profile_id"]})
            assert len(remaining) == 2 and remaining[0] == ds
            reject("/api/cloud/test", updated)
            raw = path.with_suffix(".cloud.sqlite3").read_bytes()
            for key in (first["api_key"], second["api_key"], "replacement-key"):
                assert key.encode() not in raw


def verify_deepseek(base, history):
    settings = {"url": "https://api.deepseek.com", "model": "deepseek-flash", "api_key": "local-test-secret"}
    client = Mock()

    def reject(route, config, expected):
        try:
            fetch(base, route, config)
        except HTTPError as error:
            message = json.load(error)["error"]
            assert expected in message and settings["api_key"] not in message and "private-row" not in message
        else:
            raise AssertionError("Invalid cloud configuration or reply accepted")

    with patch("agent_adapters.build_opener", return_value=client):
        for model in ("deepseek-chat", "deepseek-reasoner"):
            reject("/api/cloud/settings", {**settings, "model": model}, "deepseek-flash")
        reject("/api/cloud/settings", {**settings, "url": settings["url"] + "/anthropic"}, "官方直连")
        assert not client.open.called
        client.open.return_value = BytesIO(audit.encode({"choices": [{"message": {"content": '{"ok":true}'}}]}).encode())
        result = fetch(base, "/api/cloud/test", {**settings, "question": "private-row", "path": "private-row"})
        request = client.open.call_args.args[0]
        assert request.full_url == result["endpoint"] == "https://api.deepseek.com/chat/completions"
        assert b"private-row" not in request.data and settings["api_key"].encode() not in request.data
        body = json.loads(request.data)
        assert body["model"] == "deepseek-flash" and body["thinking"] == {"type": "disabled"}
        assert body["response_format"] == {"type": "json_object"} and body["max_tokens"] > 0
        for code, detail, hint in [(400, "Model Not Exist", "模型参数"), (400, "maximum context length", "上下文"),
                                   (400, "response_format", "JSON"), (401, "", "认证失败"), (402, "", "余额不足")]:
            data = audit.encode({"error": {"message": detail + " private-row " + settings["api_key"]}})
            client.open.side_effect = HTTPError(request.full_url, code, "error", {}, BytesIO(data.encode()))
            reject("/api/cloud/test", settings, hint)
        assert settings["api_key"].encode() not in history.read_bytes()


def verify_cloud_workbook(base, path, history):
    import cloud_workbook
    structured = {"analysis": " 需要检查去重。 ",
                  "findings": [{"point": p, "evidence": "订单主表"} for p in ("重复", "重复", "空值", "取消", "退款")],
                  "actions": ["核对主键", "核对主键", "检查关联", "检查状态"], "limitation": "需跨批复核"}
    with patch("agent_adapters.run_adapter", return_value=structured) as respond_once:
        brief = cloud_workbook.analyze(None, "核对订单", [[]])
        assert brief["analysis"] == "需要检查去重。" and brief["calls"] == 1
        assert len(brief["findings"]) == 3 and brief["findings"][0]["evidence"] == "订单主表"
        assert brief["actions"] == ["核对主键", "检查关联"] and brief["limitation"] == "需跨批复核"
        assert cloud_workbook.FINAL_FORMAT in respond_once.call_args.args[2]
    fallback = cloud_workbook.final_answer({"analysis": "仅返回正文", "findings": [None], "actions": "正文"}, 1)
    assert fallback["analysis"] == "仅返回正文" and not fallback["actions"] and not fallback["findings"]
    settings = {"url": "https://api.openai.com/v1", "model": "gpt-5.4-mini", "api_key": "test-key-ephemeral"}
    query = {"path": str(path), "question": "核对各表的分组", "cloud": settings}
    client = Mock()
    sent = []

    def respond(request, timeout):
        assert request.full_url == settings["url"] + "/chat/completions"
        assert request.get_header("Authorization") == "Bearer " + settings["api_key"]
        assert settings["api_key"].encode() not in request.data and str(path).encode() not in request.data
        data = json.loads(request.data)
        assert data["model"] == settings["model"]
        assert "thinking" not in data and "max_tokens" not in data
        sent.append(json.loads(data["messages"][1]["content"]))
        assert (cloud_workbook.FINAL_FORMAT in data["messages"][0]["content"]) == ("summaries" in sent[-1])
        result = {"analysis": "完成核对"}
        return BytesIO(audit.encode({"choices": [{"message": {"content": audit.encode(result)}}]}).encode())

    def rejected(data):
        try:
            fetch(base, "/api/cloud/analyze", data)
        except HTTPError as error:
            assert error.code == 400
            return
        raise AssertionError("Unexpected upload")

    client.open.side_effect = respond
    with patch("agent_adapters.build_opener", return_value=client):
        assert fetch(base, "/api/cloud/settings", settings)["model"] == settings["model"]
        local = {**query, "cloud": {"url": settings["url"], "model": settings["model"]}}
        preview = fetch(base, "/api/cloud/preview", local)
        assert preview["batches"] > 1 and preview["calls"] == preview["batches"] + 1
        assert preview["max_calls"] == 2 * preview["calls"]
        data = {**query, "ticket": preview["ticket"], "confirmed": True}
        rejected({**data, "confirmed": False})
        rejected({**data, "cloud": {**settings, "url": "https://model.example/v1"}})
        rejected(data)
        with patch.object(cloud_workbook, "MAX_BATCHES", 1):
            try:
                fetch(base, "/api/cloud/preview", local)
            except HTTPError as error:
                assert error.code == 400
            else:
                raise AssertionError("Oversized input silently truncated")
        data["ticket"] = fetch(base, "/api/cloud/preview", local)["ticket"]
        assert not client.open.called
        result = fetch(base, "/api/cloud/analyze", data)
        rejected(data)
        assert result["analysis"] == "完成核对" and result["calls"] == len(sent) == preview["calls"]
        assert len(sent[-1]["summaries"]) == preview["batches"]
        rows = Counter()
        for item in sent[:-1]:
            for sheet in item["sheets"]:
                rows[sheet["sheet"]] += len(sheet["rows"])
        with closing(load_workbook(path, read_only=True, data_only=False)) as book:
            assert [s["name"] for s in preview["sheets"]] == book.sheetnames
            for sheet in book:
                sheet.reset_dimensions()
                assert rows[sheet.title] == sum(any(v is not None for v in row)
                                                for row in sheet.iter_rows(values_only=True))
        assert max(rows.values()) > 1000
        assert settings["api_key"].encode() not in history.read_bytes()
        assert "完成核对".encode() not in history.read_bytes()

    # The page configuration also works without server-side model environment variables.
    workbook = audit.load_input(path)
    defaults = audit.proposals(workbook)
    sql = audit.compile_query("orders", defaults["orders"], workbook["months"])
    with patch("model.run_adapter") as adapter:
        adapter.side_effect = [defaults, {"sql": sql}]
        params = {"path": str(path), "model": True, "cloud": settings,
                  "document": "有效订单数：按订单号去重。核验页面配置。"}
        opened = fetch(base, "/api/import", params)
        result = fetch(base, "/api/run", {**params, "version": opened["version"], "mode": "excel", "baseline_type": "history",
                                         "months": opened["months"], "confirmed_fields": defaults,
                                         "rules": {"orders": defaults["orders"]}})
        assert result["metrics"]["orders"]["sql_checks"]["model"]["rule"]["different"] == 0
        assert adapter.call_count == 2
        for call in adapter.call_args_list:
            assert call.args[1] == (settings["url"] + "/chat/completions", settings["model"], settings["api_key"])
            assert not {"sources", "sheets", "rows", "report_sql"}.intersection(call.args[3])
        assert settings["api_key"].encode() not in history.read_bytes()


def verify_drilldowns(base, payload, actual):
    rows = [r for m in actual["metrics"].values() for r in m["rows"]]
    details = [r["drilldown"] for r in rows]
    assert all(0 < len(d["items"]) <= 20 for d in details)
    assert sum(len(d["items"]) for d in details) <= audit.MAX_DETAIL_ROWS
    assert sum(len(audit.encode({"drilldown": d}).encode()) for d in details) <= audit.MAX_DETAIL_BYTES
    for detail in details:
        items = detail["items"]
        assert items == sorted(items, key=lambda item: (-abs(item["value"]), item["id"]))
        assert len({item["id"] for item in items}) == len(items)
    assert any(item["value"] < 0 for d in details for item in d["items"])
    original = fetch(base, f'/api/history/{actual["id"]}')
    for metric in original["metrics"].values():
        for row in metric["rows"]:
            del row["drilldown"]
    assert agent_review.task(actual) == agent_review.task(original)

    group = actual["metrics"]["gmv"]["rows"][0]
    selection = [["gmv", group["bucket"]]]
    request = confirmed_export(base, actual["id"], selection)
    with urlopen(request, timeout=10) as response, closing(load_workbook(BytesIO(response.read()))) as book:
        exported = list(book["偏差下钻"].iter_rows(min_row=8, values_only=True))
        assert len(exported) == 20 and all(r[1:3] == ("月度 GMV", group["bucket"]) for r in exported)
        for row, item in zip(exported, group["drilldown"]["items"], strict=True):
            assert row[4] == item["id"] and abs(row[6] - item["value"]) < 1e-8
    single = fetch(base, "/api/run", {**payload, "mode": "excel", "baseline_type": "history", "top_n": 1})
    for metric, result in single["metrics"].items():
        for row, full in zip(result["rows"], actual["metrics"][metric]["rows"], strict=True):
            assert row["drilldown"]["items"] == full["drilldown"]["items"][:1]
    try:
        fetch(base, "/api/run", {**payload, "mode": "excel", "baseline_type": "history", "top_n": 51})
    except HTTPError as error:
        assert error.code == 400 and "下钻" in json.load(error)["error"]
    else:
        raise AssertionError("Accepted oversized drilldown")


def verify_thresholds(path, history, original):
    workbook = audit.select_period(audit.load_input(path), original["months"])
    with TemporaryDirectory(dir=history.parent) as folder:
        config = json.loads(audit.REGISTRY_FILE.read_text(encoding="utf-8-sig"))
        config["metrics"]["gmv"]["tolerance"]["absolute"] = 4399
        config["metrics"]["orders"]["tolerance"]["relative"] = 0.13
        config["metrics"]["units"]["materiality"] = 13
        settings = Path(folder) / "metrics.json"
        settings.write_text(audit.encode(config), encoding="utf-8")
        with patch.object(audit, "REGISTRY_FILE", settings):
            revised = audit.run_audit(workbook, original["rules"], "excel")
    for key, result in revised["metrics"].items():
        for before, after in zip(original["metrics"][key]["rows"], result["rows"], strict=True):
            if after["status"] == "通过" and before["status"] == "数值偏差":
                assert after["severity"] == "正常" and "容差" in after["reason"]
                assert all(after[k] == before[k] for k in ("bucket", "reported", "expected", "difference", "cells"))
            else:
                assert {**before, "severity": after["severity"]} == after
            if after["status"] == "重算缺行":
                assert after["severity"] == "阻断"
            else:
                assert before["severity"] == "重要"
    rows = revised["metrics"]
    for metric in rows.values():
        for trial in metric.get("trials", []):
            assert all(float(trial["residuals"][bucket]) == 0 for bucket in trial["matched"])
    assert [r["severity"] for r in rows["gmv"]["rows"][:2]] == ["正常", "重要"]
    assert [r["severity"] for r in rows["orders"]["rows"][:2]] == ["正常", "重要"]
    units = {r["difference"]: r["severity"] for r in rows["units"]["rows"]}
    assert units["9"] == "提示" and units["13"] == "重要" and units["-110"] == "重要"

    # Change the unit of one real report value in memory only.
    month = workbook["reports"]["07"]["rows"][0][1]
    month["下单转化率"] *= 100
    scaled = audit.run_audit(workbook, {"conversion": original["rules"]["conversion"]}, "excel")
    row = next(r for r in scaled["metrics"]["conversion"]["rows"] if r["bucket"] == month["月份"])
    assert row["reported"] == month["下单转化率"] and row["status"] == "数值偏差"
    assert "疑似以百分数存储" in row["reason"]


def verify_verdicts(base, payload, actual, history):
    run_id = actual["id"]
    bucket = actual["metrics"]["orders"]["rows"][0]["bucket"]
    submission = {"run_id": run_id, "metric": "orders", "bucket": bucket,
                  "verdict": "待查", "note": "=请核对订单去重"}
    with closing(sqlite3.connect(history)) as db:
        snapshot = db.execute("SELECT result FROM runs WHERE id=?", (run_id,)).fetchone()
        reviews = db.execute("SELECT * FROM agent_reviews").fetchall()
        fetch(base, "/api/verdict", submission)
        saved = fetch(base, "/api/verdict", {**submission, "verdict": "已确认原因"})
        assert db.execute("SELECT result FROM runs WHERE id=?", (run_id,)).fetchone() == snapshot
        assert db.execute("SELECT * FROM agent_reviews").fetchall() == reviews
    for invalid in ({"verdict": "通过"}, {"bucket": ""}, {"metric": "unknown"}, {"note": "A" * 1001}):
        try:
            fetch(base, "/api/verdict", {**submission, **invalid})
        except HTTPError as error:
            assert error.code == 400
        else:
            raise AssertionError("Invalid verdict accepted")
    annotated = fetch(base, f"/api/history/{run_id}")
    assert annotated["metrics"]["orders"]["rows"][0]["judgment"] == saved
    before, after = agent_review.task(actual), agent_review.task(annotated)
    assert before.pop("task_id") != after.pop("task_id")
    assert saved["note"] not in audit.encode(after)
    before["metrics"]["orders"]["verdict_counts"]["已确认原因"] += 1
    assert before == after
    again = fetch(base, "/api/run", {**payload, "mode": "excel", "baseline_type": "history"})
    row = again["metrics"]["orders"]["rows"][0]
    assert row["previous_judgment"] == saved and "judgment" not in row
    assert not again["drift"] and not again["uncompared"]
    other = fetch(base, "/api/run", {**payload, "mode": "excel", "baseline_type": "history", "rules": {
        "orders": {**payload["rules"]["orders"], "deduplicate": False}}})
    assert "previous_judgment" not in other["metrics"]["orders"]["rows"][0]
    for target in (run_id, again["id"]):
        request = confirmed_export(base, target, [["orders", bucket]])
        with urlopen(request, timeout=10) as response, closing(load_workbook(BytesIO(response.read()))) as book:
            sheet = book["筛查结果"]
            if target == run_id:
                assert sheet["K8"].value == "已确认原因" and sheet["L8"].value == saved["note"]
                assert sheet["L8"].data_type == "s"
            else:
                assert sheet["K8"].value is None and saved["note"] in sheet["M8"].value


def verify_drift(path, history):
    workbook = audit.load_input(path)
    workbook = audit.select_period(workbook, workbook["period"]["report"])
    rules = {"orders": audit.proposals(workbook)["orders"]}
    with TemporaryDirectory(dir=history.parent) as folder:
        db = Path(folder) / "drift.sqlite3"
        original = save_run(db, audit.run_audit(workbook, rules, "excel"))
        assert original["baseline"] is None and original["uncompared"] == ["orders"]
        # Exercise the model SQL route locally with an equivalent query.
        def equivalent(metric, rule):
            return "SELECT bucket, value FROM (" + audit.compile_query(metric, rule, workbook["months"]) + ")"
        same = save_run(db, audit.run_audit(workbook, rules, "excel", equivalent))
        assert same["engine"] != original["engine"] and same["baseline"] == original["id"]
        assert not same["drift"] and not same["uncompared"]

        db = Path(folder) / "monthly.sqlite3"
        first = workbook["months"][0]
        partial = {**workbook, "months": workbook["months"][1:]}
        recent = save_run(db, audit.run_audit(partial, rules, "excel"))
        full = save_run(db, audit.run_audit(workbook, rules, "excel"))
        assert full["baseline"] == recent["id"] and full["uncompared_groups"] == {"orders": [first]}
        newest = save_run(db, audit.run_audit(partial, rules, "excel"))
        orders = workbook["sources"]["orders"]
        removed = next(row[0] for row in orders if row[1][:7] == first and row[3] in rules["orders"]["states"])
        sources = {**workbook["sources"], "orders": [row for row in orders if row[0] != removed]}
        updated = {**workbook, "sources": sources, "source_hash": audit.fingerprint(sources)}
        changed = save_run(db, audit.run_audit(updated, rules, "excel"))
        assert changed["source_hash"] != full["source_hash"] and not changed["uncompared"]
        assert changed["baseline_ids"] == [newest["id"], full["id"]]
        assert len(changed["drift"]) == 1
        change = changed["drift"][0]
        assert change["bucket"] == first and change["baseline_id"] == full["id"]
        assert change["before_reported"] == change["after_reported"]
        assert change["before_expected"] - change["after_expected"] == 1


def verify_definition_checks(base, path, history):
    note = "# 稽核口径\n## 月份归属\n旧版曾按支付时间，已废止。按下单时间。\nGMV：含运费，扣除优惠，扣除截至月末的退款。"
    source = {"path": path, "document": note}
    opened = fetch(base, "/api/import", source)
    gmv = opened["rules"]["gmv"]
    assert gmv["include_shipping"] is True and gmv["time_field"] == "下单时间"
    assert opened["extracted"]["gmv"]["refund_cutoff"]["value"] == "month_end"
    fields = opened["extracted"]["gmv"]
    assert set(fields) == set(audit.DEFINITIONS["gmv"]["rule_fields"])
    assert fields["refund_cutoff"]["state"] == "已识别" and "月末" in fields["refund_cutoff"]["quote"]
    assert fields["refund_cutoff"]["cell"].startswith("补充文档")
    assert fields["states"]["state"] == "未识别" and gmv["states"]
    competing = fetch(base, "/api/import", {**source, "document": note + "不含运费。"})
    assert competing["extracted"]["gmv"]["include_shipping"]["state"] == "文档冲突"
    assert competing["rules"]["gmv"]["include_shipping"] is None
    rule = {**gmv, "include_shipping": False}
    sql = audit.compile_query("gmv", gmv, opened["period"]["report"]) + "\n-- local-only-query"
    payload = {**source, "months": opened["period"]["report"], "confirmed_fields": {"gmv": rule}, "rules": {"gmv": rule}, "version": opened["version"], "mode": "excel", "baseline_type": "history"}
    checked = fetch(base, "/api/run", {**payload, "report_sql": {"gmv": sql}})
    metric = checked["metrics"]["gmv"]
    assert any(i.get("field") == "include_shipping" for i in metric["document_issues"])
    assert metric["sql_checks"]["business"]["rule"]["different"] == 6
    samples = metric["sql_checks"]["business"]["examples"]
    assert len(samples) == 6 and all(s["sql"] != s["expected"] for s in samples)
    assert "local-only-query" not in audit.encode(checked)
    assert "local-only-query" not in audit.encode(agent_review.task(checked))
    evidence = {item["id"] for item in agent_review.task(checked)["evidence"]}
    assert {"gmv-document-include_shipping", "gmv-sql-business"} <= evidence
    with urlopen(confirmed_export(base, checked["id"]), timeout=10) as response:
        report = response.read().decode()
        assert "文档与代码核对" in report and "风险清单" in report and "校验 SQL" in report
        assert "local-only-query" not in report and "确认口径与文档不符" in report
        assert "### 文档核对" in report and "未识别" in report and "有效状态" in report
        assert "原文仅存本机" in report and audit.fingerprint(sql)[:12] in report
    with closing(sqlite3.connect(history)) as db:
        assert db.execute("SELECT sql FROM business_sql WHERE run_id=? AND metric='gmv'",
                          (checked["id"],)).fetchone() == (sql,)
        assert "local-only-query" not in db.execute("SELECT result FROM runs WHERE id=?", (checked["id"],)).fetchone()[0]
    fetch(base, "/api/run", payload)
    revised = sql + " revised"
    next_run = fetch(base, "/api/run", {**payload, "report_sql": {"gmv": revised}})
    [change] = next_run["drift"]
    assert change["baseline_id"] == checked["id"] and change["kind"] == "business_sql"
    assert (change["before"], change["after"]) == (audit.fingerprint(sql)[:12], audit.fingerprint(revised)[:12])
    with urlopen(confirmed_export(base, next_run["id"]), timeout=10) as response:
        report = response.read().decode()
        assert "业务 SQL 已变更" in report and "local-only-query" not in report
    assert not fetch(base, "/api/run", {**payload, "report_sql": {"gmv": revised}})["drift"]
    rejected = fetch(base, "/api/run", {**payload, "report_sql": {"gmv": "DELETE FROM orders"}})
    assert rejected["metrics"]["gmv"]["sql_checks"]["business"]["error"]
    assert rejected["metrics"]["gmv"]["rows"] == metric["rows"]
    changed = fetch(base, "/api/run", {**payload, "rules": {"gmv": gmv}})
    assert any(c.get("field") == "include_shipping" for c in changed["rule_changes"])
    assert not changed["baseline"]
    workbook = audit.select_period(audit.load_input(path), opened["period"]["report"])
    model_run = audit.run_audit(workbook, {"gmv": rule}, "excel", lambda *_: sql)
    assert model_run["metrics"]["gmv"]["sql_checks"]["model"]["rule"]["different"] == 6
    assert model_run["metrics"]["gmv"]["sql"] == metric["sql"]
    assert model_run["metrics"]["gmv"]["rows"] == metric["rows"]
    with TemporaryDirectory(dir=history.parent) as folder:
        history = Path(folder) / "scope.sqlite3"
        original = save_run(history, audit.run_audit(workbook, audit.proposals(workbook), "excel"))
        subset = save_run(history, audit.run_audit(workbook, {"gmv": rule}, "excel"))
        assert subset["baseline"] == original["id"] and not subset["drift"]
        other_path = {**workbook, "path": str(Path(folder) / workbook["name"])}
        isolated = save_run(history, audit.run_audit(other_path, {"gmv": rule}, "excel"))
        assert isolated["baseline"] is None and not isolated["rule_changes"]


def verify_model_numbers(history):
    import cloud_workbook
    from unittest import TestCase

    check = TestCase()
    payload = {"run_id": 7, "task_id": "test9944", "metrics": {
        "gmv": {"label": "近30日GMV", "eligible_count": 1, "field_84": "-1234.50", "rate": "12.5%"},
        "orders": {"eligible_count": 1}},
        "evidence": [{"metric": metric, "state": "可复现", "id": metric + "-trial-77", "bucket_count": 1}
                     for metric in ("gmv", "orders")]}

    def reply(**overrides):
        item = {"metric": "gmv", "evidence_ids": ["gmv-trial-77"],
                "assessment": "近30日GMV差额 −1,234.50 元，约 -1235 元，占比12.5%。",
                "next_check": "核对 gmv-trial-77 的 field_84", **overrides}
        return {"run_id": 7, "task_id": payload["task_id"], "items": [item]}

    assert agent_review.validate(reply(), payload)["items"][0]["confidence"] == "中"
    for field in ("assessment", "next_check"):
        for claim in ("已 核 实为重复入账", "差异源于接口漏传", "退款延迟导致偏差", "Root cause: duplicate import"):
            with check.assertRaisesRegex(ValueError, "未核实"):
                agent_review.validate(reply(**{field: claim}), payload)
    confirmed = {**payload, "evidence": [{**payload["evidence"][0], "state": "已确认", "title": "差异源于运费"}]}
    assert agent_review.validate(reply(assessment="差异源于运费。"), confirmed)["items"][0]["confidence"] == "高"
    with check.assertRaisesRegex(ValueError, "未核实"):
        agent_review.validate(reply(assessment="差异源于重复入账"), confirmed)
    with check.assertRaisesRegex(ValueError, "未核实"):
        agent_review.validate(reply(assessment="已确认重复入账"), confirmed)
    agent_review.validate(reply(assessment="差额是-1235元"), payload)
    pending = agent_review.validate(reply(assessment="请核对运费"), payload)
    assert not agent_review.approved(pending)
    for decision in ("采纳", "修改后采纳", "驳回"):
        pending["items"][0]["review"] = {"decision": decision, "final_assessment": "复核文本"}
        assert agent_review.approved(pending) == ({} if decision == "驳回" else {"gmv": "复核文本"})
    invented = reply(assessment="重算缺行1162")
    with check.assertRaisesRegex(ValueError, "未核实"):
        agent_review.validate(invented, payload)
    with check.assertRaisesRegex(ValueError, "引用了输入中不存在的数值：1162"):
        agent_review.validate(invented, payload)
    with check.assertRaisesRegex(ValueError, "同一指标"):
        agent_review.validate(reply(evidence_ids=["orders-trial-77"]), payload)
    for value in ("77", "84", "30", "9944", "1234.50", "1,162.8%", "-1,162"):
        with check.assertRaisesRegex(ValueError, "引用了输入中不存在的数值"):
            agent_review.validate(reply(next_check=f"核对{value}项"), payload)

    with TemporaryDirectory(dir=history.parent) as folder:
        path = Path(folder) / "review.sqlite3"

        def review(responses):
            with patch("agent_review.adapters", return_value={"test": ("mock", None)}), \
                    patch("agent_review.run_adapter", side_effect=responses) as adapter, \
                    patch("agent_review.Thread") as thread:
                thread.side_effect = lambda target, **kw: Mock(start=target)
                assert agent_review.start(path, payload, "test")["status"] == "running"
                assert adapter.call_count == len(responses)
                assert adapter.call_args_list[0].args[2] == agent_review.INSTRUCTION
                assert all(call.args[3] == payload for call in adapter.call_args_list)
                if len(responses) == 2:
                    assert "上一次返回未通过校验：" in adapter.call_args.args[2]
                state = agent_review.lookup(path, 7)
                assert state["calls"] == adapter.call_count and state["retries"] == adapter.call_count - 1
                return state

        failed = review([invented, reply(next_check="检查799行")])
        assert failed["status"] == "failed" and "引用了输入中不存在的数值：799" in failed["error"]
        unsupported = reply(assessment="差额由运费导致")
        rejected = review([unsupported, unsupported])
        assert rejected["status"] == "failed" and "未核实" in rejected["error"] and "items" not in rejected
        assert review([invented, reply()])["status"] == "done"
        assert review([json.JSONDecodeError("错误", "{", 1), reply()])["status"] == "done"
        assert review([ValueError("连接失败")])["status"] == "failed"

    # Different metrics, group names, dates and units cannot lend each other values.
    scoped = json.loads(audit.encode(payload))
    scoped["metrics"]["orders"]["example_deltas"] = [{"bucket": "2026-05", "difference": 1162}]
    scoped["metrics"]["gmv"]["example_deltas"] = [
        {"bucket": "2026-05", "reported": 115, "expected": 100, "difference": "15"},
        {"bucket": "2026-06", "reported": 290, "expected": 300, "difference": "-10"}]
    scoped["evidence"][0]["buckets"] = ["2026-05"]
    scoped["evidence"].append({**scoped["evidence"][0], "id": "gmv-other", "buckets": ["2026-06"]})
    for text in ("重算缺行1162", "金额偏差15%", "重算缺行2026", "差额100元", "报表100元",
                 "差额-10元", "差额15件", "差额15万元", "2026-06差额15元", "偏低15元", "差额1元"):
        with check.assertRaises(ValueError, msg=text):
            agent_review.validate(reply(assessment=text), scoped)
    agent_review.validate(reply(assessment="2026-05 报表115元，重算100元，偏高15元"), scoped)
    agent_review.validate(reply(assessment="2026-06 偏低10元", next_check="核对", evidence_ids=["gmv-other"]), scoped)
    both = ["gmv-trial-77", "gmv-other"]
    with check.assertRaises(ValueError):
        agent_review.validate(reply(assessment="2026-05差额-10元，2026-06差额15元", evidence_ids=both), scoped)
    agent_review.validate(reply(assessment="2026-05差额15元，2026-06差额-10元", evidence_ids=both), scoped)
    conversion = {"run_id": 7, "task_id": "test9944", "metrics": {"conversion": {
        "eligible_count": 1, "example_deltas": [{"bucket": "2026-05", "difference": "0.015", "expected": 0.12}]}},
        "evidence": [{"metric": "conversion", "state": "可复现", "id": "c", "bucket_count": 1, "buckets": ["2026-05"]}]}
    rate = reply(metric="conversion", assessment="重算12%，差额1.5个百分点", evidence_ids=["c"], next_check="核对")
    agent_review.validate(rate, conversion)
    rate["items"][0]["assessment"] = "差额1.5%"
    with check.assertRaises(ValueError):
        agent_review.validate(rate, conversion)

    parts = [[{"sheet": "主表", "first_row": [1, ["金额"]], "rows": [[1, ["金额"]], [2, [59.9]]]}],
             [{"sheet": "明细", "first_row": [1, ["金额"]], "rows": [[1, ["金额"]], [2, [45]]]}]]
    notes = [{"analysis": "主表 59.9 元"}, {"analysis": "明细 45 元"}]
    with patch("agent_adapters.run_adapter", side_effect=notes + [{"analysis": "主表约60元，明细45元"}]):
        assert cloud_workbook.analyze(None, "核对", parts)["calls"] == 3
    with patch("agent_adapters.run_adapter", return_value={"analysis": "无法确定原因"}):
        assert cloud_workbook.analyze(None, "核对", parts[:1])["analysis"] == "无法确定原因"
    cause = "原因是漏记退款"
    for output in ({"analysis": cause}, {"actions": [cause]}, {"limitation": cause},
                   {"findings": [{"point": cause}]}, {"findings": [{"point": "金额", "evidence": cause}]}):
        with patch("agent_adapters.run_adapter", return_value={**notes[0], **output}), \
                check.assertRaisesRegex(ValueError, "未核实"):
            cloud_workbook.analyze(None, "原因是漏记退款吗？", parts[:1])
    for prefix in ([], notes):
        with patch("agent_adapters.run_adapter", side_effect=prefix + [{"analysis": cause}] * 2), \
                check.assertRaisesRegex(ValueError, "未核实"):
            cloud_workbook.analyze(None, "核对", parts)
    wrong = {"analysis": "检查差额", "findings": [{"point": "金额", "evidence": "差14.9元"}]}
    with patch("agent_adapters.run_adapter", side_effect=notes + [wrong, wrong]) as calls, \
            check.assertRaisesRegex(ValueError, r"第 3/3 步失败.*实际请求 4 次，含重试 1 次.*引用了输入中不存在的数值：14\.9"):
        cloud_workbook.analyze(None, "核对", parts)
    assert calls.call_count == 4
    assert calls.call_args_list[2].args[3] == calls.call_args_list[3].args[3]
    assert "上一次返回未通过校验" in calls.call_args.args[2]
    with patch("agent_adapters.run_adapter", return_value={"analysis": "缺行799"}), \
            check.assertRaisesRegex(ValueError, "第 1/1 步失败.*实际请求 2 次.*799"):
        cloud_workbook.analyze(None, "核对", [[]])


    # Retry only the failed batch. Neither the question nor other batches can justify a value.
    bad = {"analysis": "发现799元"}
    with patch("agent_adapters.run_adapter", side_effect=[bad, bad]) as adapter, \
            check.assertRaisesRegex(ValueError, "第 1/2 批.*实际请求 2 次，含重试 1 次.*799"):
        cloud_workbook.analyze(None, "是否有799元？", parts)
    assert adapter.call_count == 2
    with patch("agent_adapters.run_adapter", side_effect=[bad, *notes, wrong, notes[0]]) as adapter:
        result = cloud_workbook.analyze(None, "核对", parts)
        assert (result["planned_calls"], result["calls"], result["retries"]) == (3, 5, 2)
        assert adapter.call_count == result["calls"]
        assert [call.args[3].get("batch") for call in adapter.call_args_list] == [1, 1, 2, None, None]
        assert "799" not in audit.encode(adapter.call_args.args[3])
    with patch("agent_adapters.run_adapter", side_effect=[{"analysis": ""}, notes[0]]):
        result = cloud_workbook.analyze(None, "核对", parts[:1])
        assert (result["batches"], result["calls"], result["retries"]) == (1, 2, 1)
    with patch("agent_adapters.run_adapter", side_effect=ValueError("连接失败")) as adapter, \
            check.assertRaisesRegex(ValueError, "实际请求 1 次，含重试 0 次.*连接失败"):
        cloud_workbook.analyze(None, "核对", parts)
    assert adapter.call_count == 1
    sheet = {"sheet": "月报", "first_row": [1, ["金额", "订单号"]],
             "rows": [[2, [15, 799]], [3, [{"formula": "=12+34", "cached": 46}, 1162]]]}
    for text in ("金额799元", "偏差15%", "金额3元", "金额34元", "金额1162元"):
        with patch("agent_adapters.run_adapter", return_value={"analysis": text}), check.assertRaises(ValueError):
            cloud_workbook.analyze(None, "核对", [[sheet]])
    with patch("agent_adapters.run_adapter", return_value={"analysis": "第2至3行，合计61元"}):
        assert cloud_workbook.analyze(None, "核对", [[sheet]])["calls"] == 1


def verify_agent_scope(actual):
    task = agent_review.task(actual)
    examples = task["metrics"]["gmv"]["example_deltas"]
    assert set(examples[0]) == {"bucket", "reported", "expected", "difference", "status", "severity"}
    assert examples[0]["bucket"] == "2026-05"
    assert task["metrics"]["units"]["anomalies"] == 11
    assert sum(r["severity"] == "阻断" for r in task["metrics"]["units"]["example_deltas"]) == 3
    legacy = json.loads(audit.encode(actual))
    for row in legacy["metrics"]["gmv"]["rows"]:
        row.pop("severity")
    assert agent_review.task(legacy)["metrics"]["gmv"]["example_deltas"] == examples
    for row in legacy["metrics"]["gmv"]["rows"]:
        row["severity"] = "提示"
    hints = agent_review.task(legacy)
    assert hints["metrics"]["gmv"]["hint_count"] == 6 and not hints["metrics"]["gmv"]["example_deltas"]
    confirmed = agent_review.task(actual)
    confirmed["evidence"].append({"metric":"gmv", "id":"gmv-rule-1", "state":"已确认", "title":"运费差异"})
    def validate(payload, keys, **extra):
        item = {"metric": "gmv", "assessment": "已核实运费处理不同", "next_check": "核对运费",
                "evidence_ids": keys, **extra}
        reply = {"run_id": payload["run_id"], "task_id": payload["task_id"], "items": [item]}
        return agent_review.validate(reply, payload)["items"][0]
    assert validate(confirmed, ["gmv-rule-1"])["confidence"] == "高"
    weak = next(e["id"] for e in confirmed["evidence"] if e["metric"] == "gmv" and e["state"] != "已确认")
    assert validate(confirmed, ["gmv-rule-1", weak], assessment="可能是运费差异")["confidence"] == "低"
    for p, refs, extra in [(confirmed, ["gmv-rule-1", weak], {}), (confirmed, ["gmv-rule-1"], {"confidence": "高"}),
                           (hints, [weak], {"assessment": "需要排查"})]:
        try:
            validate(p, refs, **extra)
        except ValueError:
            continue
        raise AssertionError("Invalid agent item accepted")


def verify_agent_decisions(base, actual, history):
    run_id = actual["id"]
    current = fetch(base, f"/api/history/{run_id}")
    task = agent_review.task(current)
    evidence = next(i for i in task["evidence"] if i["metric"] == "orders")
    post = {"run_id": run_id, "task_id": task["task_id"]}
    item = {"metric": "orders", "assessment": "待比对订单过滤范围", "next_check": "核查订单状态",
            "evidence_ids": [evidence["id"]]}
    fetch(base, "/api/agent/import", {"run_id": run_id, "result": {**post, "items": [item]}})
    data = {**post, "metric": "orders", "original_assessment": item["assessment"]}
    with closing(sqlite3.connect(history)) as db:
        raw = db.execute("SELECT * FROM agent_reviews WHERE run_id=?", (run_id,)).fetchone()
        for override in ({"final_assessment": ""}, {"task_id": "stale"}, {"final_assessment": item["assessment"]}):
            try:
                fetch(base, "/api/agent/decision", {**data, "decision": "修改后采纳", "final_assessment": "新文本", **override})
            except HTTPError as error:
                assert error.code == 400
            else:
                raise AssertionError("Invalid decision accepted")
        for decision, final in (("采纳", item["assessment"]), ("修改后采纳", "已比对状态集合"), ("驳回", "")):
            state = fetch(base, "/api/agent/decision", {**data, "decision": decision, "final_assessment": final})
            assert state["items"][0]["review"]["final_assessment"] == final
            with urlopen(confirmed_export(base, run_id)) as response:
                report = response.read().decode()
                assert (final in report and "人工复核后" in report) if final else item["assessment"] not in report
            bucket = actual["metrics"]["orders"]["rows"][0]["bucket"]
            request = confirmed_export(base, run_id, [["orders", bucket]])
            with urlopen(request) as response, closing(load_workbook(BytesIO(response.read()))) as book:
                assert book["筛查结果"]["N8"].value == (final or None)
                if not final:
                    assert "Agent复核" not in book.sheetnames
        assert db.execute("SELECT COUNT(*) FROM agent_decisions WHERE run_id=?", (run_id,)).fetchone()[0] == 1
        assert db.execute("SELECT * FROM agent_reviews WHERE run_id=?", (run_id,)).fetchone() == raw
    assert fetch(base, f"/api/history/{run_id}") == current
    later = fetch(base, f"/api/agent/status/{run_id + 1}")
    assert later["previous_decisions"]["orders"]["decision"] == "驳回" and not later.get("items")


def verify(path, history):
    with ThreadingHTTPServer(("127.0.0.1", 0), Dashboard) as server:
        server.history_path = history
        thread = Thread(target=server.serve_forever, daemon=True)
        thread.start()
        base = f"http://127.0.0.1:{server.server_port}"
        try:
            assert 'id="add"' in fetch(base, "/")
            assert "showModal" in fetch(base, "/app.js")
            imported = fetch(base, "/api/import", {"path": f'"{path}"'})
            assert len(imported["sheets"]) == 8
            assert [sheet["rows"] for sheet in imported["sheets"]] == [40, 1574, 1971, 106, 5500, 6, 11, 9]
            assert imported["rules"]["gmv"]["refund_cutoff"] == "month_end"
            payload = {"path": path, "months": imported["period"]["report"], "confirmed_fields": imported["rules"], "rules": imported["rules"], "version": imported["version"]}
            try:
                fetch(base, "/api/run", {**payload, "version": "stale", "mode": "excel", "baseline_type": "history"})
            except HTTPError as error:
                assert error.code == 400
            else:
                raise AssertionError("Stale workbook confirmation was accepted")

            actual = fetch(base, "/api/run", {**payload, "mode": "excel", "baseline_type": "history"})
            statuses = Counter(row["status"] for metric in actual["metrics"].values() for row in metric["rows"])
            assert statuses == {"数值偏差": 26, "重算缺行": 3}
            assert {risk["count"] for risk in actual["risks"]} == {6, 14, 445}
            assert fetch(base, f'/api/history/{actual["id"]}') == actual
            assert fetch(base, "/api/history")[0]["id"] == actual["id"]
            reimported = fetch(base, "/api/import", {"path": path})
            assert set(reimported["saved"]) == set(audit.METRICS)
            assert "Codex" in fetch(base, "/app.js") and "08_品类基线" in imported["prompt"]
            verify_custom_baseline(base, payload, actual, history, actual["id"])
            verify_cloud(base, verify_flexible_input(base, history), history)
            verify_unmapped_workbook(base, history)
            verify_thresholds(path, history, actual)
            verify_drilldowns(base, payload, actual)
            verify_verdicts(base, payload, actual, history)
            verify_drift(path, history)
            verify_definition_checks(base, path, history)
            verify_agent_scope(actual)
            verify_model_numbers(history)
            verify_agent_decisions(base, actual, history)
            verify_cloud_workbook(base, path, history)
            verify_deepseek(base, history)
            verify_cloud_profiles(base, server, history)
        finally:
            server.shutdown()
            thread.join()

    with closing(audit.make_db(audit.load_input(path))) as db:
        for table, field in (("products", "product_id"), ("items", "order_id"),
                             ("items", "product_id"), ("orders", "order_id")):
            index = f"idx_{table}_{field}"
            assert db.execute("SELECT tbl_name FROM sqlite_master WHERE type='index' AND name=?", (index,)).fetchone() == (table,)
            assert db.execute("SELECT name FROM pragma_index_info(?)", (index,)).fetchall() == [(field,)]
        assert db.execute("PRAGMA query_only").fetchone() == (1,)
        for forbidden in ("DELETE FROM orders", "SELECT sql FROM sqlite_master", "ATTACH DATABASE ':memory:' AS other"):
            try:
                audit.query(db, forbidden)
            except sqlite3.DatabaseError:
                continue
            raise AssertionError(f"Query should be rejected: {forbidden}")

    print(audit.encode({"run": actual["id"], "workbook_statuses": statuses}))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook")
    parser.add_argument("--history", type=Path, required=True)
    args = parser.parse_args()
    verify(args.workbook, args.history)
