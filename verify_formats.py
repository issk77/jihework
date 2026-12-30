"""运行合成格式矩阵：日期/金额解析、19 万行大表、Calamine 与 openpyxl 混合读取对照及取消操作。"""
from contextlib import closing
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook

import audit


RULE = {"time_field": "下单时间", "states": ["已支付"], "deduplicate": True,
        "deduct_discount": False, "include_shipping": False, "refund_cutoff": "none"}


def make_case(path, *, day="2026-01-12", amount=1234.56, state="已支付", month="2026-01",
              duplicate=False, total=None, reported=1234.56):
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "交易"
        sheet.append(["订单编号", "交易状态", "下单日期", "商品总额"] + (["商品总额"] if duplicate else []))
        sheet.append([])
        sheet.append(["X", state, day, amount] + ([0] if duplicate else []))
        if isinstance(day, date):
            sheet["C3"].number_format = "yyyy/mm/dd"
        report = book.create_sheet("财务")
        report.append(["年月", "GMV"])
        report.append([month, reported])
        if total:
            report.append([total, reported])
        book.save(path)
    return audit.load_input(str(path))


def matrix(folder, full=False):
    calamine_diagnostics(folder)
    for encoding in (["utf8", "gb18030"] if full else ["gb18030"]):
        path = folder / f"{encoding}.csv"
        path.write_text("订单号,交易状态\nX,已支付", encoding=encoding)
        try:
            audit.preflight(str(path))
        except ValueError as exc:
            assert path.name in str(exc) and "仅支持 Excel" in str(exc)
        else:
            raise AssertionError("未预览确认的 CSV 不应直接预检")
        assert audit.load_input(str(path))["catalog"][0]["headers"][1] == ["X", "已支付"]
    path = folder / "variant.xlsx"
    book = make_case(path)
    # 1 行 × 4 列订单和 1 行 × 2 列月报，单表均低于上限，合计恰好到界。
    limit = 64 * audit.layout.MIB + 2 * 1024 + 6 * 128
    with patch.object(audit.layout, "MEMORY_LIMIT", limit):
        audit.check_run_memory(book)
        audit.load_input(str(path))
    with patch.object(audit.layout, "MEMORY_LIMIT", limit - 1), patch.object(audit, "make_db") as make_db:
        for call in (lambda: audit.load_input(str(path)), lambda: audit.run_audit(book, {"gmv": RULE}, "excel")):
            try:
                call()
            except ValueError as exc:
                assert "2 行、6 个映射单元格" in str(exc) and "内存" in str(exc) and "拆分" in str(exc)
            else:
                raise AssertionError("超限后不应继续导入或重算")
        make_db.assert_not_called()
    cases = [
        ({"day": date(2026, 1, 12)}, None),
        ({"duplicate": True}, "重复列名"),
        ({"day": 20260112}, None),
        ({"amount": "1.234,56"}, None),
        ({"amount": "£1,234.56", "day": "12/01/2026", "month": 20260112}, None),
        ({"amount": "(1,234)", "day": "2026.01.12", "reported": -1234}, None),
        ({"amount": "1.2.3,45"}, ("交易", "D3", "1.2.3,45")),
        ({"month": "错误月份"}, ("财务", "A2", "错误月份")),
        ({"state": None}, ("交易", "B3", None)),
    ]
    if full:
        cases += [
            ({"state": 1}, "状态码"),
            ({"total": "汇总"}, ("财务", "A3", "汇总")),
            ({"total": "Total:"}, ("财务", "A3", "Total:")),
            ({"amount": "坏金额"}, ("交易", "D3", "坏金额")),
            ({"day": "2026.02.30"}, ("交易", "C3", "2026.02.30")),
        ]
    for options, error in cases:
        book = make_case(path, **options)
        if options.get("day") == "12/01/2026":
            assert book["format_risks"]["03"]["下单时间"]["option"] == "date_order"
            assert not book["period"]["detail"]
            assert audit.run_audit(book, {"gmv": RULE}, "excel")["metrics"]["gmv"]["blocked"]
            book["layout"]["03"]["date_orders"] = {"下单时间": "dmy"}
            book = audit.load_input(str(path), book["layout"])
        rule = {**RULE, "states": ["1"]} if error == "状态码" else RULE
        run = audit.run_audit(book, {"gmv": rule}, "excel")
        result = run["metrics"]["gmv"]
        if error == "重复列名":
            assert "商品金额" in result["blocked"]
            risk = audit.preflight(str(path))["header_risks"][0]
            assert (risk["sheet"], risk["cells"], risk["raw"]) == ("交易", ["D1", "E1"], "商品总额")
        elif isinstance(error, tuple):
            assert result.get("blocked"), options
            assert any((i["sheet"], i["cell"], i["raw"]) == error and i["severity"] == "阻断"
                       for i in run["issues"]), options
        else:
            expected = options.get("reported", 1234.56)
            assert [(r["bucket"], r["expected"], r["reported"], r["status"])
                    for r in result.get("rows", [])] == [("2026-01", expected, expected, "通过")], options


    bad = make_case(path, reported="£乱码")
    result = audit.run_audit(bad, {"gmv": RULE}, "excel")
    assert result["metrics"]["gmv"]["rows"][0]["status"] == "数值格式错误"
    assert (result["issues"][0]["cell"], result["issues"][0]["raw"]) == ("B2", "£乱码")
    for text, expected in [("￥1，234元", 1234), ("¥1,234", 1234), ("12.5%", .125), ("$2千", 2000),
                           ("€1,5万", 15000), ("2万元", 20000), ("(1,234)", -1234)]:
        assert audit.numeric(text) == expected
    for text in ("1,2,3", "1.2.3", "N/A", "1e999", "-(23)", "3%%"):
        assert audit.numeric(text) == text
    with patch.dict(audit.PARSING, date_formats=["%d-%m-%Y"], currency_symbols=["₹"], multipliers={"百": 100},
                    accounting_negative=False, european_decimal=False):
        assert audit.layout.canonical_date("20-01-2026") == "2026-01-20"
        assert audit.numeric("₹3百") == 300 and audit.numeric("(10)") == "(10)"
        assert audit.numeric("1.234,56") == "1.234,56"
    with patch.dict(audit.PARSING, date_formats=["%d/%m/%Y", "%m/%d/%Y"]):
        assert audit.layout.canonical_date("03/04/2026") == "03/04/2026"
    with closing(Workbook()) as wb:
        sheet = wb.active
        sheet.append(["订单号", "订单状态", "下单时间", "支付时间"])
        sheet.append(["A", "已支付", "1/5/2026 2:04", "1/5/2026"])
        sheet.append(["B", "已支付", "1/31/2026 22:56", "31/1/2026"])
        wb.save(path)
        inferred = audit.load_input(str(path))
        assert inferred["sources"]["orders"][0][1:3] == ["2026-01-05 02:04:00", "2026-05-01"]
        assert not inferred["format_risks"]
        sheet.append(["C", "已支付", "31/1/2026", "2026-01-01"])
        wb.save(path)
        conflict = audit.load_input(str(path))
        assert set(conflict["format_risks"]["03"]) == {"下单时间"}
        assert "下单时间" not in conflict["quality"]["dates"]
    mixed_readers(folder)
    if full:
        large_case(folder)


def calamine_diagnostics(folder):
    from importlib.machinery import ModuleSpec
    import workbook_reader as reader
    package = folder / "python_calamine"
    package.mkdir()
    spec = ModuleSpec("python_calamine", None, is_package=True)
    spec.submodule_search_locations = [str(package)]
    other = "cp314" if ".cp313-" in reader.EXTENSION_SUFFIXES[0] else "cp313"
    with patch.dict("sys.modules", {"python_calamine": None}):
        for found, reason in ((None, "未安装"), (spec, "加载失败"), (spec, "不匹配")):
            if reason == "不匹配":
                (package / f"_python_calamine.{other}-win_amd64.pyd").touch()
            with patch.object(reader, "find_spec", return_value=found):
                try:
                    with reader.open_workbook(folder / "old.xls"):
                        raise AssertionError("缺少原生依赖时不能读取二进制文件")
                except ValueError as exc:
                    assert reason in str(exc) and "python-calamine" in str(exc), exc


def mixed_readers(folder):
    from zipfile import ZipFile
    from datetime import datetime
    import workbook_reader as reader
    path = folder / "styled.xlsx"
    with closing(Workbook()) as book:
        s = book.active
        s.title = "样式"
        s["B3"] = "  保留空格  "
        s["C3"] = date(2026, 1, 2)
        s["D3"] = datetime(2026, 1, 2, 13, 34, 35, 125000)
        s["C5"] = 1234.56
        s["C5"].number_format = "#,##0.00"
        book.create_sheet("公式")["A1"] = "=1+1"
        book.create_sheet("错误")["A2"] = "#N/A"
        book.create_sheet("大整数")["A1"] = 9007199254740992
        book.save(path)
    with ZipFile(path) as src, ZipFile(folder / "cached.xlsx", "w") as out:
        for name in src.namelist():
            content = src.read(name)
            if name.endswith("/sheet2.xml"):
                content = content.replace(b"<v />", b"<v>2</v>").replace(b"<v></v>", b"<v>2</v>").replace(b"<v/>", b"<v>2</v>")
            out.writestr(name, content)
    path = folder / "cached.xlsx"
    with patch.object(reader, "FAST_BYTES", 0), reader.open_sources([path]) as mixed, reader.open_workbook(path) as slow:
        for sheet in mixed:
            sheet.reset_dimensions()
            slow[sheet.title].reset_dimensions()
            observed = list(sheet.iter_rows(values_only=True))
            assert observed == list(slow[sheet.title].iter_rows(values_only=True)), (sheet.title, observed)
        assert reader.reader_name(mixed["样式"]) == "Calamine"
        assert reader.reader_name(mixed["大整数"]) == "openpyxl（回退）"
        assert all(reader.reader_name(mixed[name]) == "openpyxl" for name in ("公式","错误"))
        assert next(mixed["公式"].iter_rows(values_only=True))[0] == 2


def large_case(folder):
    path = folder / "large.xlsx"
    with closing(Workbook(write_only=True)) as book:
        orders = book.create_sheet("大表")
        orders.append(["订单号", "订单状态", "下单时间", "商品金额"])
        for n in range(190000):
            orders.append([str(n), "已支付", 20260101, "无法入账" if n == 189999 else 1])
        monthly = book.create_sheet("月报")
        monthly.append(["月份", "GMV"])
        monthly.append(["202601", 189999])
        book.save(path)
    book = audit.load_input(str(path))
    run = audit.run_audit(book, {"gmv": RULE}, "excel")
    assert "blocked" in run["metrics"]["gmv"]
    issue, = run["issues"]
    assert (issue["sheet"], issue["cell"], issue["raw"]) == ("大表", "D190001", "无法入账")
    clean = audit.run_audit(book, {"gmv": RULE}, "excel", isolate=[issue["condition"]])
    assert clean["isolation"]["count"] == 1
    assert clean["metrics"]["gmv"]["rows"][0]["status"] == "通过"
    del book, run, clean
    verify_cancellation(path, issue)


def verify_cancellation(path, issue):
    from concurrent.futures import ThreadPoolExecutor
    import json
    from threading import Thread
    from time import sleep
    from urllib.error import HTTPError
    from urllib.request import Request, urlopen
    from uuid import uuid4
    import server

    with server.DashboardServer(("127.0.0.1", 0), server.Dashboard) as http, ThreadPoolExecutor(1) as pool:
        http.history_path = path.with_suffix(".sqlite3")
        thread = Thread(target=http.serve_forever, daemon=True)
        thread.start()

        def call(route, payload, token=None):
            headers = {"Content-Type": "application/json"}
            if token:
                headers["X-Audit-Operation"] = token
            req = Request(f"http://127.0.0.1:{http.server_port}/api/{route}", audit.encode(payload).encode(), headers)
            with urlopen(req, timeout=180) as response:
                return json.load(response)

        def cancel(route, payload, prefix):
            token = uuid4().hex
            future = pool.submit(call, route, payload, token)
            seen = set()
            while not future.done():
                state = call("progress", {"token": token})
                if state.get("active"):
                    stage = state["stage"]
                    seen.add(stage.split(" · ")[0])
                    if stage.startswith(prefix):
                        reply = call("progress", {"token": token, "cancel": True})
                        assert reply["cancelled"] and not reply["sealed"]
                        break
                sleep(0.1)
            try:
                future.result()
            except HTTPError as error:
                assert error.code == 400 and "已取消" in json.load(error)["error"]
            else:
                raise AssertionError((route, seen))
            assert not call("progress", {"token": token})["active"]
            assert not server.get_history(http.history_path)
            print("19 万行进度与取消", route, sorted(seen))

        try:
            source = {"path": str(path)}
            cancel("import", source, "解析字段")
            data = call("import", source)
            rules = {"gmv": RULE}
            payload = {**source, "mode": "excel", "rules": rules, "confirmed_fields": rules, "months": data["months"],
                       "version": data["version"], "mapping": data["layout"], "isolate": [issue["condition"]]}
            cancel("run", payload, "重算")
            assert http.workbook_cache.workbook["layout"] == data["layout"]
            retry = call("run", payload)
            assert retry["metrics"]["gmv"]["rows"][0]["status"] == "通过"
            assert len(server.get_history(http.history_path)) == 1
        finally:
            http.shutdown()
            thread.join()


if __name__ == "__main__":
    if not __debug__:
        raise RuntimeError("请启用断言。")
    with TemporaryDirectory(dir=Path.cwd()) as folder:
        matrix(Path(folder), full=True)
    print("格式变体全量验证通过。")
