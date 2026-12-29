"""Offline check for the unpacked Windows release using a disposable database."""
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Thread
from urllib.request import Request, ProxyHandler, build_opener

import openpyxl
import server
from workbook_reader import load_calamine


def main():
    try:
        python_calamine = load_calamine()
    except ImportError as error:
        raise SystemExit(f"自检失败。{error}") from None
    if (server.ROOT / "runtime").is_dir():
        for module in (server, openpyxl, python_calamine):
            if not Path(module.__file__).resolve().is_relative_to(server.ROOT):
                raise RuntimeError("发现使用了便携包以外的程序。")
    with TemporaryDirectory(dir=server.ROOT) as folder, server.DashboardServer(("127.0.0.1", 0), server.Dashboard) as http:
        http.history_path = Path(folder) / "history.sqlite3"
        thread = Thread(target=http.serve_forever, daemon=True)
        thread.start()
        try:
            local = build_opener(ProxyHandler({}))

            def call(path, payload=None):
                req = Request(f"http://127.0.0.1:{http.server_port}/api/{path}",
                              data=json.dumps(payload).encode() if payload is not None else None,
                              headers={"Content-Type": "application/json"})
                with local.open(req, timeout=20) as response:
                    return json.load(response)

            call("config")
            run = call("demo", {})
            row, = run["metrics"]["orders"]["rows"]
            if (row["expected"], row["reported"], float(row["difference"])) != (2, 3, 1):
                raise RuntimeError("三笔订单试跑结果不符合预期。")
            call("demo/clear", {"run_id": run["id"]})
            if call("history"):
                raise RuntimeError("示例清理失败。")
            print("PASS: local server, 3 orders, expected 2, reported 3, difference +1, history cleared.")
        finally:
            http.shutdown()
            thread.join()


if __name__ == "__main__":
    main()
