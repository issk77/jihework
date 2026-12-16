"""Self-contained regression suite. No local workbooks, API keys or network services."""
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
import os
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory
from threading import Thread
from unittest.mock import patch
from zipfile import ZipFile, ZIP_STORED

from openpyxl import Workbook

import audit
import server
import verify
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


def main():
    if not __debug__:
        raise RuntimeError("Run with assertions enabled")
    with TemporaryDirectory(dir=Path.cwd()) as d, server.DashboardServer(("127.0.0.1", 0), server.Dashboard) as http:
        folder = Path(d)
        path = fixture(folder)
        verify_cache(path)
        http.history_path = history = folder / "test.sqlite3"
        base = f"http://127.0.0.1:{http.server_port}"
        thread = Thread(target=http.serve_forever, daemon=True)
        thread.start()
        try:
            verify.verify_model_numbers(history)
            verify.verify_cloud(base, verify.verify_flexible_input(base, history), history)
            verify.verify_unmapped_workbook(base, history)
            verify.verify_cloud_workbook(base, str(path), history)
            verify.verify_deepseek(base, history)
            verify.verify_cloud_profiles(base, http, history)
        finally:
            http.shutdown()
            thread.join()
    print("Generated workbook, cache, SQL, HTTP, AI citations, retries and cloud tests passed.")


if __name__ == "__main__":
    main()
