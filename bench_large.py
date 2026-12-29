"""离线对照 e079b8e 的源表索引，仅计时当前 audit.run_audit。"""
from contextlib import closing
from pathlib import Path
from functools import partial
import platform
import random
import sqlite3
from statistics import median
import sys
from tempfile import TemporaryDirectory
from time import perf_counter
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / ".deps"))

from openpyxl import Workbook
import audit


SEED = 202601
ORDERS, PRODUCTS = 50_000, 4_000
INDEXES = {"idx_products_product_id", "idx_items_order_id", "idx_items_product_id", "idx_orders_order_id"}


def generate(path):
    rng = random.Random(SEED)
    with closing(Workbook(write_only=True)) as book:
        products = book.create_sheet("02_商品表")
        products.append(["product_id", "品类"])
        for i in range(PRODUCTS):
            products.append([f"P{i}", f"品类{i % 10}"])
        orders = book.create_sheet("03_订单主表")
        orders.append(["order_id", "下单时间", "订单状态", "商品金额"])
        items = book.create_sheet("04_订单明细")
        items.append(["order_id", "product_id", "品类", "数量", "行金额"])
        paid = 0
        for i in range(ORDERS):
            product = rng.randrange(PRODUCTS)
            state = "已支付" if rng.randrange(10) else "已取消"
            paid += state == "已支付"
            orders.append([f"O{i}", "2026-01-10", state, 10])
            # 留一条未匹配的明细，避免映射缺失跳过关联检查却仍报告通过。
            items.append([f"O{i}", f"P{product}" if i else "unknown", f"品类{product % 10}", 1, 10])
        monthly = book.create_sheet("07_月报")
        monthly.append(["月份", "有效订单数"])
        monthly.append(["2026-01", paid])
        book.save(path)
    return paid


class WithoutIndexes(sqlite3.Connection):
    def execute(self, sql, *args):
        if sql.startswith("CREATE INDEX ") and sql.split()[2] in INDEXES:
            return
        return super().execute(sql, *args)


def main():
    print(platform.platform(), platform.machine(), platform.processor(),
          "Python", platform.python_version(), "SQLite", sqlite3.sqlite_version)
    with TemporaryDirectory(dir=ROOT) as folder:
        path = Path(folder) / "large.xlsx"
        paid = generate(path)
        print(f"seed={SEED}, XLSX={path.stat().st_size:,} bytes, data rows × columns:",
              f"products={PRODUCTS}×2, orders={ORDERS}×4, items={ORDERS}×5, monthly=1×2")
        book = audit.load_input(str(path))
        rules = {"orders": audit.proposals(book)["orders"]}
        connect = sqlite3.connect
        samples = {"without": [], "with": []}
        for round_no in range(3):
            for label in (list(samples) if round_no % 2 == 0 else list(reversed(samples))):
                factory = WithoutIndexes if label == "without" else sqlite3.Connection
                with patch.object(sqlite3, "connect", partial(connect, factory=factory)):
                    if round_no == 0:
                        with closing(audit.make_db(book)) as db:
                            indexes = {name for name, in db.execute(
                                "SELECT name FROM sqlite_master WHERE type='index' AND sql IS NOT NULL")}
                            if indexes != (INDEXES if label == "with" else set()):
                                raise RuntimeError(f"Unexpected indexes: {indexes}")
                    start = perf_counter()
                    run = audit.run_audit(book, rules, "excel")
                    elapsed = perf_counter() - start
                rows = run["metrics"]["orders"]["rows"]
                risks = {r["title"]: r["count"] for r in run["risks"]}
                if (len(rows) != 1 or rows[0]["status"] != "通过"
                        or not (rows[0]["expected"] == rows[0]["reported"] == paid)
                        or risks != {"明细未找到标准品类": 1}):
                    raise RuntimeError((rows, risks))
                samples[label].append(elapsed)
                print(f"{round_no + 1} {label} indexes: {elapsed:.6f}s", flush=True)
        print("paid:", paid, "risks:", risks)
        for label, times in samples.items():
            print(f"{label} indexes median: {median(times):.6f}s")


if __name__ == "__main__":
    main()
