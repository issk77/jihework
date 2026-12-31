"""用标准库独立汇总 Olist 五份 CSV 的五项指标，对照工作台结果并验证三处人为偏差，全程离线。"""
import argparse
from collections import Counter, defaultdict
from contextlib import contextmanager
import csv
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import audit
import metric_drafts
import server


ROOT = Path(__file__).resolve().parent
FILES = ("orders", "order_items", "order_payments", "customers", "products")
BASE = {"time_field": "下单时间", "states": ["delivered"], "deduplicate": True}
RULES = {"orders": BASE, "gmv": dict(BASE, deduct_discount=False, include_shipping=False, refund_cutoff="none"),
         "units": dict(BASE, category_source="products"), "aov": {}, "repurchase_rate": {}}


def read(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        yield from csv.DictReader(stream, strict=True)


def write(path, headers, rows):
    with path.open("w", encoding="utf-8", newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(headers)
        writer.writerows(rows)


def prepare(files, folder):
    users = {r["customer_id"]: r["customer_unique_id"] for r in read(files["customers"])}
    products = {r["product_id"]: r["product_category_name"].strip() or "未分类" for r in read(files["products"])}
    payments = Counter(r["order_id"] for r in read(files["order_payments"]))
    orders, buyers = {}, defaultdict(Counter)
    canceled, counts = Counter(), Counter()
    for r in read(files["orders"]):
        oid, status = r["order_id"], r["order_status"]
        date, user = r["order_purchase_timestamp"], users[r["customer_id"]]
        if not oid or oid in orders or not user:
            raise ValueError("订单号为空、重复或缺少 customer_unique_id。")
        orders[oid] = date, status, user
        month = date[:7]
        if status == "delivered":
            counts[month] += 1
            buyers[month][user] += 1
        elif status == "canceled":
            canceled[month] += 1

    # 对照直接按商品明细归月。工作台从订单金额重算 GMV，关联商品表计算品类销量。
    totals, gmv = defaultdict(Decimal), defaultdict(Decimal)
    units, lines = Counter(), Counter()

    def items():
        for r in read(files["order_items"]):
            oid, pid, price = r["order_id"], r["product_id"], Decimal(r["price"])
            date, status, _ = orders[oid]
            totals[oid] += price
            if status == "delivered":
                gmv[date[:7]] += price
                units[products[pid]] += 1
                lines[oid] += 1
            yield oid, pid, 1, price

    write(folder / "04.csv", ["order_id", "product_id", "数量", "行金额"], items())
    write(folder / "02.csv", ["product_id", "品类"], products.items())
    write(folder / "03.csv", ["order_id", "下单时间", "订单状态", "user_id", "商品金额"],
          ((oid, *fields, totals[oid]) for oid, fields in orders.items()))
    months = sorted(counts)
    aov = {m: gmv[m] / counts[m] for m in months}
    repeat = {m: Decimal(sum(n >= 2 for n in buyers[m].values())) / len(buyers[m]) for m in months}
    write(folder / "07.csv", ["月份", "GMV", "有效订单数", "客单价", "复购率"],
          ((m, gmv[m], counts[m], aov[m], repeat[m]) for m in months))
    write(folder / "08.csv", ["品类", "销量"], units.items())

    # 按订单号直接联接两张明细表时，每行商品价都会被累加支付笔数次。
    joined = min((o for o in lines if lines[o] > 1 and payments[o] > 1 and totals[o] > 0), default=None)
    month = next((m for m in months if canceled[m]), None)
    if not joined or not month or not units:
        raise ValueError("缺少可埋错的取消单、多明细多支付订单或品类，请使用完整 Olist 数据。")
    category = min(units, key=lambda name: (-units[name], name))
    errors = {("orders", month): canceled[month],
              ("gmv", orders[joined][0][:7]): totals[joined] * (payments[joined] - 1),
              ("units", category): -1}
    return dict(orders=counts, gmv=gmv, units=units, aov=aov, repurchase_rate=repeat), errors


@contextmanager
def local_definitions(folder):
    """仅在验证进程使用配置与特殊指标草稿，不持久化审批或修改用户的 metrics.json。"""
    original = audit.REGISTRY.copy()
    metrics = {k: v for k, v in original["metrics"].items() if k in audit.BUILTINS}
    try:
        server.publish_metric({"metrics": metrics})
        aov = metric_drafts.configured_spec({**original["examples"]["aov"], "defaults": RULES["gmv"]})
        repeat = metric_drafts.draft({"special": "repurchase_rate", "source_rule": RULES["orders"]})
        for key, spec in (("aov", aov), ("repurchase_rate", metric_drafts.draft_fields(repeat))):
            metrics[key] = dict(metric_drafts.approved(spec), revision=1, updated="本地测试")
        server.publish_metric({"metrics": metrics})
        config = folder / "metrics.json"
        config.write_text(audit.encode({"metrics": metrics}), encoding="utf-8")
        with patch.object(audit, "REGISTRY_FILE", config):
            yield
    finally:
        server.publish_metric(original)


def check(book, expected, errors):
    run = audit.run_audit(book, {**RULES, "aov": RULES["gmv"]}, "excel")
    detected = {}
    for key, groups in expected.items():
        result = run["metrics"][key]
        rows = result.get("rows", [])
        if "blocked" in result or sorted(r["bucket"] for r in rows) != sorted(groups):
            raise AssertionError((key, result.get("blocked", "分组不一致")))
        quantum = Decimal(1).scaleb(-audit.DEFINITIONS[key]["precision"])
        for row in rows:
            bucket = row["bucket"]
            value = Decimal(groups[bucket]).quantize(quantum, rounding=ROUND_HALF_UP)
            if (row["status"] not in {"通过", "数值偏差"} or
                    Decimal(str(row["expected"])).quantize(quantum, rounding=ROUND_HALF_UP) != value):
                raise AssertionError((key, bucket, value, row["expected"], row["status"]))
            if row["status"] == "数值偏差":
                detected[key, bucket] = Decimal(row["difference"])
    if detected != errors:
        raise AssertionError((detected, errors))
    if errors:
        for (key, bucket), delta in detected.items():
            spec = audit.DEFINITIONS[key]
            unit = "BRL" if key == "gmv" else spec["unit"]
            print(f"检出 {bucket} · {spec['label']} {delta:+.{spec['precision']}f} {unit}")
    else:
        print("逐组一致 · " + "、".join(f"{audit.DEFINITIONS[k]['label']} {len(v)} 组" for k, v in expected.items()))


def verify(directory):
    files = {k: directory / f"olist_{k}_dataset.csv" for k in FILES}
    missing = [p.name for p in files.values() if not p.is_file()]
    if missing:
        print(f"SKIP 跳过 Olist 回归，{directory} 缺少 " + "、".join(missing))
        return
    scratch = ROOT / ".tmp"
    scratch.mkdir(exist_ok=True)
    with TemporaryDirectory(dir=scratch) as tmp, local_definitions(Path(tmp)):
        folder = Path(tmp)
        expected, errors = prepare(files, folder)
        book = audit.load_input("\n".join(str(p) for p in sorted(folder.glob("*.csv"))))
        book = audit.select_period(book, sorted(expected["orders"]))
        book["gmv_unit"] = "BRL"
        check(book, expected, {})
        # 只改变报表侧，保留原始 CSV、已解析明细和对照值。
        for (key, bucket), delta in errors.items():
            spec = audit.DEFINITIONS[key]
            report = book["reports"][spec["report"]]
            row = next(r for _, r in report["rows"] if r[spec["grain"]] == bucket)
            row[spec["column"]] = float(expected[key][bucket] + delta)
        check(book, expected, errors)
        return expected, errors


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", nargs="?", type=Path, default=ROOT / "samples" / "olist")
    verify(parser.parse_args().directory)
