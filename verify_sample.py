"""用同一批合成明细验证埋错前 9 组全通过、埋错后仅检出 3 处预置偏差，无需外部工作簿。"""
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import audit
import audit_summary
from samples.generate_sample import generate


GROUPS = {
    "orders": ("2026-01", "2026-02", "2026-03"),
    "gmv": ("2026-01", "2026-02", "2026-03"),
    "units": ("图书", "文具", "家居"),
}
# 重算值、报表值、差额。独立于生成器和稽核 SQL。
CASES = {
    ("orders", "2026-01"): (54, 60, "6"),
    ("gmv", "2026-02"): (1831, 1818.50, "-12.50"),
    ("units", "图书"): (156, 96, "-60"),
}


class SampleTest(unittest.TestCase):
    def check_report(self, path, inject):
        generate(path, inject=inject)
        book = audit.load_input(str(path))
        proposals = audit.proposals(book)
        rules = {key: proposals[key] for key in GROUPS}
        run = audit.run_audit(book, rules, "excel")
        changes = {}
        for key, buckets in GROUPS.items():
            result = run["metrics"][key]
            self.assertNotIn("blocked", result)
            self.assertCountEqual([r["bucket"] for r in result["rows"]], buckets)
            for row in result["rows"]:
                if row["status"] != "通过":
                    self.assertEqual(row["status"], "数值偏差")
                    changes[key, row["bucket"]] = (row["expected"], row["reported"], row["difference"])
        self.assertEqual(changes, CASES if inject else {})
        return run

    def test_injected_groups(self):
        with TemporaryDirectory(dir=Path(__file__).parent / "samples") as folder:
            clean = self.check_report(Path(folder) / "clean.xlsx", False)
            sample = self.check_report(Path(folder) / "synthetic.xlsx", True)
        self.assertEqual(clean["source_hash"], sample["source_hash"])
        self.assertEqual(clean["rules"], sample["rules"])
        locations = sample["diagnostics"]["locations"]
        self.assertCountEqual([(t["metric"], t["bucket"]) for t in locations if t["kind"] == "报表偏差"],
                              CASES.keys())
        before = audit.fingerprint(sample)
        card = audit_summary.conclusion(sample)
        self.assertEqual((card["groups"], card["passed"], card["deviations"], card["stopped"]), (9, 6, 3, 0))
        self.assertEqual({(h["key"], h["bucket"]): h["direction"] for h in card["highlights"]},
                         {pair: "报表偏高" if Decimal(values[2]) > 0 else "报表偏低" for pair, values in CASES.items()})
        causes = {h["key"]: h["cause"] for h in card["highlights"]}
        self.assertIn("计入「已取消」", causes["orders"])
        self.assertIn("从 54 单变为 60 单", causes["orders"])
        self.assertIn("退款", causes["gmv"])
        self.assertNotIn("已取消", causes["gmv"])
        self.assertIn("证据不足", causes["units"])
        analysis = card["analysis"]
        self.assertEqual(audit.fingerprint(sample), before)
        self.assertEqual(analysis["orders"]["2026-01"]["leaders"], ["订单状态"])
        self.assertNotIn("dimensions", analysis["units"]["图书"])
        for key, bucket in CASES:
            item = analysis[key][bucket]
            self.assertTrue(item["advice"].startswith("核对"))
            if key == "units":
                continue
            row = next(r for r in sample["metrics"][key]["rows"] if r["bucket"] == bucket)
            groups = row["distribution"]["dimensions"]
            self.assertCountEqual([d["name"] for d in item["dimensions"]], ["订单状态", "日期", "品类"])
            for d in item["dimensions"]:
                group = groups[d["name"]]
                self.assertEqual(d["delta"], group["largest"]["delta"])
                self.assertEqual(Decimal(d["total"]), sum(Decimal(str(v["delta"])) for v in group["values"]))
                self.assertEqual(Decimal(d["total"]), Decimal(row["difference"]))
        self.assertEqual(analysis["gmv"]["2026-02"]["factors"]["price"], "-12.50")

    def test_state_trial_scope(self):
        spec = audit.DEFINITIONS["orders"]
        title = "全部状态"
        removed = {"label": "待付款", "delta": -2, "count": 2, "candidate_count": 0}
        group = {"largest": {"label": "待付款", "delta": -2}, "values": [removed]}
        row = {"status": "数值偏差", "expected": 5, "reported": 3, "difference": "-2",
               "distribution": {"trial": title, "dimensions": {"订单状态": group}}}

        def cause():
            analysis = audit_summary.group_analysis("orders", spec, row, {})
            return audit_summary.trial_cause("orders", spec, row, title, analysis)

        self.assertIn("排除「待付款」", cause())
        row["distribution_error"] = "无法核对逐行贡献"
        self.assertNotIn("待付款", cause())
        del row["distribution_error"]
        group["values"].append({"label": "已完成", "delta": 1, "count": 0, "candidate_count": 1})
        row.update(reported=4, difference="-1")
        self.assertNotIn("待付款", cause())

    def test_compiled_query_snapshot(self):
        with TemporaryDirectory(dir=Path(__file__).parent / "samples") as folder:
            path = Path(folder) / "synthetic.xlsx"
            generate(path, inject=True)
            book = audit.load_input(str(path))
            rule = audit.proposals(book)["orders"]
            compiled = audit.compile_query("orders", rule, book["months"])
            equivalent = "SELECT bucket, value FROM (" + compiled + ")"
            run = audit.run_audit(book, {"orders": rule}, "excel", lambda *_: equivalent)
        queries = audit_summary.conclusion(run)["queries"]
        self.assertEqual([q["sql"] for q in queries], [compiled, equivalent])
        self.assertEqual(queries[-1]["fingerprint"], run["metric_snapshot"][0]["sql_hash"])

    def test_olist_mapping(self):
        # 自造四单，前两单的 customer_id 不同，但属于同一位买家。
        import verify_olist as olist
        with TemporaryDirectory(dir=Path(__file__).parent / "samples") as folder:
            files = {k: Path(folder) / f"olist_{k}_dataset.csv" for k in olist.FILES}
            olist.write(files["customers"], ["customer_id", "customer_unique_id"],
                        [(1, "甲"), (2, "甲"), (3, "乙"), (4, "乙")])
            olist.write(files["orders"], ["order_id", "customer_id", "order_purchase_timestamp", "order_status"],
                        [(i, i, "2026-01-01", "canceled" if i == 4 else "delivered") for i in range(1, 5)])
            olist.write(files["products"], ["product_id", "product_category_name"], [(1, "书"), (2, "")])
            olist.write(files["order_items"], ["order_id", "product_id", "price"],
                        [(1, 1, 10), (1, 2, 15), (2, 1, 20), (3, 1, 30), (4, 1, 50)])
            olist.write(files["order_payments"], ["order_id", "payment_sequential"], [(1, 1), (1, 2), (2, 1), (3, 1)])
            expected, errors = olist.verify(Path(folder))
        month = "2026-01"
        self.assertEqual(expected, {"orders": {month: 3}, "gmv": {month: 75}, "aov": {month: 25},
                                    "repurchase_rate": {month: Decimal("0.5")}, "units": {"书": 3, "未分类": 1}})
        self.assertEqual(errors, {("orders", month): 1, ("gmv", month): 25, ("units", "书"): -1})

    def test_price_volume(self):
        def split(start, end, counts):
            row, = audit.compare({"2026-01": start}, {"2026-01": end}, 2)
            orders = audit.compare({"2026-01": counts[0]}, {"2026-01": counts[1]}, 0)[0] if counts else None
            return audit_summary.price_volume(row, orders, 2)

        # 10 单 × 10 元变为 12 单 × 11 元，三个因素都不为零。
        factors = split(100, 132, (10, 12))
        parts = ("volume", "price", "interaction")
        self.assertEqual([Decimal(factors[k]) for k in parts], [20, 10, 2])
        rounded = split(100, 90.01, (3, 7))
        self.assertEqual(sum(Decimal(rounded[k]) for k in parts), Decimal("-9.99"))
        for counts in (None, (0, 1), (1, 0), (1, None)):
            self.assertIn("reason", split(100, 132, counts))


if __name__ == "__main__":
    unittest.main(verbosity=2)
