"""Offline regression for the attributed UCI Online Retail II derivative in samples/."""
from decimal import Decimal
from pathlib import Path
import unittest
from hashlib import file_digest
from unittest.mock import patch

import csv
from tempfile import TemporaryDirectory
from openpyxl import load_workbook
import contributions
import audit
import audit_summary
from workbook_reader import open_workbook

SAMPLE = Path(__file__).parent / "samples" / "OnlineRetailII.xlsx"
CASES = {
    ("gmv", "2011-10"): ("1154979.30", "1070704.67", "-84274.63"),
    ("orders", "2011-11"): ("3021", "3462", "441"),
    ("units", "France"): ("44699", "43735", "-964"),
}


class RetailTest(unittest.TestCase):
    @unittest.skipUnless(SAMPLE.is_file(), "跳过真实数据回归，缺少 samples/OnlineRetailII.xlsx。")
    def test_retail(self):
        with SAMPLE.open("rb") as stream:
            self.assertEqual(file_digest(stream, "sha256").hexdigest(),
                             "3bf09ae4ee7389dc4fc4be81c42d0e5d2214045c4633e703906575859a29f245")
        book = audit.load_input(str(SAMPLE))
        overview = book["quality"]
        self.assertEqual(overview["paid"], {"明细":192598, "负数量":381, "零或空单价":664, "POST":405})
        self.assertEqual(overview["statuses"], {"已支付":7290, "已取消":1136})
        self.assertEqual(len(overview["months"]), 3)
        self.assertEqual(overview["checks"]["孤儿明细"]["count"], 0)
        rules = {key: value for key, value in audit.proposals(book).items() if key in {"gmv", "orders", "units"}}
        run = audit.run_audit(book, rules, "excel")
        self.assertEqual(book["months"], ["2011-09", "2011-10", "2011-11"])
        self.assertEqual(audit.run_definitions(run)["gmv"]["unit"], "GBP")
        self.assertEqual(rules["units"]["category_source"], "items")
        self.assertTrue(all(r["states"] == ["已支付"] and r["time_field"] == "下单时间" for r in rules.values()))
        rows = [r for result in run["metrics"].values() for r in result.get("rows", [])]
        self.assertEqual((len(rows), sum(r["status"] == "通过" for r in rows)), (36, 33))
        card = audit_summary.conclusion(run)
        highlights = {h["key"]: h for h in card["highlights"]}
        self.assertEqual(len({h["advice"] for h in card["highlights"]}), 3)
        self.assertIn("362 条「已取消」订单记录", highlights["gmv"]["cause"])
        self.assertIn("净减 84,274.63 GBP", highlights["gmv"]["cause"])
        self.assertIn("从 3,021 单变为 3,462 单", highlights["orders"]["cause"])
        self.assertIn("63 行明细", highlights["units"]["cause"])
        self.assertIn("净减 964 件", highlights["units"]["cause"])
        self.assertIn("25 组", card["actions"][0])
        for key, bucket in CASES:
            result = run["metrics"][key]
            trial = next(t for t in result["trials"] if "全部状态" in t["title"])
            self.assertEqual(len(trial["regressions"]), {"gmv":2, "orders":2, "units":21}[key])
            self.assertEqual(Decimal(trial["residuals"][bucket]), 0)
            self.assertTrue(any("全部状态" in h["title"] and bucket in h.get("matched", [])
                                for h in result["hypotheses"]))
            self.assertTrue(any(t["state"] == "可复现" and bucket in t["matched"] for t in result["trials"]))
        # Retain the original negative control for the fixed candidates alone.
        with patch.object(audit, "state_candidates", return_value=[]):
            fixed = audit.run_audit(book, rules, "excel")
        changes = {}
        for key in rules:
            metric = run["metrics"][key]
            self.assertNotIn("blocked", metric)
            for row in metric["rows"]:
                if row["status"] == "通过":
                    continue
                self.assertEqual(row["status"], "数值偏差")
                self.assertIn("可能原因", row["reason"])
                original = fixed["metrics"][key]
                self.assertIn("未复现具体原因", next(r for r in original["rows"] if r["bucket"] == row["bucket"])["reason"])
                self.assertFalse(any(row["bucket"] in h.get("matched", []) + h.get("closer", [])
                                     for h in original["hypotheses"]))
                digits = audit.METRICS[key][4]
                changes[key, row["bucket"]] = tuple(
                    format(Decimal(str(row[field])), f".{digits}f")
                    for field in ("expected", "reported", "difference"))
        print("重算、报表、差额（全部状态候选逐组可复现）", changes)
        self.assertEqual(changes, CASES)
        for (key, bucket), (_, _, delta) in CASES.items():
            row = next(r for r in run["metrics"][key]["rows"] if r["bucket"] == bucket)
            dimensions = row["distribution"]["dimensions"]
            self.assertEqual(dimensions["订单状态"]["largest"], {"label": "已取消", "delta": float(delta)})
            self.assertIn("品类", dimensions)
            for group in dimensions.values():
                self.assertLessEqual(len(group["values"]), 21)
                self.assertAlmostEqual(sum(v["value"] for v in group["values"]), row["expected"], places=2)
                self.assertAlmostEqual(sum(v["candidate"] for v in group["values"]), row["reported"], places=2)
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            output = contributions.export(Path(folder), book, {**run, "id": 1}, "orders", "2011-11")
            self.assertEqual(output["reasons"], {"订单状态不符": 441})
            excel = load_workbook(output["path"], read_only=True)
            try:
                accepted = list(excel["纳入行"].values)[1:]
                excluded = list(excel["排除行"].values)[1:]
                self.assertEqual(len(accepted), 3021)
                self.assertEqual(sum(r[4] for r in accepted), 3021)
                self.assertEqual(sum(r[5] for r in excluded), 441)
                self.assertTrue(all(r[0] == SAMPLE.name and r[1] == "03_订单主表" and r[2] > 1 for r in accepted))
            finally:
                excel.close()
        paid = {row[0] for row in book["sources"]["orders"] if row[3] == "已支付"}
        negative = free = post = 0
        split = TemporaryDirectory(dir=Path.cwd())
        self.addCleanup(split.cleanup)
        parts = [Path(split.name) / f"明细{i}.tsv" for i in (1, 2)]
        with open_workbook(SAMPLE) as raw, parts[0].open("w", newline="", encoding="utf8") as a, parts[1].open("w", newline="", encoding="utf8") as b:
            writers = [csv.writer(stream, delimiter="\t") for stream in (a, b)]
            rows = raw[book["layout"]["04"]["sheet"]].iter_rows(values_only=True)
            headers = list(next(rows))
            order, product, qty, price = map(headers.index, ["order_id", "product_id", "数量", "单价"])
            for writer in writers:
                writer.writerow(headers)
            for n, row in enumerate(rows):
                writers[int(n >= 100000)].writerow(row)
                if str(row[order]) in paid:
                    negative += row[qty] < 0
                    free += row[price] in (None, 0)
                    post += row[product] == "POST"
        print("已支付明细中的负数量、零或空单价、POST", negative, free, post)
        self.assertEqual((negative, free, post), (381, 664, 405))
        for problem, count in (("负数量", negative), ("零或空单价", free)):
            self.assertEqual(sum(i["problem"] == problem and i["severity"] == "提示"
                                 for i in run["issues"]), count)
        self.assertEqual(run["isolation"]["count"], 0)
        # The full retail file must also fit the unchanged read-only SQL budget with exclusions.
        keys = ("gmv", "units")
        policy = audit.item_policy({k: ["运费", "调整", "费用"] for k in keys}, rules)
        filtered = audit.run_audit({**book, "item_policy": policy}, {k: rules[k] for k in keys}, "excel")
        codes = {code for code, stats in overview["codes"].items() if stats[0] != "商品"}
        excluded = [r for r in book["sources"]["items"] if r[0] in paid and r[1] in codes]
        self.assertGreaterEqual(len(excluded), post)
        for key, pos in (("gmv", 4), ("units", 3)):
            result = filtered["metrics"][key]
            self.assertNotIn("blocked", result)
            original = sum(r["expected"] for r in run["metrics"][key]["rows"])
            after = sum(r["expected"] for r in result["rows"])
            self.assertAlmostEqual(original - after, sum(r[pos] for r in excluded), places=2)
            self.assertTrue(any("全部状态" in t["title"] and "skipped" not in t for t in result["trials"]))
        mapping = {k: {**item, "sheet": SAMPLE.name + " / " + item["sheet"]} for k, item in book["layout"].items()}
        mapping["04"].update(sheet=parts[0].name, shards=[parts[1].name])
        del book
        combined = audit.load_input("\n".join(str(p) for p in (SAMPLE, *parts)), mapping)
        self.assertEqual(combined["row_numbers"]["04"][100000], (parts[1].name, 2))
        other = audit.run_audit(combined, rules, "excel")
        for key in rules:
            # Multi-file display labels include the workbook name. Verify the coordinates too.
            expected = [{**r, "cells": [SAMPLE.name + " / " + c for c in r["cells"]]}
                        for r in run["metrics"][key]["rows"]]
            self.assertEqual(other["metrics"][key]["rows"], expected)
        self.assertEqual(combined["quality"]["paid"], overview["paid"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
