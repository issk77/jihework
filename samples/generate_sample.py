"""生成三个月合成订单与埋错报表 `samples/synthetic.xlsx`，不读取外部数据。"""
from collections import Counter
from contextlib import closing
from pathlib import Path

from openpyxl import Workbook


def generate(path, *, inject=True):
    with closing(Workbook()) as book:
        rules = book.active
        rules.title = "01_指标口径"
        rules.append(["指标名称", "计算规则"])
        rules.append(["月份归属", "按下单时间归月。"])
        rules.append(["有效订单数", "状态仅限「已支付」，按订单号去重。"])
        rules.append(["GMV", "已支付订单的商品金额不扣优惠，不含运费，扣除截至月末的退款金额。"])
        rules.append(["品类", "以订单明细表的品类为准。"])
        rules.append(["销量", "按品类汇总有效订单的明细数量。"])

        orders = book.create_sheet("03_订单主表")
        orders.append(["order_id", "下单时间", "订单状态", "商品金额"])
        items = book.create_sheet("04_订单明细")
        items.append(["order_id", "品类", "数量", "行金额"])
        refunds = book.create_sheet("05_退款")
        refunds.append(["refund_id", "order_id", "退款时间", "退款金额"])
        monthly = book.create_sheet("07_月报")
        monthly.append(["月份", "GMV(元)", "有效订单数"])
        sales = book.create_sheet("08_品类销量")
        sales.append(["品类", "销量(件)"])

        units = Counter()
        for month, count in enumerate((60, 70, 80), 1):
            period = f"2026-{month:02}"
            paid = gmv = 0
            for i in range(1, count + 1):
                order = f"M{month}-{i:03}"
                day = 1 + (i - 1) % 28
                state = "已取消" if i % 10 == 0 else "已支付"
                category = ("图书", "文具", "家居")[(i - 1) % 3]
                qty = 1 + (i - 1) % 4
                amount = qty * (10 + month)
                orders.append([order, f"{period}-{day:02}", state, amount])
                items.append([order, category, qty, amount])
                if state == "已支付":
                    paid += 1
                    gmv += amount
                    if not (inject and month == 3 and category == "图书"):
                        units[category] += qty

            if month == 2:
                month_end, next_day = 5, 12.50
                refunds.append(["R1", "M2-001", "2026-02-28", month_end])
                refunds.append(["R2", "M2-002", "2026-03-01", next_day])
                gmv -= month_end
                if inject:
                    gmv -= next_day  # 把次月退款提前扣到 2 月
            monthly.append([period, gmv, count if inject and month == 1 else paid])
        for category, total in units.items():
            sales.append([category, total])
        book.save(path)


if __name__ == "__main__":
    generate(Path(__file__).with_name("synthetic.xlsx"))
