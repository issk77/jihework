<!-- 说明合成样本、UCI 改编夹具与 Olist 公开样本的取数规则、指纹、预期偏差和运行方式。 -->
# 本地回归样本

## 合成订单

在仓库根目录运行 `python -B verify_sample.py`。脚本在临时目录生成两份工作簿，使用相同的 210 笔订单和计算规则。原始报表 9 组全部通过，埋错后只有以下 3 组对不上。差额为报表值减重算值。

| 分组 | 埋错方式 | 重算 | 报表 | 差额 |
| --- | --- | ---: | ---: | ---: |
| 2026 年 1 月有效订单数 | 计入取消单 | 54 | 60 | +6 单 |
| 2026 年 2 月 GMV | 在 2 月末多扣了 3 月 1 日的退款 | 1,831.00 | 1,818.50 | −12.50 元 |
| 图书销量 | 漏计 3 月的图书明细 | 156 | 96 | −60 件 |

要在工作台查看埋错报表，运行 `python -B samples/generate_sample.py` 生成 `samples/synthetic.xlsx`，选择月度 GMV、有效订单数和品类销量进行核对。

## Online Retail II 改编样本

将符合下方指纹的改编工作簿放在 `samples/OnlineRetailII.xlsx`，从仓库根目录运行 `python -B verify_uci.py`。工作簿不纳入 Git。缺少该文件时测试会明确跳过。原始数据集没有这三笔预置差异，无法直接用作该测试输入。

Chen, D. (2012). [Online Retail II](https://doi.org/10.24432/C5CG6D). UCI Machine Learning Repository. [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/)。

此衍生样本截取 2011 年 9 至 11 月，按发票聚合，以 C 前缀标记取消，国家作为品类，金额保留英镑。报表预置三处差异。详见工作簿的说明页。

SHA-256 为 `3bf09ae4ee7389dc4fc4be81c42d0e5d2214045c4633e703906575859a29f245`。

## Olist 公开样本

数据由 **Olist** 发布，来源为 Kaggle 的 [Brazilian E-Commerce Public Dataset by Olist](https://www.kaggle.com/datasets/olistbr/brazilian-ecommerce)，许可为 [CC BY-NC-SA 4.0（署名－非商业性使用－相同方式共享）](https://creativecommons.org/licenses/by-nc-sa/4.0/)。下述角色映射、汇总和三处人为偏差仅用于本地验证。仓库和便携包均不包含原始数据或改编数据。

将五份 CSV 解压到同一目录。在仓库根目录运行以下命令。省略目录时读取 `samples/olist/`，缺任一文件时打印 `SKIP` 和缺失文件名。文件齐全但内容异常或无法构造三处偏差时，验证会失败。

```powershell
$env:PYTHONPATH = (Resolve-Path .deps).Path
python -B verify_olist.py "D:\数据\olist"
```

| 文件 | 映射和取数规则 |
| --- | --- |
| `olist_orders_dataset.csv` | 订单主表。按下单时间归月，仅 `delivered` 为有效订单，按订单号去重。月度核对覆盖至少有一笔有效订单的月份。 |
| `olist_order_items_dataset.csv` | 订单明细。每行一件，按订单汇总 `price` 得到商品金额，单位 BRL，不含运费。 |
| `olist_order_payments_dataset.csv` | 按订单统计支付记录数，仅用于复现多对多联接造成的重复计价。 |
| `olist_customers_dataset.csv` | 通过 `customer_id` 关联订单，将 `customer_unique_id` 映射到 `user_id`。 |
| `olist_products_dataset.csv` | 商品表。通过 `product_id` 关联明细，按原始品类统计全期件数，空品类归入「未分类」。 |

脚本用标准库 `csv` 和 `Decimal` 独立汇总，再调用工作台重算。客单价为当月 GMV 除以有效订单数。复购率为当月有至少两笔不同有效订单的买家数除以当月购买人数。两项使用工作台现有模板，验证结束后清理临时文件，不改写 `metrics.json`。

本次完整样本的四项月度指标各 23 组，品类销量 74 组，共 166 组。原始对照全部一致。仅修改临时报表后，应精确检出下列三组，其余 163 组保持一致。

| 分组 | 人为引入的统计错误 | 报表减重算 |
| --- | --- | ---: |
| 2016-09 有效订单数 | 将该月取消单也计为有效订单 | +2 单 |
| 2018-06 GMV | 一笔订单的两行商品直接关联两条支付记录，商品金额累计两次 | +298.90 BRL |
| cama_mesa_banho 销量 | 销量最多的品类漏计一件 | −1 件 |

无公开样本时，`verify_sample.py` 仍用四笔合成订单检查同一流程，包括同一买家使用不同客户编号的情形。
