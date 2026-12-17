# 本地回归样本

将符合下方指纹的改编工作簿放在 `samples/OnlineRetailII.xlsx`，从仓库根目录运行 `python -B verify_uci.py`。工作簿不纳入 Git。缺少该文件时测试会明确跳过。原始数据集没有这三笔预置差异，无法直接用作该测试输入。

Chen, D. (2012). [Online Retail II](https://doi.org/10.24432/C5CG6D). UCI Machine Learning Repository. [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/)。

此衍生样本截取 2011 年 9 至 11 月，按发票聚合，以 C 前缀标记取消，国家作为品类，金额保留英镑。报表预置三处差异。详见工作簿的说明页。

SHA-256 为 `3bf09ae4ee7389dc4fc4be81c42d0e5d2214045c4633e703906575859a29f245`。
