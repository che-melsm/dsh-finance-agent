# 收支分析整理（DSH Agent 预设）

将微信支付、支付宝、银行流水整理成统一账本，并生成可复算的收支分析报告。

## 工作流程

1. 读取账单：微信 `.xlsx`、支付宝 `.csv`、银行 `.pdf` 或标准化银行 JSON。
2. 清洗与标准化：统一日期、金额、交易对方、支付方式、收支方向和状态。
3. 匹配与去重：配对退款、内部流转、银行与平台重复支付。
4. 分类与统计：按商品/商户语义与平台分类归类，输出月度、分类、商户、订阅与对账数据。
5. 生成交付物：`ledger.xlsx`、`summary.json`、`transactions.csv`、`build_notes.md`、HTML/Markdown 报告。

## 调用

在会话中选择「收支分析整理」并上传账单，或直接运行 `skills/income-expense-analyst/scripts/finance_analyzer.py`。

仓库中的 `examples/` 提供生成模拟账单的脚本、模拟输入和完整的示例输出，可直接查看报告效果。
