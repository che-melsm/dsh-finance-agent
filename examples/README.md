# 示例数据与输出

本目录全部内容由 `generate_mock_data.py` 生成，所有姓名、商户、账号和交易均为虚构。

## 文件

- `generate_mock_data.py`：生成 2025 年模拟账单，共 93 条微信记录和 70 条支付宝记录
- `mock_data/wechat_mock.xlsx`：模拟微信支付账单
- `mock_data/alipay_mock.csv`：模拟支付宝交易明细（GB18030 编码）
- `demo_output/analysis/`：分析脚本输出
  - `ledger.xlsx`：10 个工作表（总览、月度、分类、明细、内部流转、对账、数据质量、原始银行流水）
  - `summary.json`：报告摘要
  - `transactions.csv`：共 163 行；`include=True` 的 150 行（收入 27 + 支出 121 + 退款 2）计入统计，其余 13 行为 12 条内部流转 + 1 条不计收支；退款已包含在 150 行中
  - `build_notes.md`：口径与构建说明
- `demo_output/report/`：由 `render_report.py` 生成的 2025 年 HTML/Markdown 报告

## 复现

```bash
python examples/generate_mock_data.py --out-dir examples/mock_data
python skills/income-expense-analyst/scripts/finance_analyzer.py \
  --wechat examples/mock_data/wechat_mock.xlsx \
  --alipay examples/mock_data/alipay_mock.csv \
  --skip-bank --demo --out-dir examples/demo_output/analysis
python skills/income-expense-analyst/assets/render_report.py \
  --summary examples/demo_output/analysis/summary.json \
  --out-dir examples/demo_output/report --demo
```

`--demo` 把该批纯虚构数据标记为 `meta.is_mock=true`；重新生成的 HTML/Markdown 报告顶部会显示 **MOCK 示例数据** 横幅。由于演示只提供微信与支付宝、没有银行流水，`balance_check.status` 是 `not_applicable`、`ok` 是 `null`，报告只做平台账单核对，不声称银行对账或三源闭环通过。

## 示例覆盖

- 12 个月的餐饮、交通、日用品、通讯、视频会员、房租等支出
- 每月家庭亲属转账 2,000 元与劳务收入 4,500 元
- 2025 年 3 月微信数码配件消费 129 元，两天后同额退款
- 2025 年 5 月支付宝日常用品 89 元，随后同额退款
- 12 次支付宝信用还款成功（每次 500 元，内部流转），1 次还款失败（260 元，剔除）
- 6 月笔记本电脑 4,999 元、4 月酒店 860 元、医疗与体检等一次性项目
- `--skip-bank`：演示只用两个平台账单，不涉及银行 PDF
