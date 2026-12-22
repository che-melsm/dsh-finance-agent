---
name: income-expense-analyst
description: 将微信支付、支付宝、银行流水（含加密 PDF）整理成可复核的收支账本，完成内部流转与退款识别、跨源去重、语义分类、对账，并输出 Excel、summary.json、HTML/Markdown 报告。适用于个人年度或月度收支分析、账单整理、预算复盘。
whenToUse: 用户提供微信、支付宝或银行账单（xlsx、csv、pdf），并要求收支分析、记账整理、分类统计、预算复盘、对账或生成财务报告时使用。
user-invocable: true
---

# 收支分析整理技能

把平台账单和银行流水整理成可复算的统一账本与收支报告。处理的核心包括：内部资金流转、退款与失败交易、银行与平台的重复记账、平台分类修正，以及报销/代收/AA 等非稳定收入。

## 1. 输入

- **微信支付**：`.xlsx`，表头包含 `交易时间 / 交易类型 / 交易对方 / 商品 / 收/支 / 金额(元) / 支付方式 / 当前状态 / 交易单号`
- **支付宝**：`.csv`（常见 GB18030/GBK 编码），表头包含 `交易时间 / 交易分类 / 交易对方 / 商品说明 / 收/支 / 金额 / 收/付款方式 / 交易状态 / 交易订单号`
- **银行流水**：`.pdf`（当前解析器适配中国银行版式）或 `--bank-json`；PDF 如加密，通过 `--password` 传入本次密码，不写入输出。

先确认文件格式、记录数、时间范围与缺失来源。`--skip-bank` 可在没有银行流水时只处理微信与支付宝。

## 2. 运行

```bash
python skills/income-expense-analyst/scripts/finance_analyzer.py \
  --wechat <微信账单.xlsx> \
  --alipay <支付宝明细.csv> \
  --out-dir <输出目录>
```

有银行流水时增加 `--bank <银行流水.pdf> --password <密码>`，或 `--bank-json <bank.json>`；没有时加 `--skip-bank`。仅在处理仓库中纯虚构的演示数据时加 `--demo`，它会把 `meta.is_mock=true` 写入 `summary.json` 并在报告中显示 MOCK 横幅；真实账单不要使用。

输出（位于 `--out-dir`）：

- `ledger.xlsx`：总览、月度汇总、分类汇总、全部交易、收入/支出明细、内部流转、对账、数据质量、原始银行流水
- `summary.json`：报告渲染的数据源
- `transactions.csv`：逐笔清洗明细，保留 `raw_category`、`category`、`flow`、`include`、`match_group`、`note`
- `build_notes.md`：来源、口径、对账摘要与数据质量

## 3. 生成报告

```bash
python skills/income-expense-analyst/assets/render_report.py \
  --summary <输出目录>/summary.json \
  --out-dir <报告输出目录>
```

输出 `收支分析报告_<年份>.html` 与 `.md`。报告的数字均来自 `summary.json`。摘要带 `meta.is_mock=true` 时会自动显示 MOCK 示例横幅；也可为未标记的合成演示摘要显式传入 `--demo`，但不要用于真实账单。

## 4. 校验

1. 各来源原始记录数、计入行数与非计入行数的差异能被退款、关闭交易、失败还款或内部流转解释。
2. `外部收入 − 外部支出 = 净结余`；月度与分类汇总与外部分类金额一致（容差 0.01 元）。
3. 提供银行流水时检查借贷合计与余额连续性；不连续的行只记录，不修改原始数据。未提供银行流水时 `reconciliation.balance_check.status` 为 `not_applicable`、`ok` 为 `null`，表示银行对账未执行，不能视为校验通过。
4. 内部流转不重复计入收入与支出：零钱提现、信用/花呗还款、ATM 取现/存现、银行与平台的重复卡支付。
5. 退款冲减原支出，不记为收入；交易关闭、还款失败不计入外部收支。
6. 报告中的金额、类别与 `summary.json` 一致，可直接打开 `ledger.xlsx` 与 HTML 报告复核。

## 5. 分类与口径

- **收入**：家庭支持、科研劳务/补助、报销回款、红包/礼金、同学/朋友转账/AA、其他收入/利息
- **支出**：餐饮、零食饮品、交通出行、日用百货、服饰美妆、数码电器、通讯网络、文化娱乐/订阅、学习/教育、医疗健康、住房/水电/洗衣、校园缴费、酒店旅游、人情往来、公益捐赠、金融服务、其他支出、待分类
- 按交易对方、商品说明和平台分类关键词进行语义分类；不直接照搬平台分类，原始分类保存在 `raw_category`。
- 报销、代收、AA 或朋友转账在报告中单列，并给出可支配参考口径。
- 无法确定的交易进入「待分类/其他支出」，在 `quality` 与 `build_notes.md` 中说明。

详细规则见 `references/methodology.md`，文件字段见 `references/file-formats.md`，报告结构见 `references/report-guide.md`。

## 6. 隐私与交付

- 原始账单只读；不修改、不删除。密码仅在当次命令中传入，不写入报告或日志。
- 报告仅展示必要的交易信息；示例和公开仓库只使用虚构数据。
- 交付 `ledger.xlsx`、`summary.json`、HTML/Markdown 报告（以及可选的 `build_notes.md`），给出文件路径与要点。若只要求部分交付物，按需裁剪。
