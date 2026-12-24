# 收支分析整理 Agent

[![CI](https://github.com/che-melsm/dsh-finance-agent/actions/workflows/ci.yml/badge.svg)](https://github.com/che-melsm/dsh-finance-agent/actions/workflows/ci.yml)

一个运行在 DeepSeek Harness (DSH) 上的 Agent 预设与技能包，用于把微信支付、支付宝和银行流水整理成可复算的个人收支账本与分析报告。

## 架构与数据流

```mermaid
flowchart LR
    wx["微信账单 XLSX"] --> parse["账单解析与标准化"]
    ali["支付宝账单 CSV"] --> parse
    bank["银行流水 PDF / JSON（可选）"] --> parse
    parse --> clean["清洗 · 去重 · 退款冲减 · 内部分类"]
    clean --> agg["确定性 Python 汇总与对账"]
    agg --> ledger["transactions.csv · ledger.xlsx · summary.json"]
    ledger --> render["render_report.py"]
    render --> report["HTML / Markdown 报告"]
    agent["DSH Agent / income-expense-analyst skill"] -.调用工具.-> agg
    agent -.调用工具.-> render
    demo["虚构样例 + unittest"] -.验证.-> clean
    demo -.验证.-> render
```

核心计算由可单独运行的 Python 脚本完成；Agent 负责编排调用，报告中的数字来自当前 `summary.json`。未提供银行流水时，对账状态为 `not_applicable`，不会显示为银行校验通过。

## 功能

- 读取微信支付账单 `.xlsx`、支付宝交易明细 `.csv`，以及银行流水 `.pdf` 或预处理后的 `--bank-json`
- 统一时间、金额、交易对方与支付方式，输出逐笔交易明细
- 识别内部流转：零钱提现、信用/花呗还款、ATM 取现与存现、银行侧与平台侧的重复卡支付
- 退款冲减对应支出；交易关闭、还款失败与内部流转不计入外部收支
- 按商户/商品语义和平台分类生成统一分类，保留原始分类字段
- 生成月度、分类、Top 商家、订阅类支出、大额支出、内部流转和对账摘要
- 输出 `ledger.xlsx`、`summary.json`、`transactions.csv`、`build_notes.md` 以及 HTML/Markdown 报告

## 目录

```text
finance-agent/
├── package.json
├── requirements.txt                 # Python 依赖：openpyxl、pypdf
├── cordis.patch.yml                 # DSH Agent preset: finance
├── locale/{en,zh}.json
├── docs/DETAIL.md
├── tests/                           # 合成数据端到端回归测试
├── examples/
│   ├── generate_mock_data.py        # 生成纯虚构账单
│   ├── mock_data/                   # 模拟微信 xlsx + 支付宝 csv
│   └── demo_output/                 # 示例账本、summary 与 HTML/MD 报告
└── skills/income-expense-analyst/
    ├── SKILL.md
    ├── references/
    │   ├── file-formats.md
    │   ├── methodology.md
    │   └── report-guide.md
    ├── scripts/finance_analyzer.py
    └── assets/
        ├── render_report.py
        └── report_template.html
```

## 示例

`examples/mock_data/` 是由 `examples/generate_mock_data.py` 生成的虚构数据（2025 年，微信支付 + 支付宝），不包含任何真实交易。它覆盖：

- 月度餐饮、交通、日用品、通讯、视频会员、房租、劳务收入和家庭转账
- 一次微信消费退款与一次支付宝退款
- 一次支付宝信用还款成功、一次还款失败
- 一次大额数码消费、医疗、旅行与服饰支出

用模拟数据生成示例：

```bash
python examples/generate_mock_data.py --out-dir examples/mock_data
python skills/income-expense-analyst/scripts/finance_analyzer.py \
  --wechat examples/mock_data/wechat_mock.xlsx \
  --alipay examples/mock_data/alipay_mock.csv \
  --skip-bank \
  --demo \
  --out-dir examples/demo_output/analysis
python skills/income-expense-analyst/assets/render_report.py \
  --summary examples/demo_output/analysis/summary.json \
  --out-dir examples/demo_output/report \
  --demo
```

示例分析结果保存在 `examples/demo_output/analysis/`，报告在 `examples/demo_output/report/收支分析报告_2025.html` 与同名 `.md`。

`--demo` 仅用于纯虚构样例：分析器会写入 `meta.is_mock=true`，报告渲染器据此（或显式 `--demo`）在 HTML/Markdown 顶部显示 **MOCK 示例数据** 横幅。真实账单不要加 `--demo`。示例未提供银行流水，因此 `reconciliation.balance_check.status` 为 `not_applicable`、`ok` 为 `null`，报告明确显示银行对账未执行。

- [查看示例 HTML 报告](examples/demo_output/report/收支分析报告_2025.html)
- [查看示例 Markdown 报告](examples/demo_output/report/收支分析报告_2025.md)
- [查看示例数据与覆盖内容](examples/README.md)

示例汇总：外部收入 ¥78,786.00、外部支出 ¥34,339.00、净结余 ¥44,447.00、储蓄率 56.41%；微信 93 条、支付宝 70 条记录，其中包含退款、失败还款、信用还款等特殊行。

## 安装为 DSH bundle

本地安装（在 DSH 中执行）：

```text
plugin_manager action=install_bundle target=<本仓库的绝对路径>
```

或在 DSH 的 Plugins 面板选择本目录安装。安装后在新建会话的 Agent 选择器中选择「收支分析整理」，按提示上传账单文件并说明统计需求。

要求：DSH `^0.2.3-alpha.3 || ^0.3.0-rc.3`；Python 3.12（兼容 3.10+），`openpyxl`、`pypdf`。报告渲染器仅使用标准库。安装 Python 依赖：

```bash
python -m pip install -r requirements.txt
```

## 测试

在仓库根目录运行完整的合成数据端到端测试（生成虚构账单 → 分析 → 渲染 HTML/Markdown，并检查演示标识、对账状态、便携路径）：

```bash
python -m unittest discover -s tests -p "test_*.py" -v
```

GitHub Actions 在每次 push / pull request 上用 Python 3.11 安装 `requirements.txt` 并运行同一条命令（[`.github/workflows/ci.yml`](.github/workflows/ci.yml)）。

## 命令行

### 直接运行分析

```bash
python skills/income-expense-analyst/scripts/finance_analyzer.py \
  --wechat <微信账单.xlsx> \
  --alipay <支付宝明细.csv> \
  --out-dir <输出目录>
```

有银行流水时增加：

```bash
  --bank <银行流水.pdf> --password <PDF密码>
# 或使用预解析的银行 JSON：
  --bank-json <bank.json>
```

没有银行流水时使用 `--skip-bank`。此时 `reconciliation.balance_check` 为 `status: "not_applicable"`、`ok: null`，详情说明未提供银行流水、银行对账未执行；报告不会把它显示为通过。`--password` 只用于本次 PDF 解密，不写入输出文件。

### 生成报告

```bash
python skills/income-expense-analyst/assets/render_report.py \
  --summary <输出目录>/summary.json \
  --out-dir <报告目录>
```

输出 `收支分析报告_<年份>.html` 与 `.md`。

## 版本说明与适用范围

- **通用分类规则**：公开版使用通用的商户/商品关键词与平台分类映射；移除了个人特例规则、真实姓名、卡号尾号、固定年份和固定账单金额。
- **银行流水解析**：`parse_boc_pdf` 的 PDF 坐标布局适配中国银行流水版式；其他银行或版式可先用 `--bank-json` 提供等价的标准化记录，或在 `parse_boc_pdf` 中增加对应的版式适配。
- **可选建议字段**：报告生成器会读取可选的 `budget_suggestions`、`action_items` 等字段；没有提供时，按当前摘要中的分类支出、储蓄率和实际数据自动机械测算（如按储蓄率分档调整预算系数），属于通用估算而非个性化建议。
- **合成数据**：`examples/` 中唯一的数据为虚构模拟数据；没有真实账单、账户或商户信息。

## 口径摘要

- 外部收入、外部支出：仅统计外部资金流入与流出；退款冲减支出。
- 内部流转：提现、信用/花呗还款、ATM 取现与存现、银行侧重复卡支付等不计入收入或支出。
- 可支配口径：在报告中同时给出扣除报销回款后的参考值。
- 所有金额以 `Decimal` 保留两位小数；`summary.json` 保留生成当时的参数与对账摘要。

## 许可

MIT
