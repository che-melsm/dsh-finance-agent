#!/usr/bin/env python3
"""Generate small fictional statements for the demo dataset.

All names, counterparties and transactions are synthetic.
Usage: python examples/generate_mock_data.py --out-dir examples/mock_data
"""
from __future__ import annotations

import argparse
import csv
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook

YEAR = 2025


def money(value: float) -> float:
    return round(float(value), 2)


def wechat_rows() -> list[dict]:
    rows: list[dict] = []
    seq = 0

    def add(dt: datetime, direction: str, tx_type: str, party: str, item: str,
            amount: float, method: str, status: str = "支付成功") -> None:
        nonlocal seq
        seq += 1
        rows.append({
            "交易时间": dt.strftime("%Y-%m-%d %H:%M:%S"),
            "交易类型": tx_type,
            "交易对方": party,
            "商品": item,
            "收/支": direction,
            "金额(元)": money(amount),
            "支付方式": method,
            "当前状态": status,
            "交易单号": f"WX{YEAR}{seq:08d}",
            "商户单号": f"WXM{YEAR}{seq:06d}",
            "备注": "",
        })

    for month in range(1, 13):
        base = datetime(YEAR, month, 1)
        add(base + timedelta(days=1, hours=8), "支出", "商户消费", "示例食堂", "午餐", 28.00, "零钱")
        add(base + timedelta(days=5, hours=9), "支出", "商户消费", "示例咖啡店", "拿铁", 18.00, "零钱")
        add(base + timedelta(days=8, hours=8), "支出", "商户消费", "示例地铁", "地铁出行", 4.00, "零钱")
        add(base + timedelta(days=12, hours=19), "支出", "商户消费", "示例超市", "日用品与食品", 86.50, "零钱")
        add(base + timedelta(days=17, hours=20), "支出", "商户消费", "示例视频会员", "月度会员", 25.00, "零钱")
        add(base + timedelta(days=22, hours=12), "收入", "转账", "示例家人", "亲属转账", 2000.00, "零钱", "已收款")
        add(base + timedelta(days=24, hours=18), "支出", "商户消费", "示例餐厅", "晚餐", 76.00 + (month % 3) * 8.0, "零钱")
    # A few one-off events.
    add(datetime(YEAR, 3, 11, 15), "支出", "商户消费", "示例电商", "数码配件", 129.00, "零钱")
    add(datetime(YEAR, 3, 13, 10), "收入", "商户消费退款", "示例电商", "商品退款", 129.00, "零钱", "已退款")
    add(datetime(YEAR, 6, 18, 16), "支出", "商户消费", "示例数码城", "笔记本电脑", 4999.00, "零钱")
    add(datetime(YEAR, 7, 1, 9), "支出", "商户消费", "示例口腔诊所", "洁牙", 260.00, "零钱")
    add(datetime(YEAR, 8, 16, 14), "收入", "转账", "示例朋友", "朋友转账", 100.00, "零钱", "已收款")
    add(datetime(YEAR, 9, 10, 10), "收入", "红包", "示例家人", "收红包", 66.00, "零钱", "已收款")
    add(datetime(YEAR, 10, 4, 12), "支出", "商户消费", "示例餐厅", "聚餐", 188.00, "零钱")
    add(datetime(YEAR, 11, 11, 20), "支出", "商户消费", "示例服饰店", "冬季外套", 399.00, "零钱")
    add(datetime(YEAR, 12, 20, 21), "支出", "商户消费", "示例蛋糕店", "生日蛋糕", 168.00, "零钱")
    return rows


def alipay_rows() -> list[dict]:
    rows: list[dict] = []
    seq = 0

    def add(dt: datetime, category: str, party: str, item: str, direction: str,
            amount: float, method: str, status: str = "交易成功", account: str = "user@example.test") -> None:
        nonlocal seq
        seq += 1
        rows.append({
            "交易时间": dt.strftime("%Y-%m-%d %H:%M:%S"),
            "交易分类": category,
            "交易对方": party,
            "对方账号": account,
            "商品说明": item,
            "收/支": direction,
            "金额": f"{money(amount):.2f}",
            "收/付款方式": method,
            "交易状态": status,
            "交易订单号": f"AL{YEAR}{seq:08d}",
            "商家订单号": f"ALM{YEAR}{seq:06d}",
            "备注": "",
        })

    for month in range(1, 13):
        base = datetime(YEAR, month, 1)
        add(base + timedelta(days=0, hours=9), "住房物业", "示例公寓", "房租", "支出", 1800.00, "余额宝")
        add(base + timedelta(days=3, hours=10), "充值缴费", "示例通信运营商", "话费充值", "支出", 59.00, "余额宝")
        add(base + timedelta(days=10, hours=11), "日用百货", "示例百货", "日用品", "支出", 88.00, "余额宝")
        add(base + timedelta(days=26, hours=9), "收入", "示例科技公司", "劳务费", "收入", 4500.00, "余额宝")
        add(base + timedelta(days=27, hours=9), "信用借还", "示例信用服务", "信用还款", "不计收支", 500.00, "余额宝", "还款成功", "credit@example.test")
    # Occasional items.
    add(datetime(YEAR, 1, 15, 10), "医疗健康", "示例医院", "门诊挂号", "支出", 120.00, "余额宝")
    add(datetime(YEAR, 2, 20, 15), "教育培训", "示例书店", "教材两本", "支出", 78.00, "余额宝")
    add(datetime(YEAR, 4, 20, 13), "酒店旅游", "示例酒店", "住宿两晚", "支出", 860.00, "余额宝")
    add(datetime(YEAR, 5, 9, 16), "日用百货", "示例电商", "日常用品", "支出", 89.00, "余额宝")
    add(datetime(YEAR, 5, 11, 10), "退款", "示例电商", "退款-日常用品", "不计收支", 89.00, "余额宝", "退款成功", "merchant@example.test")
    add(datetime(YEAR, 9, 1, 9), "教育培训", "示例书店", "教材两本", "支出", 78.00, "余额宝")
    add(datetime(YEAR, 10, 12, 14), "医疗健康", "示例医院", "体检", "支出", 480.00, "余额宝")
    add(datetime(YEAR, 11, 22, 18), "服饰装扮", "示例服饰店", "外套", "支出", 399.00, "余额宝")
    add(datetime(YEAR, 12, 20, 11), "其他", "示例公司", "年度报销", "收入", 620.00, "余额宝")
    add(datetime(YEAR, 12, 28, 20), "信用借还", "示例信用服务", "信用还款", "不计收支", 260.00, "余额宝", "还款失败", "credit@example.test")
    return rows


def write_wechat(path: Path, rows: list[dict]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "微信支付账单明细"
    ws["A1"] = "【示例数据】模拟微信支付账单 — 仅用于演示"
    ws["A3"] = "交易时间"
    headers = ["交易时间", "交易类型", "交易对方", "商品", "收/支", "金额(元)", "支付方式", "当前状态", "交易单号", "商户单号", "备注"]
    for col, h in enumerate(headers, 1):
        ws.cell(3, col, h)
    for r, row in enumerate(rows, 4):
        for c, h in enumerate(headers, 1):
            ws.cell(r, c, row[h])
    wb.save(path)


def write_alipay(path: Path, rows: list[dict]) -> None:
    headers = ["交易时间", "交易分类", "交易对方", "对方账号", "商品说明", "收/支", "金额", "收/付款方式", "交易状态", "交易订单号", "商家订单号", "备注"]
    tmp = path.with_suffix(".utf8.tmp")
    with tmp.open("w", encoding="utf-8", newline="") as f:
        f.write("【示例数据】模拟支付宝交易明细 — 仅用于演示\n")
        w = csv.DictWriter(f, fieldnames=headers)
        w.writeheader()
        w.writerows(rows)
    # Alipay exports are commonly GB18030/GBK-encoded.
    path.write_bytes(tmp.read_text(encoding="utf-8").encode("gb18030"))
    tmp.unlink()


def main() -> int:
    p = argparse.ArgumentParser()
    p.add_argument("--out-dir", type=Path, default=Path(__file__).resolve().parent / "mock_data")
    args = p.parse_args()
    args.out_dir.mkdir(parents=True, exist_ok=True)
    write_wechat(args.out_dir / "wechat_mock.xlsx", wechat_rows())
    write_alipay(args.out_dir / "alipay_mock.csv", alipay_rows())
    print("wrote", args.out_dir / "wechat_mock.xlsx")
    print("wrote", args.out_dir / "alipay_mock.csv")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
