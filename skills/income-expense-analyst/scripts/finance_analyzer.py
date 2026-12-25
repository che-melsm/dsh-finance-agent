#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""收支分析整理 —— 多源账单清洗、去重、分类、对账与账本生成。

输入：微信支付账单 xlsx、支付宝交易明细 csv、银行流水 pdf（可选，支持加密）。
输出：ledger.xlsx、summary.json、transactions.csv、build_notes.md。

只依赖 Python 3.12 标准库 + openpyxl + pypdf。
"""
from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pypdf import PdfReader

Q = Decimal("0.01")
ZERO = Decimal("0")
TOL = Decimal("0.01")

INCOME_CATS = ["家庭支持", "科研劳务/补助", "报销回款", "红包/礼金", "同学/朋友转账/AA", "其他收入/利息"]
EXPENSE_CATS = [
    "餐饮", "零食饮品", "交通出行", "日用百货", "服饰美妆", "数码电器",
    "通讯网络", "文化娱乐/订阅", "学习/教育", "医疗健康", "住房/水电/洗衣", "校园缴费",
    "酒店旅游", "人情往来", "公益捐赠", "金融服务", "其他支出", "待分类",
]


def q2(x) -> Decimal:
    if x is None or x == "":
        return ZERO
    if not isinstance(x, Decimal):
        x = Decimal(str(x).replace(",", "").replace("¥", "").replace("￥", "").strip())
    return x.quantize(Q, rounding=ROUND_HALF_UP)


def f(x) -> float:
    return float(q2(x))


def to_dt(v) -> datetime:
    if isinstance(v, datetime):
        return v.replace(microsecond=0)
    s = str(v).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(s[:19], fmt)
        except ValueError:
            continue
    raise ValueError(f"无法识别时间：{v!r}")


def dt_s(v) -> str:
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    return str(v)


def clean(s) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip()


def has(text: str, *keys: str) -> bool:
    return any(k in text for k in keys)


def make_row(source, dt, flow, amount, category, subcategory, party="", desc="", method="",
             raw_category="", status="", include=None, match_group="", note="", campus=False,
             merchant=None, month=None, is_refund=False):
    amount = q2(abs(amount))
    if flow == "收入":
        signed = amount
    elif flow == "支出":
        signed = -amount
    elif flow == "退款":
        signed = amount
    else:
        signed = ZERO
    if include is None:
        include = flow in ("收入", "支出", "退款")
    ds = dt_s(dt)
    if month is None:
        month = ds[:7]
    return {
        "source": source, "time": ds, "date": ds[:10], "month": month, "flow": flow,
        "amount": amount, "signed": signed, "category": category, "subcategory": subcategory,
        "counterparty": party, "description": desc, "payment_method": method,
        "raw_category": raw_category, "status": status, "include": bool(include),
        "is_internal": flow == "内部", "is_refund": bool(is_refund or flow == "退款"),
        "is_duplicate": flow == "不计" and "重复" in (note or ""),
        "match_group": match_group, "note": note, "campus": bool(campus),
        "merchant": clean(merchant if merchant is not None else party) or "未知对方",
    }


# ---------------------------------------------------------------------------
# 分类
# ---------------------------------------------------------------------------

def classify_income(source: str, party: str, desc: str, bank_name: str = "", memo: str = "", amount=ZERO):
    """Generic income classifier based on transaction keywords."""
    t = f"{party} {desc} {memo}"
    if source == "银行":
        if bank_name in ("结息", "利息") or has(t, "利息", "结息"):
            return "其他收入/利息", "利息"
        if has(t, "工资", "劳务", "技术服务", "咨询费", "专家费", "奖金", "补贴", "助学金"):
            return "科研劳务/补助", "劳务/补贴"
        if has(t, "报销", "财政支付", "补助"):
            return "报销回款", "报销/补助回款"
        if bank_name == "跨行转账" or has(t, "亲属", "家人", "母亲", "父亲", "妈妈", "爸爸"):
            return "家庭支持", "亲属转账"
        return "其他收入/利息", "其他"
    if has(t, "亲属", "家人", "母亲", "父亲", "妈妈", "爸爸", "外公", "外婆"):
        return "家庭支持", "亲属转账/红包"
    if "红包" in t:
        return "红包/礼金", "红包"
    if has(t, "二维码收款", "扫码收款"):
        return "同学/朋友转账/AA", "二维码收款/代收"
    if has(t, "转账", "收款"):
        return "同学/朋友转账/AA", "朋友转账"
    if has(t, "工资", "劳务", "兼职", "技术服务", "奖金", "补贴", "助学金"):
        return "科研劳务/补助", "劳务/补贴"
    if "报销" in t:
        return "报销回款", "报销回款"
    return "其他收入/利息", "其他"



def classify_refund(source: str, party: str, desc: str, raw_cat: str = "", memo: str = ""):
    """Generic refund classifier. Refunds reduce the expense category of the original purchase."""
    t = f"{party} {desc} {memo}"
    if has(t, "铁路", "12306", "火车", "机票", "航空", "打车", "出行", "交通", "顺风车"):
        return "交通出行", "退票/退款", False
    if has(t, "医院", "医疗", "药房", "药品", "诊所"):
        return "医疗健康", "医疗退款", False
    if has(t, "酒店", "宾馆", "民宿", "旅游", "旅行", "景区", "门票"):
        return "酒店旅游", "旅行退款", False
    if raw_cat == "餐饮美食" or has(t, "餐厅", "餐饮", "饭店", "火锅", "烧烤", "小吃", "外卖", "咖啡", "奶茶", "美团", "饿了么"):
        return "餐饮", "餐饮退款", False
    if has(t, "京东", "淘宝", "天猫", "拼多多", "超市", "便利", "日用", "百货"):
        return "日用百货", "购物退款", False
    if has(t, "服饰", "服装", "鞋", "美妆", "护肤"):
        return "服饰美妆", "服饰退款", False
    if has(t, "数码", "手机", "电脑", "键盘", "耳机", "电器", "家电"):
        return "数码电器", "数码退款", False
    if has(t, "会员", "视频", "音乐", "游戏", "影票"):
        return "文化娱乐/订阅", "会员退款", False
    if has(t, "红包", "转账"):
        return "人情往来", "红包/转账退款", False
    return "其他支出", "退款", False



def classify_expense(source: str, party: str, desc: str, raw_cat: str = "", bank_name: str = "", memo: str = "", amount=ZERO):
    """Return (category, subcategory, is_campus) using generic keyword rules."""
    t = f"{party} {desc} {memo}"
    if has(t, "公益", "捐赠", "慈善", "爱心"):
        return "公益捐赠", "公益捐赠", False
    if has(t, "医院", "医疗", "药房", "药品", "诊所", "挂号", "体检", "口腔"):
        return "医疗健康", "医院/药品/诊疗", False
    if has(t, "食堂", "校内餐饮"):
        return "餐饮", "食堂/校内餐饮", True
    if has(t, "学费", "住宿费", "平台缴费", "校园缴费"):
        return "校园缴费", "教育缴费", False
    if has(t, "网费", "宽带", "话费", "流量", "中国移动", "中国联通", "中国电信", "中国广电"):
        return "通讯网络", "话费/网络", False
    if has(t, "水费", "电费", "燃气", "物业", "房租", "热水", "干洗", "洗衣", "洗浴"):
        return "住房/水电/洗衣", "水电/物业/洗衣", False
    if has(t, "铁路", "12306", "火车", "高铁", "机票", "航空", "打车", "滴滴", "高德", "出行", "公交", "地铁", "城市通", "乘车", "单车", "骑行", "加油", "停车", "顺风车"):
        return "交通出行", "交通出行", False
    if has(t, "酒店", "宾馆", "民宿", "旅游", "旅行", "景区", "门票", "携程", "去哪儿", "飞猪", "途牛"):
        return "酒店旅游", "酒店/旅行/景区", False
    if has(t, "美团", "饿了么") and not has(t, "充电宝", "单车", "骑行", "打车", "出行"):
        return "餐饮", "外卖/团购", False
    if has(t, "餐厅", "餐饮", "饭店", "饭庄", "火锅", "烧烤", "小吃", "外卖", "咖啡", "奶茶", "茶饮", "肯德基", "麦当劳", "星巴克", "瑞幸", "蜜雪", "面馆", "米粉", "饺子", "快餐", "面包", "蛋糕"):
        return "餐饮", "正餐/外卖/小吃", False
    if has(t, "零食", "水果", "饮料", "冰淇淋", "糖果", "糕点", "自动售货"):
        return "零食饮品", "零食/饮品", False
    if has(t, "会员", "订阅", "视频", "音乐", "游戏", "电竞", "电影", "影票", "爱奇艺", "腾讯视频", "优酷", "哔哩哔哩", "网易云", "QQ音乐", "Steam", "Netflix", "Spotify", "网盘", "云空间", "Cursor", "OpenAI", "ChatGPT", "Anthropic", "DeepSeek", "WPS", "Office", "Notion", "GitHub", "API", "问卷星", "软件", "云服务"):
        return "文化娱乐/订阅", "会员/订阅/软件服务", False
    if has(t, "书店", "图书", "打印", "复印", "考试", "报名", "培训", "课程", "讲座", "在线学习", "知网", "学习"):
        return "学习/教育", "图书/课程/考试", False
    if has(t, "服饰", "服装", "鞋", "美妆", "护肤", "化妆", "理发", "美发", "美容", "美甲", "头疗", "养发"):
        return "服饰美妆", "服饰/美护", False
    if has(t, "数码", "手机", "电脑", "键盘", "耳机", "电器", "家电", "摄影", "相机"):
        return "数码电器", "数码/家电", False
    if has(t, "超市", "便利店", "百货", "日用", "家居", "淘宝", "天猫", "京东", "拼多多", "网购", "电商"):
        return "日用百货", "超市/电商", False
    if has(t, "红包", "转账", "礼品", "礼金", "鲜花"):
        return "人情往来", "红包/转账/礼品", False
    if has(t, "手续费", "服务费", "年费", "利息"):
        return "金融服务", "手续费/服务费", False
    raw_map = {
        "餐饮美食": ("餐饮", "正餐/外卖/小吃"),
        "交通出行": ("交通出行", "交通出行"),
        "日用百货": ("日用百货", "超市/电商"),
        "服饰装扮": ("服饰美妆", "服饰/美妆"),
        "文化休闲": ("文化娱乐/订阅", "会员/娱乐"),
        "医疗健康": ("医疗健康", "医院/药品/诊疗"),
        "酒店旅游": ("酒店旅游", "酒店/景区"),
        "家居家装": ("日用百货", "家居用品"),
        "宠物": ("其他支出", "宠物"),
        "数码电器": ("数码电器", "数码/家电"),
        "运动户外": ("服饰美妆", "运动户外"),
        "爱车养车": ("交通出行", "车辆/养护"),
        "住房物业": ("住房/水电/洗衣", "水电/物业"),
        "充值缴费": ("通讯网络", "话费/流量"),
        "公共服务": ("其他支出", "公共服务"),
    }
    if raw_cat in raw_map:
        cat, sub = raw_map[raw_cat]
        return cat, sub, False
    if source == "微信" and ("扫码" in raw_cat or "二维码" in raw_cat):
        if amount >= Decimal("100"):
            return "人情往来", "扫码转账（用途待确认）", False
        return "餐饮", "扫码小吃/摊贩", False
    if bank_name == "代收扣款":
        return "校园缴费", "校园代收", True
    return "其他支出", "其他", False



# ---------------------------------------------------------------------------
# 微信
# ---------------------------------------------------------------------------

def parse_wechat(path: Path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = None
    header = None
    header_row = 0
    for sh in wb.worksheets:
        for ri, row in enumerate(sh.iter_rows(values_only=True), 1):
            vals = [str(v or "").strip() for v in row]
            if "交易时间" in vals and "收/支" in vals:
                ws, header, header_row = sh, vals, ri
                break
        if ws:
            break
    if ws is None or header is None:
        raise ValueError("微信账单未找到表头（需要 交易时间/收/支）")
    col = {name: i for i, name in enumerate(header) if name}
    raw = []
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        vals = list(row)
        def g(k):
            i = col.get(k)
            return vals[i] if i is not None and i < len(vals) else None
        if not g("交易时间") or not isinstance(g("金额(元)"), (int, float, Decimal)):
            continue
        try:
            dt = to_dt(g("交易时间"))
        except Exception:
            continue
        raw.append({
            "dt": dt, "direction": clean(g("收/支")), "type": clean(g("交易类型")),
            "party": clean(g("交易对方")), "item": clean(g("商品")), "method": clean(g("支付方式")),
            "status": clean(g("当前状态")), "amt": q2(g("金额(元)")), "id": clean(g("交易单号")),
        })
    rows = []
    withdrawals = []
    refunds = []
    expenses = []
    for r in raw:
        d = r["direction"]
        if d == "/" and "提现" in r["type"]:
            row = make_row("微信", r["dt"], "内部", r["amt"], "内部流转", "零钱提现", r["party"], r["item"],
                           r["method"], r["type"], r["status"], include=False,
                           note="微信零钱→银行卡；银行到账=提现金额−手续费")
            rows.append(row)
            withdrawals.append(r)
        elif d == "收入" and ("退款" in r["type"] or "退款" in r["status"]):
            refunds.append(r)
        elif d == "收入":
            cat, sub = classify_income("微信", r["party"], r["type"] + " " + r["item"])
            rows.append(make_row("微信", r["dt"], "收入", r["amt"], cat, sub, r["party"], r["item"],
                                 r["method"], r["type"], r["status"], include=True))
        elif d == "支出":
            cat, sub, campus = classify_expense("微信", r["party"], r["item"], r["type"], amount=r["amt"])
            row = make_row("微信", r["dt"], "支出", r["amt"], cat, sub, r["party"], r["item"],
                           r["method"], r["type"], r["status"], include=True, campus=campus)
            rows.append(row)
            expenses.append((r, row))
        else:
            rows.append(make_row("微信", r["dt"], "不计", r["amt"], "待分类", "未知方向", r["party"], r["item"],
                                 r["method"], r["type"], r["status"], include=False, note="未识别方向"))
    # 微信退款：匹配原支出，按原交易月份/分类冲减；匹配不上按退款自身分类
    for r in refunds:
        best = None
        for er, erow in expenses:
            if erow["match_group"] and erow["match_group"].startswith("WX-REF"):
                continue
            if er["amt"] != r["amt"]:
                continue
            party_ok = (r["party"] in ("/", "", r["party"]) or er["party"] in ("/", "", r["party"])
                        or r["party"] in er["party"] or er["party"] in r["party"])
            if not party_ok and not ("红包" in r["type"] and "红包" in er["type"]):
                continue
            diff = abs((r["dt"] - er["dt"]).total_seconds())
            if diff > 90 * 86400:
                continue
            if best is None or diff < best[0]:
                best = (diff, er, erow)
        if best:
            _, er, erow = best
            mg = f"WX-REF-{len([x for x in rows if x['match_group'].startswith('WX-REF')]) + 1:03d}"
            cat, sub, campus = erow["category"], erow["subcategory"], erow["campus"]
            erow["match_group"] = mg
            rows.append(make_row("微信", r["dt"], "退款", r["amt"], cat, sub, r["party"], r["item"],
                                 r["method"], r["type"], r["status"], include=True, match_group=mg,
                                 note="退款冲减原支出", campus=campus, month=erow["month"], is_refund=True))
        else:
            cat, sub, campus = classify_refund("微信", r["party"], r["item"], r["type"])
            rows.append(make_row("微信", r["dt"], "退款", r["amt"], cat, sub, r["party"], r["item"],
                                 r["method"], r["type"], r["status"], include=True,
                                 note="退款（未匹配到原支出，按退款自身分类冲减）", campus=campus, is_refund=True))
    meta = {
        "id": "wechat", "name": "微信支付", "file": path.name, "records": len(raw),
        "inflow": q2(sum(r["amt"] for r in raw if r["direction"] == "收入")),
        "outflow": q2(sum(r["amt"] for r in raw if r["direction"] == "支出")),
        "neutral": q2(sum(r["amt"] for r in raw if r["direction"] == "/")),
        "refunds": q2(sum(r["amt"] for r in refunds)),
        "net_expense": q2(sum(r["amt"] for r in raw if r["direction"] == "支出") - sum(r["amt"] for r in refunds)),
        "notes": "退款冲减支出、不计收入；零钱提现属内部流转；原始收入中的退款行已剔除。",
    }
    return rows, meta, withdrawals


# ---------------------------------------------------------------------------
# 支付宝
# ---------------------------------------------------------------------------

def parse_alipay(path: Path):
    lines = path.read_text(encoding="gb18030").splitlines()
    hi = None
    for i, line in enumerate(lines):
        if line.startswith("交易时间,"):
            hi = i
            break
    if hi is None:
        raise ValueError("支付宝 CSV 未找到交易时间表头")
    hdr = [h.strip() for h in lines[hi].rstrip(",").split(",")]
    raw = []
    for line in lines[hi + 1:]:
        if not line.strip():
            continue
        vals = [v.strip() for v in next(csv.reader([line]))]
        vals += [""] * (len(hdr) - len(vals))
        d = dict(zip(hdr, vals))
        try:
            dt = to_dt(d["交易时间"])
        except Exception:
            continue
        d["dt"] = dt
        d["amt"] = q2(d.get("金额"))
        raw.append(d)
    rows = []
    expenses = []       # (raw, row, is_closed)
    refunds = []
    repayments = []
    failed = []
    for d in raw:
        direction = clean(d.get("收/支"))
        status = clean(d.get("交易状态"))
        party = clean(d.get("交易对方"))
        desc = clean(d.get("商品说明"))
        raw_cat = clean(d.get("交易分类"))
        method = clean(d.get("收/付款方式"))
        if direction == "支出":
            cat, sub, campus = classify_expense("支付宝", party, desc, raw_cat, amount=d["amt"])
            if status == "交易关闭":
                row = make_row("支付宝", d["dt"], "不计", d["amt"], cat, sub, party, desc, method, raw_cat,
                               status, include=False, note="交易关闭，不计支出；通常与同额退款配对")
                rows.append(row)
                expenses.append((d, row, True))
            else:
                merchant = party
                row = make_row("支付宝", d["dt"], "支出", d["amt"], cat, sub, party, desc, method, raw_cat,
                               status, include=True, campus=campus, merchant=merchant)
                rows.append(row)
                expenses.append((d, row, False))
        elif direction == "不计收支":
            if raw_cat == "信用借还":
                if status == "还款成功":
                    row = make_row("支付宝", d["dt"], "内部", d["amt"], "内部流转", "花呗还款", party, desc,
                                   method, raw_cat, status, include=False, note="花呗还款（内部流转，与银行支付宝-还款配对）")
                    rows.append(row)
                    repayments.append((d, row))
                else:
                    row = make_row("支付宝", d["dt"], "不计", d["amt"], "不计收支", "还款失败", party, desc,
                                   method, raw_cat, status, include=False, note="还款失败：平台汇总计入不计收支，但实际未发生，完全剔除")
                    rows.append(row)
                    failed.append((d, row))
            elif status == "退款成功" or raw_cat == "退款":
                refunds.append(d)
            else:
                rows.append(make_row("支付宝", d["dt"], "不计", d["amt"], "不计收支", raw_cat, party, desc,
                                     method, raw_cat, status, include=False, note="平台不计收支，未纳入"))
        elif direction == "收入":
            cat, sub = classify_income("支付宝", party, desc)
            rows.append(make_row("支付宝", d["dt"], "收入", d["amt"], cat, sub, party, desc, method, raw_cat,
                                 status, include=True))
    # 退款匹配：优先交易关闭；否则成功/支付成功
    used = set()
    matched_refund_total = ZERO
    for r in refunds:
        best = None
        for idx, (d, erow, closed) in enumerate(expenses):
            if idx in used:
                continue
            if d["amt"] != r["amt"]:
                continue
            party_ok = (d.get("交易对方") == r.get("交易对方") or d.get("交易对方") in r.get("商品说明", "")
                        or r.get("交易对方") in d.get("商品说明", ""))
            if not party_ok:
                continue
            diff = abs((r["dt"] - d["dt"]).total_seconds())
            if diff > 120 * 86400:
                continue
            score = (0 if closed else 1, diff)
            if best is None or score < best[0]:
                best = (score, idx, d, erow, closed)
        if best:
            _, idx, d, erow, closed = best
            used.add(idx)
            cat, sub, campus = erow["category"], erow["subcategory"], erow["campus"]
            mg = f"AL-REF-{len([x for x in rows if x['match_group'].startswith('AL-REF')]) + 1:03d}"
            erow["match_group"] = mg
            if closed:
                row = make_row("支付宝", r["dt"], "不计", r["amt"], cat, sub, r.get("交易对方", ""),
                               r.get("商品说明", ""), r.get("收/付款方式", ""), r.get("交易分类", ""),
                               r.get("交易状态", ""), include=False, match_group=mg,
                               note="对应交易关闭，关闭+退款净额为 0")
                rows.append(row)
            else:
                matched_refund_total += r["amt"]
                rows.append(make_row("支付宝", r["dt"], "退款", r["amt"], cat, sub, r.get("交易对方", ""),
                                     r.get("商品说明", ""), r.get("收/付款方式", ""), r.get("交易分类", ""),
                                     r.get("交易状态", ""), include=True, match_group=mg,
                                     note="退款冲减原成功支出（按原交易月份/分类）", campus=campus,
                                     month=erow["month"], is_refund=True))
        else:
            cat, sub, campus = classify_refund("支付宝", r.get("交易对方", ""), r.get("商品说明", ""), r.get("交易分类", ""))
            rows.append(make_row("支付宝", r["dt"], "退款", r["amt"], cat, sub, r.get("交易对方", ""),
                                 r.get("商品说明", ""), r.get("收/付款方式", ""), r.get("交易分类", ""),
                                 r.get("交易状态", ""), include=True, note="退款（未匹配原交易，按退款自身分类冲减）",
                                 campus=campus, is_refund=True))
    meta = {
        "id": "alipay", "name": "支付宝", "file": path.name, "records": len(raw),
        "outflow_raw": q2(sum(d["amt"] for d in raw if d.get("收/支") == "支出")),
        "refunds": q2(sum(r["amt"] for r in refunds)),
        "outflow_net": q2(sum(d["amt"] for d in raw if d.get("收/支") == "支出") - sum(r["amt"] for r in refunds)),
        "not_counted": q2(sum(d["amt"] for d in raw if d.get("收/支") == "不计收支")),
        "failed_repayments": q2(sum(d["amt"] for d, _ in failed)),
        "not_counted_success_repayment": q2(sum(d["amt"] for d, _ in repayments)),
        "notes": "退款冲减支出；交易关闭不计；还款失败完全剔除；成功花呗还款属内部流转。",
    }
    return rows, meta, repayments, failed, matched_refund_total


# ---------------------------------------------------------------------------
# 银行
# ---------------------------------------------------------------------------

BOC_COLS = [(0, 100, "date"), (100, 160, "time"), (160, 220, "currency"), (220, 290, "amount"),
            (290, 335, "balance"), (335, 395, "name"), (395, 440, "channel"), (440, 510, "branch"),
            (510, 590, "memo"), (590, 665, "counterparty"), (665, 730, "account"), (730, 1000, "bank")]


def parse_boc_pdf(path: Path, password: str | None):
    reader = PdfReader(str(path))
    if reader.is_encrypted:
        if not password:
            raise ValueError("银行 PDF 已加密，请通过 --password 提供密码（或使用 --skip-bank）")
        if not reader.decrypt(password):
            raise ValueError("银行 PDF 密码错误")
    rows = []
    for pi, page in enumerate(reader.pages):
        chunks = []
        def visitor(text, cm, tm, font_dict, font_size):
            t = text.replace("\n", "").strip()
            if not t:
                return
            x = cm[4] + tm[4] * cm[0]
            y = cm[5] + tm[5] * cm[3]
            chunks.append((round(x, 1), round(y, 1), t))
        page.extract_text(visitor_text=visitor)
        starts = sorted([c for c in chunks if c[0] < 100 and re.fullmatch(r"\d{4}-\d{2}-\d{2}", c[2]) and c[1] <= 445],
                        key=lambda c: -c[1])
        for si, s in enumerate(starts):
            y0 = s[1]
            ylow = starts[si + 1][1] if si + 1 < len(starts) else y0 - 18.0
            cells = defaultdict(list)
            for x, y, t in chunks:
                if not (ylow < y <= y0 + 0.1 and (y < 445 or x < 100)):
                    continue
                for a, b, name in BOC_COLS:
                    if a <= x < b:
                        cells[name].append((y, x, t))
                        break
            row = {}
            for _, _, name in BOC_COLS:
                vs = sorted(cells.get(name, []), key=lambda v: (-v[0], v[1]))
                row[name] = "".join(v[2] for v in vs).strip()
            row["page"] = pi + 1
            rows.append(row)
    out = []
    for r in rows:
        dt = to_dt(r["date"] + " " + r["time"])
        out.append({
            "dt": dt, "date": r["date"], "time": r["time"], "page": r["page"],
            "amount": q2(r["amount"]), "balance": q2(r["balance"]), "name": clean(r["name"]),
            "channel": clean(r["channel"]), "branch": clean(r["branch"]), "memo": clean(r["memo"]),
            "counterparty": clean(r["counterparty"]), "account": clean(r["account"]), "bank": clean(r["bank"]),
        })
    return out


def load_bank(path: Path | None, bank_json: Path | None, password: str | None, skip: bool):
    if skip:
        return [], {"id": "boc", "name": "中国银行借记卡", "file": "", "records": 0, "debit": 0, "credit": 0, "skipped": True}
    if bank_json:
        raw = json.loads(bank_json.read_text(encoding="utf-8"))
        rows = []
        for r in raw:
            rows.append({
                "dt": to_dt(r["date"] + " " + r["time"]), "date": r["date"], "time": r["time"],
                "page": r.get("page", 0), "amount": q2(r["amount"]), "balance": q2(r["balance"]),
                "name": clean(r["name"]), "channel": clean(r.get("channel", "")), "branch": clean(r.get("branch", "")),
                "memo": clean(r.get("memo", "")), "counterparty": clean(r.get("counterparty", "")),
                "account": clean(r.get("account", "")), "bank": clean(r.get("bank", "")),
            })
    elif path and path.exists():
        rows = parse_boc_pdf(path, password)
    else:
        raise ValueError("未提供银行 PDF 或 --bank-json；如无银行流水请使用 --skip-bank")
    debit = q2(sum(-r["amount"] for r in rows if r["amount"] < 0))
    credit = q2(sum(r["amount"] for r in rows if r["amount"] > 0))
    mism = 0
    for i in range(1, len(rows)):
        prev, cur = rows[i - 1], rows[i]
        if abs((prev["balance"] - prev["amount"]) - cur["balance"]) > Decimal("0.011"):
            mism += 1
    meta = {"id": "boc", "name": "中国银行借记卡", "file": (path.name if path else (bank_json.name if bank_json else "")),
            "records": len(rows), "debit": debit, "credit": credit, "balance_mismatches": mism,
            "notes": "银行是资金清算层：与平台重复的卡支付只保留平台侧；提现/还款/取现存现为内部流转。"}
    return rows, meta


# ---------------------------------------------------------------------------
# 银行匹配与分类
# ---------------------------------------------------------------------------

def process_bank(bank_raw, wx_rows, ali_rows, wechat_withdrawals, alipay_repayments):
    rows = []
    # 平台卡支付候选
    cands = []
    for r in wx_rows:
        if r["flow"] == "支出" and "中国银行储蓄卡" in r["payment_method"]:
            cands.append({"source": "wechat", "row": r, "amt": r["amount"], "dt": to_dt(r["time"]), "matched": False})
    for r in ali_rows:
        if r["flow"] == "支出" and "中国银行储蓄卡" in r["payment_method"]:
            cands.append({"source": "alipay", "row": r, "amt": r["amount"], "dt": to_dt(r["time"]), "matched": False})
    used = set()
    matched_alipay = {"count": 0, "amount": ZERO}
    matched_wechat = {"count": 0, "amount": ZERO}
    partial_matches = []
    bank_weights = {"withdraw": [ZERO, 0], "repay": [ZERO, 0], "duplicate": [ZERO, 0], "cash_out": ZERO,
                    "cash_in": ZERO, "platform_refund_dup": [ZERO, 0]}
    withdrawal_rows = []
    repay_rows = []
    for b in bank_raw:
        amt = b["amount"]
        abs_amt = abs(amt)
        name, memo, cp = b["name"], b["memo"], b["counterparty"]
        text = f"{memo} {cp}"
        # 1) 内部：微信提现
        if name in ("网上快捷提现", "银联入账") and ("微信零钱提现" in text or name == "网上快捷提现"):
            r = make_row("银行", b["dt"], "内部", abs_amt, "内部流转", "微信零钱提现到账", cp, memo,
                         "银行借记卡", name, "已到账", include=False,
                         note="对应微信零钱提现；内部流转")
            rows.append(r); withdrawal_rows.append(r)
            bank_weights["withdraw"][0] += abs_amt; bank_weights["withdraw"][1] += 1
            continue
        # 2) 内部：花呗还款
        if name == "网上快捷支付" and "支付宝-还款" in memo:
            r = make_row("银行", b["dt"], "内部", abs_amt, "内部流转", "花呗还款", "支付宝", memo,
                         "银行借记卡", name, "还款成功", include=False,
                         note="对应支付宝成功花呗还款；内部流转")
            rows.append(r); repay_rows.append(r)
            bank_weights["repay"][0] += abs_amt; bank_weights["repay"][1] += 1
            continue
        # 3) 内部：ATM 取现/存现
        if name == "自助取款":
            rows.append(make_row("银行", b["dt"], "内部", abs_amt, "内部流转", "ATM 取现", cp, memo,
                                 "银行借记卡", name, "", include=False,
                                 note="现金形态转换；现金去向未追踪"))
            bank_weights["cash_out"] += abs_amt
            continue
        if name == "自助存款":
            rows.append(make_row("银行", b["dt"], "内部", abs_amt, "内部流转", "ATM 存现", cp, memo,
                                 "银行借记卡", name, "", include=False,
                                 note="现金形态转换；现金来源未追踪"))
            bank_weights["cash_in"] += abs_amt
            continue
        # 4) 银行侧平台退款（财付通）：与微信退款重复，不二次冲减
        if name == "网上快捷退款" and "财付通" in text:
            rows.append(make_row("银行", b["dt"], "不计", abs_amt, "退款（平台侧）", "财付通退款", cp, memo,
                                 "银行借记卡", name, "", include=False,
                                 note="与微信卡支付退款一一对应；平台侧已冲减，银行侧剔除，不计收入/不二次冲减"))
            bank_weights["platform_refund_dup"][0] += abs_amt; bank_weights["platform_refund_dup"][1] += 1
            continue
        # 5) 银行侧直连退款
        if name in ("网上快捷退款", "POS退货"):
            cat, sub, campus = classify_refund("银行", cp, memo, "", memo)
            r = make_row("银行", b["dt"], "退款", abs_amt, cat, sub, cp, memo, "银行借记卡", name,
                         "", include=True, note="银行直连消费退款，冲减支出（不计收入）", campus=campus,
                         merchant=("美团" if "美团" in text else ("京东" if has(text, "京东", "网银在线") else ("洗衣/洗浴" if "POS" in name else cp))),
                         is_refund=True)
            rows.append(r)
            continue
        # 6) 银行收入
        if name in ("财政支付", "报销", "转账收入"):
            cat, sub = classify_income("银行", cp, memo, name, memo)
            note = ""
            if has(memo, "报销", "代收"):
                note = "代收/报销回款；报告单列"
            rows.append(make_row("银行", b["dt"], "收入", abs_amt, cat, sub, cp, memo,
                                 "银行借记卡", name, "", include=True, note=note,
                                 merchant=cp))
            continue
        if name == "跨行转账":
            rows.append(make_row("银行", b["dt"], "收入", abs_amt, "家庭支持", "亲属跨行转账", cp, memo,
                                 "银行借记卡", name, "", include=True,
                                 merchant=cp))
            continue
        if name == "结息":
            rows.append(make_row("银行", b["dt"], "收入", abs_amt, "其他收入/利息", "活期利息", cp, memo,
                                 "银行借记卡", name, "", include=True))
            continue
        # 7) 银行→平台卡支付匹配
        if name == "网上快捷支付" and ("支付宝" in memo or "财付通" in memo):
            src = "alipay" if "支付宝" in memo else "wechat"
            best = None
            for ci, c in enumerate(cands):
                if ci in used or c["source"] != src or c["amt"] != abs_amt:
                    continue
                diff = abs((b["dt"] - c["dt"]).total_seconds())
                limit = 7 * 86400 if src == "alipay" else 2 * 86400
                if diff <= limit:
                    score = (diff, ci)
                    if best is None or score < best[0]:
                        best = (score, ci, c, diff)
            if best:
                _, ci, c, diff = best
                used.add(ci)
                mg = f"BANK-{'ALI' if src == 'alipay' else 'WX'}-{ci:03d}"
                c["matched"] = True
                c["row"]["match_group"] = mg
                c["row"]["note"] = (c["row"].get("note", "") + "；与银行流水同一笔，保留平台侧").strip("；")
                rows.append(make_row("银行", b["dt"], "不计", abs_amt, "银行重复项", "平台卡支付", cp, memo,
                                     "银行借记卡", name, "", include=False, match_group=mg,
                                     note=f"与{'支付宝' if src == 'alipay' else '微信'}同一笔（时间差 {int(diff)}s），保留平台侧"))
                bank_weights["duplicate"][0] += abs_amt; bank_weights["duplicate"][1] += 1
                if src == "alipay":
                    matched_alipay["count"] += 1; matched_alipay["amount"] += abs_amt
                else:
                    matched_wechat["count"] += 1; matched_wechat["amount"] += abs_amt
                continue
            # 部分匹配：组合支付中由银行卡支付的部分
            partial = None
            for ci, c in enumerate(cands):
                if ci in used or c["source"] != src or c["amt"] <= abs_amt:
                    continue
                diff = abs((b["dt"] - c["dt"]).total_seconds())
                if diff <= 600 and "花呗" in c["row"]["payment_method"] and "中国银行" in c["row"]["payment_method"]:
                    score = (diff, ci)
                    if partial is None or score < partial[0]:
                        partial = (score, ci, c, diff)
            if partial:
                _, ci, c, diff = partial
                used.add(ci)
                mg = f"BANK-PARTIAL-{ci:03d}"
                c["row"]["match_group"] = mg
                c["row"]["note"] = (c["row"].get("note", "") + "；组合支付：银行仅扣银行卡腿，其余由花呗分期；平台侧保留全额").strip("；")
                rows.append(make_row("银行", b["dt"], "不计", abs_amt, "银行重复项", "平台组合支付（银行卡腿）", cp, memo,
                                     "银行借记卡", name, "", include=False, match_group=mg,
                                     note=f"与{'支付宝' if src == 'alipay' else '微信'} {c['amt']} 组合支付中的银行卡腿（差额由花呗分期），不重复计支出"))
                bank_weights["duplicate"][0] += abs_amt; bank_weights["duplicate"][1] += 1
                matched_alipay["count"] += 1; matched_alipay["amount"] += abs_amt
                partial_matches.append({"bank_date": b["date"], "bank_time": b["time"], "bank_amount": f(abs_amt),
                                        "platform_amount": f(c["amt"]), "platform_party": c["row"]["counterparty"],
                                        "method": c["row"]["payment_method"],
                                        "note": "组合支付：银行卡腿 + 花呗分期；花呗还款已计入内部流转"})
                continue
            # 未匹配的支付宝/财付通银行扣款 → 银行唯一支出
        # 8) 银行唯一支出
        cat, sub, campus = classify_expense("银行", cp, memo, "", name, memo, amount=abs_amt)
        merchant = None
        if "美团" in memo:
            # 提取美团商户名
            m = re.search(r"美团(?:App)?(.+?)(?:\(|$)", memo.replace("美团支付(钱袋宝)-", ""))
            merchant = "美团·" + (m.group(1)[:18] if m and m.group(1) else "消费")
        elif "网银在线" in memo:
            merchant = memo.split("网银在线-")[-1][:24] or "网银在线"
        elif "程支付" in memo:
            merchant = "去哪儿网"
        elif "京东" in memo:
            merchant = "京东"
        elif "云想" in memo or "浣熊" in memo:
            merchant = "洗衣/洗浴"
        elif "支付宝-" in memo:
            merchant = "支付宝个人转账"
        note = "银行直连支出（平台账单未包含）"
        if "支付宝-" in memo:
            note = "银行侧支付宝个人转账"
        rows.append(make_row("银行", b["dt"], "支出", abs_amt, cat, sub, cp, memo,
                             "银行借记卡", name, "", include=True, campus=campus, note=note,
                             merchant=merchant))
    # 未匹配平台卡支付（部分匹配/平台独有）：保留平台侧并标记
    unmatched_platform = []
    for ci, c in enumerate(cands):
        if ci in used:
            continue
        c["row"]["note"] = (c["row"].get("note", "") + "；银行侧无对应借记/已由花呗等非银行渠道支付").strip("；")
        unmatched_platform.append({"source": c["source"], "date": c["row"]["date"], "amount": f(c["amt"]),
                                  "counterparty": c["row"]["counterparty"], "method": c["row"]["payment_method"]})
    return rows, {
        "matched_alipay": matched_alipay, "matched_wechat": matched_wechat,
        "partial_matches": partial_matches, "unmatched_platform": unmatched_platform,
        "bank_weights": bank_weights, "withdrawal_rows": withdrawal_rows, "repay_rows": repay_rows,
        "cands": cands, "used": used,
    }


# ---------------------------------------------------------------------------
# 汇总
# ---------------------------------------------------------------------------

def build_aggregates(rows, wx_meta, ali_meta, boc_meta, bank_info, matched_refund_total, withdrawals):
    inc_rows = [r for r in rows if r["include"] and r["flow"] == "收入"]
    exp_rows = [r for r in rows if r["include"] and r["flow"] == "支出"]
    ref_rows = [r for r in rows if r["include"] and r["flow"] == "退款"]
    external_income = q2(sum(r["signed"] for r in inc_rows))
    external_expense = q2(-sum(r["signed"] for r in exp_rows + ref_rows))
    net_surplus = q2(external_income - external_expense)
    savings_rate = q2(net_surplus / external_income * 100) if external_income > 0 else ZERO

    def agg_income():
        out = []
        for cat in INCOME_CATS:
            rs = [r for r in inc_rows if r["category"] == cat]
            if not rs:
                continue
            subs = defaultdict(lambda: [ZERO, 0])
            for r in rs:
                subs[r["subcategory"]][0] += r["signed"]; subs[r["subcategory"]][1] += 1
            out.append({"category": cat, "amount": q2(sum(r["signed"] for r in rs)), "count": len(rs),
                        "share": q2(sum(r["signed"] for r in rs) / external_income * 100) if external_income else ZERO,
                        "subcategories": [{"name": k, "amount": q2(v[0]), "count": v[1]} for k, v in sorted(subs.items(), key=lambda kv: -kv[1][0])]})
        return sorted(out, key=lambda x: -x["amount"])

    def agg_expense():
        out = []
        for cat in EXPENSE_CATS:
            rs = [r for r in exp_rows + ref_rows if r["category"] == cat]
            if not rs:
                continue
            amt = q2(-sum(r["signed"] for r in rs))
            if amt == 0:
                continue
            subs = defaultdict(lambda: [ZERO, 0])
            for r in rs:
                subs[r["subcategory"]][0] += -r["signed"]
                if r["flow"] == "支出":
                    subs[r["subcategory"]][1] += 1
            out.append({"category": cat, "amount": amt, "count": len([r for r in rs if r["flow"] == "支出"]),
                        "share": q2(amt / external_expense * 100) if external_expense else ZERO,
                        "subcategories": [{"name": k, "amount": q2(v[0]), "count": v[1]} for k, v in sorted(subs.items(), key=lambda kv: -kv[1][0]) if q2(v[0]) != 0]})
        # 任何未列入固定分类的
        known = set(EXPENSE_CATS)
        extra = [r for r in exp_rows + ref_rows if r["category"] not in known]
        if extra:
            amt = q2(-sum(r["signed"] for r in extra))
            if amt:
                out.append({"category": "其他支出", "amount": amt, "count": len([r for r in extra if r["flow"] == "支出"]),
                            "share": q2(amt / external_expense * 100), "subcategories": []})
        return sorted(out, key=lambda x: -x["amount"])

    income_cats = agg_income()
    expense_cats = agg_expense()

    # 月度
    months = sorted(set(r["month"] for r in rows if r["include"]))
    if not months:
        months = [f"{datetime.now().year}-{m:02d}" for m in range(1, 13)]
    monthly = []
    for m in months:
        rs = [r for r in rows if r["include"] and r["month"] == m]
        inc = q2(sum(r["signed"] for r in rs if r["flow"] == "收入"))
        exp = q2(-sum(r["signed"] for r in rs if r["flow"] in ("支出", "退款")))
        monthly.append({
            "month": m, "income": inc, "expense": exp, "net": q2(inc - exp),
            "family_support": q2(sum(r["signed"] for r in rs if r["flow"] == "收入" and r["category"] == "家庭支持")),
            "research": q2(sum(r["signed"] for r in rs if r["flow"] == "收入" and r["category"] == "科研劳务/补助")),
            "reimbursement": q2(sum(r["signed"] for r in rs if r["flow"] == "收入" and r["category"] == "报销回款")),
        })

    # 商家 Top
    m_map = defaultdict(lambda: [ZERO, 0, Counter()])
    for r in exp_rows + ref_rows:
        key = r["merchant"] or r["counterparty"] or "未知"
        m_map[key][0] += -r["signed"]; m_map[key][1] += 1; m_map[key][2][r["category"]] += 1
    top_merchants = []
    for name, (amt, cnt, cats) in sorted(m_map.items(), key=lambda kv: -kv[1][0]):
        if q2(amt) <= 0:
            continue
        top_merchants.append({"name": name[:32], "amount": q2(amt), "count": cnt,
                              "category": cats.most_common(1)[0][0]})
    top_merchants = top_merchants[:20]

    # 分类收入明细 / 家庭支持等
    def sum_cat(cat):
        return q2(sum(r["signed"] for r in inc_rows if r["category"] == cat))

    family = sum_cat("家庭支持"); research = sum_cat("科研劳务/补助"); reimb = sum_cat("报销回款")
    redpacket = sum_cat("红包/礼金"); friends = sum_cat("同学/朋友转账/AA"); other_inc = sum_cat("其他收入/利息")
    income_breakdown = [
        {"group": "家庭支持", "amount": family, "count": len([r for r in inc_rows if r["category"] == "家庭支持"]),
         "share": q2(family / external_income * 100) if external_income else ZERO,
         "items": [{"name": k, "amount": q2(v[0]), "count": v[1]} for k, v in sorted(
             ((k, [sum(r["signed"] for r in inc_rows if r["category"] == "家庭支持" and r["subcategory"] == k),
               len([r for r in inc_rows if r["category"] == "家庭支持" and r["subcategory"] == k])])
              for k in set(r["subcategory"] for r in inc_rows if r["category"] == "家庭支持")), key=lambda kv: -kv[1][0])]},
        {"group": "科研劳务/补助", "amount": research, "count": len([r for r in inc_rows if r["category"] == "科研劳务/补助"]),
         "share": q2(research / external_income * 100) if external_income else ZERO, "items": []},
        {"group": "报销回款", "amount": reimb, "count": len([r for r in inc_rows if r["category"] == "报销回款"]),
         "share": q2(reimb / external_income * 100) if external_income else ZERO, "items": []},
        {"group": "红包/礼金", "amount": redpacket, "count": len([r for r in inc_rows if r["category"] == "红包/礼金"]),
         "share": q2(redpacket / external_income * 100) if external_income else ZERO, "items": []},
        {"group": "同学/朋友转账/AA", "amount": friends, "count": len([r for r in inc_rows if r["category"] == "同学/朋友转账/AA"]),
         "share": q2(friends / external_income * 100) if external_income else ZERO, "items": []},
        {"group": "其他收入/利息", "amount": other_inc, "count": len([r for r in inc_rows if r["category"] == "其他收入/利息"]),
         "share": q2(other_inc / external_income * 100) if external_income else ZERO, "items": []},
    ]
    income_breakdown = [x for x in income_breakdown if x["amount"] != 0]

    # 校园 vs 校外
    campus_rows = [r for r in exp_rows + ref_rows if r["campus"]]
    campus_amt = q2(-sum(r["signed"] for r in campus_rows))
    off_amt = q2(external_expense - campus_amt)
    campus = {"campus": {"amount": campus_amt, "count": len([r for r in campus_rows if r["flow"] == "支出"])},
              "offcampus": {"amount": off_amt, "count": len([r for r in exp_rows if not r["campus"]])},
              "note": "校园内消费含食堂/校内餐饮、平台缴费、校园网费、校内打印/考试等；按交易对方与商品说明识别。"}

    # 大额支出
    large = []
    for r in sorted(exp_rows, key=lambda r: -r["amount"]):
        if r["amount"] >= Decimal("300"):
            large.append({"date": r["date"], "name": r["merchant"] or r["counterparty"], "amount": r["amount"],
                          "category": r["category"], "note": (r["description"][:40] if r["description"] not in ("", "/", "----------", "-------------------") else r["note"])})
    large = large[:18]

    # 订阅/会员：按关键词聚合，避免重复计数
    sub_patterns = [
        ("视频会员", lambda r: has(r["merchant"] + r["description"], "视频", "爱奇艺", "优酷", "哔哩哔哩", "腾讯视频", "芒果TV", "Netflix")),
        ("音乐会员", lambda r: has(r["merchant"] + r["description"], "音乐", "QQ音乐", "网易云", "Spotify")),
        ("网盘/云存储", lambda r: has(r["merchant"] + r["description"], "网盘", "云空间", "云存储", "iCloud")),
        ("阅读/办公/工具订阅", lambda r: has(r["merchant"] + r["description"], "Office", "WPS", "扫描全能王", "ToDesk", "问卷星", "Notion", "GitHub", "会员")),
        ("AI/API 服务", lambda r: has(r["merchant"] + r["description"], "OpenAI", "ChatGPT", "Anthropic", "Cursor", "DeepSeek", "API", "Claude")),
        ("购物会员", lambda r: "PLUS" in r["description"] or "会员" in r["description"]),
    ]
    subs = defaultdict(lambda: [ZERO, 0])
    assigned = set()
    for r in exp_rows:
        if r["flow"] != "支出":
            continue
        for label, pred in sub_patterns:
            if pred(r):
                subs[label][0] += r["amount"]; subs[label][1] += 1
                assigned.add(id(r)); break
    subscriptions = [{"name": k, "amount": q2(v[0]), "count": v[1],
                      "note": "按商户/商品关键词识别；含连续包月/包年/按量服务，具体以账单为准" if k != "Stripe 线上服务" else "Stripe 商户，具体服务待确认"}
                     for k, v in sorted(subs.items(), key=lambda kv: -kv[1][0])]
    subs_total = q2(sum(x["amount"] for x in subscriptions))

    # 内部流转
    wd_gross = q2(sum(r["amount"] for r in rows if r["source"] == "微信" and r["flow"] == "内部" and r["subcategory"] == "零钱提现"))
    wd_net = q2(sum(r["amount"] for r in rows if r["source"] == "银行" and r["flow"] == "内部" and r["subcategory"] == "微信零钱提现到账"))
    wd_fee = q2(wd_gross - wd_net) if wd_net > 0 else q2(sum(q2(r["amount"] / Decimal("1.001")) for r in withdrawals) and 0)
    if wd_net == 0:
        wd_net = q2(wd_gross - wd_fee)
    hp = [r for r in rows if r["source"] == "支付宝" and r["flow"] == "内部" and r["subcategory"] == "花呗还款"]
    hp_amt = q2(sum(r["amount"] for r in hp))
    dup_count = bank_info["bank_weights"]["duplicate"][1]
    dup_amt = q2(bank_info["bank_weights"]["duplicate"][0])
    cash_out = q2(bank_info["bank_weights"]["cash_out"])
    cash_in = q2(bank_info["bank_weights"]["cash_in"])
    platform_ref_dup = q2(bank_info["bank_weights"]["platform_refund_dup"][0])
    internal_total = q2(wd_gross + hp_amt + cash_out + cash_in)

    return {
        "inc_rows": inc_rows, "exp_rows": exp_rows, "ref_rows": ref_rows,
        "external_income": external_income, "external_expense": external_expense,
        "net_surplus": net_surplus, "savings_rate": savings_rate,
        "income_categories": income_cats, "expense_categories": expense_cats,
        "monthly": monthly, "top_merchants": top_merchants,
        "income_breakdown": income_breakdown,
        "family_support": family, "research_income": research, "reimbursement": reimb,
        "redpacket": redpacket, "friends_aa": friends, "other_income": other_inc,
        "campus": campus, "large_expenses": large, "subscriptions": subscriptions, "subs_total": subs_total,
        "wd_gross": wd_gross, "wd_net": wd_net, "wd_fee": wd_fee, "hp_amt": hp_amt,
        "dup_count": dup_count, "dup_amt": dup_amt, "cash_out": cash_out, "cash_in": cash_in,
        "platform_ref_dup": platform_ref_dup, "internal_total": internal_total,
        "refund_total": q2(wx_meta["refunds"] + ali_meta["refunds"] + sum(r["amount"] for r in rows if r["source"] == "银行" and r["flow"] == "退款")),
        "matched_refund_total": matched_refund_total,
    }


# ---------------------------------------------------------------------------
# 输出
# ---------------------------------------------------------------------------

HEAD_FILL = PatternFill("solid", fgColor="0F766E")
SUB_FILL = PatternFill("solid", fgColor="E8F5F2")
HEAD_FONT = Font(color="FFFFFF", bold=True, size=11)
TITLE_FONT = Font(bold=True, size=14, color="0F766E")
THIN = Side(style="thin", color="D8E3DF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY_FMT = '#,##0.00;[Red]-#,##0.00'


def write_excel(path: Path, rows, agg, summary):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    def sheet(name):
        ws = wb.create_sheet(name)
        ws.sheet_view.showGridLines = False
        return ws

    def title(ws, text, ncols=6):
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
        c = ws.cell(1, 1, text); c.font = TITLE_FONT; c.alignment = Alignment(vertical="center")
        ws.row_dimensions[1].height = 26

    def header(ws, row, cols):
        for j, h in enumerate(cols, 1):
            c = ws.cell(row, j, h); c.fill = HEAD_FILL; c.font = HEAD_FONT; c.border = BORDER
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[row].height = 24

    def widths(ws, widths_):
        for j, w in enumerate(widths_, 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    # 总览
    ws = sheet("总览"); title(ws, "个人收支总览（清洗口径）", 5)
    header(ws, 3, ["指标", "金额 / 数值", "说明", "", ""])
    h = summary["headline"]
    items = [
        ("统计区间", f"{summary['meta']['period']['start']} 至 {summary['meta']['period']['end']}", "输入账单中实际事务的日期范围"),
        ("外部收入", f(h["external_income"]), "剔除退款、内部流转后计入外部收入的金额"),
        ("外部支出", f(h["external_expense"]), "退款已冲减；包含相关手续费与银行唯一直连支出"),
        ("净结余", f(h["net_surplus"]), "外部收入 − 外部支出"),
        ("储蓄率", f"{h['savings_rate']:.2f}%", "净结余 / 外部收入"),
        ("家庭支持", f(h["family_support"]), "亲属转账或红包"),
        ("劳务/补贴", f(h["research_income"]), "工资、劳务或补贴类收入"),
        ("报销/代收回款", f(h["reimbursement"]), "报销与代收类回款"),
        ("退款合计", f(h["refund_total"]), "已冲减对应支出，不计为收入"),
        ("内部流转合计", f(h["internal_transfer_total"]), "提现、信用还款、现金存取等内部变动"),
        ("银行净变动", f(h["bank_net_change"]), "银行贷方合计 − 银行借方合计"),
    ]
    for i, (k, v, note) in enumerate(items, 4):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, v)
        ws.cell(i, 3, note)
        ws.merge_cells(start_row=i, start_column=3, end_row=i, end_column=5)
    widths(ws, [20, 20, 70, 10, 10])
    ws.freeze_panes = "A4"

    # 月度汇总
    ws = sheet("月度汇总"); title(ws, "月度收支汇总", 10)
    header(ws, 3, ["月份", "收入", "支出", "净结余", "家庭支持", "科研劳务", "报销回款", "储蓄率"])
    for i, m in enumerate(agg["monthly"], 4):
        vals = [m["month"], f(m["income"]), f(m["expense"]), f(m["net"]), f(m["family_support"]),
                f(m["research"]), f(m["reimbursement"]),
                (f(m["net"] / m["income"] * 100) if m["income"] else 0.0)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v); c.border = BORDER
            if j > 1 and j <= 7: c.number_format = MONEY_FMT
            if j == 8: c.number_format = '0.00"%"'
    widths(ws, [12, 14, 14, 14, 14, 14, 14, 12]); ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:H{3 + len(agg['monthly'])}"

    # 分类汇总
    ws = sheet("分类汇总"); title(ws, "收入 / 支出分类汇总", 6)
    header(ws, 3, ["类型", "一级分类", "二级分类", "金额", "笔数", "占比"])
    r = 4
    for typ, cats in (("收入", agg["income_categories"]), ("支出", agg["expense_categories"])):
        for c in cats:
            ws.cell(r, 1, typ); ws.cell(r, 2, c["category"]); ws.cell(r, 3, "—")
            ws.cell(r, 4, f(c["amount"])); ws.cell(r, 5, c["count"]); ws.cell(r, 6, f(c["share"]))
            for j in (4,): ws.cell(r, j).number_format = MONEY_FMT
            ws.cell(r, 6).number_format = '0.00"%"'
            r += 1
            for s in c.get("subcategories", []):
                ws.cell(r, 1, typ); ws.cell(r, 2, "  └ " + c["category"]); ws.cell(r, 3, s["name"])
                ws.cell(r, 4, f(s["amount"])); ws.cell(r, 5, s["count"]); ws.cell(r, 6, None)
                ws.cell(r, 4).number_format = MONEY_FMT
                for j in range(1, 7): ws.cell(r, j).font = Font(color="52606D", size=10)
                r += 1
    widths(ws, [10, 22, 34, 16, 10, 10]); ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:F{r-1}"

    # 全部交易 / 明细
    cols = ["日期", "时间", "归属月份", "来源", "方向", "金额(带符号)", "一级分类", "二级分类", "交易对方", "商品/摘要",
            "支付方式", "原始分类", "状态", "内部流转", "退款", "匹配组", "备注"]
    def write_rows(ws, cols, data, start=3):
        header(ws, start, cols)
        rr = start + 1
        for d in data:
            vals = [d["date"], d["time"], d["month"], d["source"], d["flow"], f(d["signed"]), d["category"], d["subcategory"],
                    d["counterparty"], d["description"], d["payment_method"], d["raw_category"], d["status"],
                    "是" if d["is_internal"] else "否", "是" if d["is_refund"] else "否",
                    d["match_group"], d["note"]]
            for j, v in enumerate(vals, 1):
                c = ws.cell(rr, j, v); c.border = BORDER
                if j == 6: c.number_format = MONEY_FMT
            rr += 1
        return rr - 1

    ws = sheet("全部交易"); title(ws, f"全部清洗后交易（{len(rows)} 行；含内部/不计/退款）", len(cols))
    last = write_rows(ws, cols, rows)
    widths(ws, [11, 9, 10, 9, 8, 13, 20, 22, 24, 40, 20, 16, 14, 10, 8, 16, 38])
    ws.freeze_panes = "A4"; ws.auto_filter.ref = f"A3:Q{last}"
    for name, data, ttl in [
        ("收入明细", [d for d in rows if d["include"] and d["flow"] == "收入"], "收入明细（外部收入）"),
        ("支出明细", [d for d in rows if d["include"] and d["flow"] in ("支出", "退款")], "支出与退款明细（带符号，退款为正）"),
        ("内部流转", [d for d in rows if d["flow"] == "内部" or (d["flow"] == "不计" and d["match_group"].startswith("BANK-"))],
         "内部流转与银行/平台重复项"),
    ]:
        ws = sheet(name); title(ws, f"{ttl}（{len(data)} 行）", len(cols))
        last = write_rows(ws, cols, data)
        widths(ws, [11, 9, 10, 9, 8, 13, 20, 22, 24, 40, 20, 16, 14, 10, 8, 16, 38])
        ws.freeze_panes = "A4"; ws.auto_filter.ref = f"A3:Q{last}"

    rec = summary["reconciliation"]
    # 对账
    ws = sheet("对账")
    recon_sheet_title = "银行流水对账与去重" if rec["bank_rows"] > 0 else "平台账单核对与去重"
    title(ws, recon_sheet_title, 5)
    header(ws, 3, ["项目", "笔数 / 数值", "金额", "说明", ""])
    recon_lines = [
        ("银行流水总行数", rec["bank_rows"], None, "输入银行流水记录数"),
        ("银行借方合计", None, rec["bank_debit"], "原始支出合计"),
        ("银行贷方合计", None, rec["bank_credit"], "原始收入合计"),
        ("银行净变动", None, rec["bank_net_change"], "贷方 − 借方"),
        ("银行↔支付宝匹配", rec["matched_bank_to_alipay"]["count"], rec["matched_bank_to_alipay"]["amount"], "按金额、时间与摘要匹配的重复支付"),
        ("银行↔微信匹配", rec["matched_bank_to_wechat"]["count"], rec["matched_bank_to_wechat"]["amount"], "按金额、时间与摘要匹配的重复支付"),
        ("微信提现配对", rec["internal_bridge"]["wechat_withdrawal"]["count"], rec["internal_bridge"]["wechat_withdrawal"]["gross"], "平台提现与银行到账的内部流转"),
        ("信用/花呗还款配对", rec["internal_bridge"]["alipay_huabei_repayment"]["count"], rec["internal_bridge"]["alipay_huabei_repayment"]["amount"], "成功还款列为内部流转"),
        ("银行直连支出（毛）", None, rec["bank_unique_gross"], "银行流水独有支出的毛额"),
        ("银行直连退款", None, rec["bank_refunds"], "银行流水中的退款"),
        ("银行唯一净支出", None, rec["bank_unique_net"], "计入外部支出"),
        ("平台退款（银行侧）", rec["platform_refund_duplicate"]["count"], rec["platform_refund_duplicate"]["amount"], "与平台退款重复的银行记录，剔除"),
        ("银行外部净额", None, rec["bank_external_net"], "银行净变动扣除内部流转"),
        ("内部净额", None, rec["internal_net"], "提现、还款、取现、存现净额"),
        ("外部净结余", None, rec["external_net"], "外部收入 − 外部支出"),
        ("未观测净头寸差额", None, rec["residual"], "现金、其他账户或期初余额未提供时可能出现"),
    ]
    for i, (k, n, amt, note) in enumerate(recon_lines, 4):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, n if n is not None else "")
        ws.cell(i, 3, f(amt) if amt is not None else "")
        if amt is not None: ws.cell(i, 3).number_format = MONEY_FMT
        ws.cell(i, 4, note); ws.merge_cells(start_row=i, start_column=4, end_row=i, end_column=5)
    widths(ws, [24, 14, 16, 70, 10]); ws.freeze_panes = "A4"

    # 数据质量
    ws = sheet("数据质量"); title(ws, "数据质量、口径与未决项", 4)
    header(ws, 3, ["问题", "影响", "处理", ""])
    for i, q in enumerate(summary["quality"], 4):
        ws.cell(i, 1, q["issue"]); ws.cell(i, 2, q["impact"]); ws.cell(i, 3, q["handling"])
        ws.merge_cells(start_row=i, start_column=3, end_row=i, end_column=4)
    widths(ws, [46, 44, 60, 10]); ws.freeze_panes = "A4"

    # 原始银行流水
    ws = sheet("银行流水原始"); title(ws, f"银行流水解析结果（{len(summary['_bank_raw'])} 行；按原始顺序）", 11)
    header(ws, 3, ["页码", "日期", "时间", "金额", "余额", "交易名称", "渠道", "附言", "对方账户名", "对方账号", "对方开户行"])
    for i, r in enumerate(summary["_bank_raw"], 4):
        vals = [r["page"], r["date"], r["time"], f(r["amount"]), f(r["balance"]), r["name"], r["channel"],
                r["memo"], r["counterparty"], r["account"], r["bank"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v); c.border = BORDER
            if j in (4, 5): c.number_format = MONEY_FMT
    widths(ws, [6, 11, 9, 12, 12, 14, 14, 42, 22, 18, 34]); ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:K{3 + len(summary['_bank_raw'])}"

    wb.save(path)


def write_csv(path: Path, rows):
    cols = ["date", "time", "month", "source", "flow", "signed", "category", "subcategory", "counterparty",
            "description", "payment_method", "raw_category", "status", "is_internal", "is_refund",
            "include", "match_group", "note"]
    with path.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(cols)
        for d in rows:
            w.writerow([d.get(c, "") for c in cols])


def build_summary(rows, wx_meta, ali_meta, boc_meta, bank_info, agg, bank_raw, bank_balance_mismatches, args):
    included = [r for r in rows if r["include"]]
    inc_rows = [r for r in included if r["flow"] == "收入"]
    exp_rows = [r for r in included if r["flow"] == "支出"]
    ref_rows = [r for r in included if r["flow"] == "退款"]
    top_cat = agg["expense_categories"][0] if agg["expense_categories"] else None
    top_income = agg["income_categories"][0] if agg["income_categories"] else None
    dates = [r["date"] for r in rows if r.get("date")]
    bank_dates = [r["date"] for r in rows if r["source"] == "银行" and r.get("date")]
    period = {
        "start": min(dates) if dates else "",
        "end": max(dates) if dates else "",
        "bank_end": max(bank_dates) if bank_dates else "",
    }
    if top_cat:
        biggest = f"最大支出类别：{top_cat['category']}"
        biggest_detail = f"{top_cat['category']} 支出 {f(top_cat['amount']):,.2f} 元，占外部支出 {f(top_cat['share']):.1f}%。"
    elif top_income:
        biggest = f"最大收入类别：{top_income['category']}"
        biggest_detail = f"{top_income['category']} 收入 {f(top_income['amount']):,.2f} 元。"
    else:
        biggest = "暂无足够的收支记录"
        biggest_detail = "当前输入没有可计入的收入或支出记录。"

    h = {
        "external_income": f(agg["external_income"]), "external_expense": f(agg["external_expense"]),
        "net_surplus": f(agg["net_surplus"]), "savings_rate": f(agg["savings_rate"]),
        "family_support": f(agg["family_support"]), "research_income": f(agg["research_income"]),
        "reimbursement": f(agg["reimbursement"]), "refund_total": f(agg["refund_total"]),
        "internal_transfer_total": f(agg["internal_total"]), "withdrawal_fee": f(agg["wd_fee"]),
        "bank_net_change": f(q2(boc_meta.get("credit", ZERO) - boc_meta.get("debit", ZERO))),
        "record_count": len(included),
        "income_row_count": len(inc_rows), "expense_row_count": len(exp_rows), "refund_row_count": len(ref_rows),
        "deduped_bank_rows": len([r for r in rows if r["source"] == "银行" and not r["include"]]),
        "disposable_income": f(q2(agg["external_income"] - agg["reimbursement"])),
        "disposable_surplus": f(q2(agg["external_income"] - agg["reimbursement"] - agg["external_expense"])),
        "disposable_note": "可支配口径 = 外部收入 − 报销回款；这是报告中的参考口径。",
        "biggest_finding": biggest, "biggest_finding_detail": biggest_detail,
    }

    bank_net = q2(boc_meta.get("credit", ZERO) - boc_meta.get("debit", ZERO))
    internal_net = q2(agg["wd_net"] + agg["cash_in"] - agg["hp_amt"] - agg["cash_out"])
    bank_external_net = q2(bank_net - internal_net)
    cash_net = q2(agg["cash_out"] - agg["cash_in"])
    observed = q2(bank_net + cash_net)
    residual = q2(agg["net_surplus"] - observed)
    bank_unique_net = q2(-sum(r["signed"] for r in rows if r["source"] == "银行" and r["include"] and r["flow"] in ("支出", "退款")))
    bank_refunds = q2(sum(r["amount"] for r in rows if r["source"] == "银行" and r["flow"] == "退款"))
    bank_unique_gross = q2(bank_unique_net + bank_refunds)
    bank_external_income = q2(sum(r["signed"] for r in rows if r["source"] == "银行" and r["include"] and r["flow"] == "收入"))

    for m in (wx_meta, ali_meta, boc_meta):
        for k in list(m.keys()):
            if isinstance(m[k], Decimal):
                m[k] = f(m[k])
    wx_cleaned_out = q2(-sum(r["signed"] for r in rows if r["source"] == "微信" and r["include"] and r["flow"] in ("支出", "退款")))
    ali_cleaned_out = q2(-sum(r["signed"] for r in rows if r["source"] == "支付宝" and r["include"] and r["flow"] in ("支出", "退款")))
    wx_meta["cleaned_inflow"] = f(q2(sum(r["signed"] for r in rows if r["source"] == "微信" and r["include"] and r["flow"] == "收入")))
    wx_meta["cleaned_outflow"] = f(wx_cleaned_out)
    ali_meta["cleaned_inflow"] = f(q2(sum(r["signed"] for r in rows if r["source"] == "支付宝" and r["include"] and r["flow"] == "收入")))
    ali_meta["cleaned_outflow"] = f(ali_cleaned_out)
    boc_meta["cleaned_inflow"] = f(bank_external_income)
    boc_meta["cleaned_outflow"] = f(bank_unique_net)

    unmatched = bank_info.get("unmatched_platform", [])
    unmatched_amt = q2(sum(Decimal(str(x.get("amount", 0))) for x in unmatched))
    internal_bridge = {
        "wechat_withdrawal": {
            "count": len([r for r in rows if r["source"] == "微信" and r["flow"] == "内部" and r["subcategory"] == "零钱提现"]),
            "gross": f(agg["wd_gross"]), "net": f(agg["wd_net"]), "fee": f(agg["wd_fee"]),
        },
        "alipay_huabei_repayment": {
            "count": len([r for r in rows if r["source"] == "支付宝" and r["flow"] == "内部" and r["subcategory"] == "花呗还款"]),
            "amount": f(agg["hp_amt"]),
        },
        "bank_duplicate_payments": {"count": agg["dup_count"], "amount": f(agg["dup_amt"])},
        "cash": {"withdraw": f(agg["cash_out"]), "deposit": f(agg["cash_in"])},
    }
    bank_records = boc_meta.get("records", 0) or 0
    if bank_records == 1:
        balance_check = {
            "status": "not_applicable",
            "ok": None,
            "detail": "银行流水仅 1 行，无法比较相邻余额；银行余额连续性校验未执行。",
        }
    elif bank_records > 1:
        balance_check = {
            "status": "passed" if bank_balance_mismatches == 0 else "failed",
            "ok": bank_balance_mismatches == 0,
            "detail": f"银行流水 {bank_records} 行；余额连续性未通过 {bank_balance_mismatches} 行。",
        }
    else:
        balance_check = {
            "status": "not_applicable",
            "ok": None,
            "detail": "未提供银行流水；银行对账（余额连续性校验）未执行。",
        }
    rec = {
        "bank_rows": bank_records, "bank_debit": f(q2(boc_meta.get("debit", ZERO))),
        "bank_credit": f(q2(boc_meta.get("credit", ZERO))), "bank_net_change": f(bank_net),
        "matched_bank_to_alipay": {"count": bank_info["matched_alipay"]["count"], "amount": f(bank_info["matched_alipay"]["amount"]), "note": "按相同金额与时间窗口匹配的银行/平台重复支付。"},
        "matched_bank_to_wechat": {"count": bank_info["matched_wechat"]["count"], "amount": f(bank_info["matched_wechat"]["amount"])},
        "unmatched_bank": [],
        "unmatched_platform_card_payments": {"count": len(unmatched), "amount": f(unmatched_amt), "note": "平台侧显示为银行卡支付，但银行流水未找到唯一匹配项。"},
        "balance_check": balance_check,
        "external_net": f(agg["net_surplus"]), "bank_external_net": f(bank_external_net),
        "bank_unique_gross": f(bank_unique_gross), "bank_unique_net": f(bank_unique_net), "bank_refunds": f(bank_refunds),
        "platform_refund_duplicate": {"count": bank_info["bank_weights"]["platform_refund_dup"][1], "amount": f(agg["platform_ref_dup"])},
        "internal_net": f(internal_net), "observed_change": f(observed), "residual": f(residual),
        "wechat_wallet_net": f(ZERO), "cash_net": f(cash_net), "internal_bridge": internal_bridge,
        "partial_matches": bank_info.get("partial_matches", []), "balance_mismatches": bank_balance_mismatches,
        "sensitivity": {"old_caliber_external_expense": f(agg["external_expense"]), "old_caliber_net_surplus": f(agg["net_surplus"]), "note": "未计算替代口径。"},
    }

    quality = []
    if bank_records == 1:
        quality.append({"issue": "银行流水余额连续性校验", "impact": balance_check["detail"],
                        "handling": "保留该笔交易；需至少两行相邻流水才能校验。"})
    elif bank_records > 1:
        quality.append({"issue": "银行流水余额连续性校验", "impact": f"发现 {bank_balance_mismatches} 行余额不连续。", "handling": "不连续仅记录，不修改原始银行流水。"})
    else:
        quality.append({"issue": "未包含银行流水", "impact": "未提供银行流水；银行对账（余额连续性校验）未执行，当前报告仅统计微信支付与支付宝账单。", "handling": "如需银行侧核对，提供银行流水 PDF 或 --bank-json。"})
    quality.append({"issue": "平台原始分类与统一分类不同", "impact": "部分类别由关键词与商品说明推断。", "handling": "transactions.csv 同时保留 raw_category 与最终分类，可在人工复核后调整。"})
    quality.append({"issue": "内部流转与退款", "impact": "平台汇总口径可能与净收支不同。", "handling": "退款冲减原支出；提现、还款、取现、存现列为内部流转，不计入外部收入/支出。"})
    if not bank_info.get("matched_alipay", {}).get("count") and boc_meta.get("records", 0):
        quality.append({"issue": "银行与平台匹配有限", "impact": "部分平台卡支付可能未匹配到银行流水。", "handling": "请核对 reconciliation.unmatched_platform_card_payments。"})

    insights = []
    if top_cat:
        insights.append({"title": f"{top_cat['category']} 是当前最大支出类别", "detail": f"金额 {f(top_cat['amount']):,.2f} 元，占外部支出 {f(top_cat['share']):.1f}%。", "evidence": "expense_categories[0]"})
    if agg["monthly"]:
        m_big = max(agg["monthly"], key=lambda m: m["expense"])
        if m_big["expense"] > 0:
            insights.append({"title": "最高支出月份", "detail": f"{m_big['month']} 支出 {f(m_big['expense']):,.2f} 元。", "evidence": "monthly"})
    if agg["subscriptions"]:
        names = "、".join(x["name"] for x in agg["subscriptions"][:3])
        insights.append({"title": "识别到周期性/订阅类支出", "detail": f"共 {len(agg['subscriptions'])} 类，合计 {f(agg['subs_total']):,.2f} 元；主要包括 {names}。", "evidence": "subscriptions"})
    if f(agg["refund_total"]) > 0:
        insights.append({"title": "退款已冲减支出", "detail": f"退款合计 {f(agg['refund_total']):,.2f} 元；退款行按原交易月份与分类冲减。", "evidence": "refund_total"})

    summary = {
        "meta": {
            "generated_at": datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
            "is_mock": bool(getattr(args, "demo", False)),
            "period": period,
            "profile": {"name": "用户", "bank_card": ""},
            "sources": [wx_meta, ali_meta] + ([] if boc_meta.get("skipped") else [boc_meta]),
            "special_cases": [],
        },
        "headline": h,
        "income_breakdown": agg["income_breakdown"], "monthly": agg["monthly"],
        "income_categories": agg["income_categories"], "expense_categories": agg["expense_categories"],
        "top_merchants": agg["top_merchants"], "campus_vs_offcampus": agg["campus"],
        "large_expenses": agg["large_expenses"], "subscriptions": agg["subscriptions"],
        "internal_flows": {**internal_bridge, "platform_refund_duplicate": {"count": bank_info["bank_weights"]["platform_refund_dup"][1], "amount": f(agg["platform_ref_dup"])}},
        "reconciliation": rec,
        "balance_bridge": {
            "external_net": f(agg["net_surplus"]), "bank_external_net": f(bank_external_net),
            "non_bank_external_net": f(q2(agg["net_surplus"] - bank_external_net)),
            "internal_net": f(internal_net), "bank_net_change": f(bank_net),
            "wechat_wallet_net": f(ZERO), "cash_net": f(cash_net),
            "observed_change": f(observed), "residual": f(residual),
            "note": "外部净额 = 银行侧外部净额 + 非银行渠道外部净额；银行净变动 = 银行侧外部净额 + 内部净额。",
        },
        "quality": quality, "insights": insights, "sensitivity": rec["sensitivity"], "_bank_raw": bank_raw,
    }
    return summary



def render_notes(summary, rows, args, bank_balance_mismatches):
    h = summary["headline"]; meta = summary["meta"]; rec = summary["reconciliation"]
    lines = []
    lines.append("# 收支分析整理 —— 构建说明（build_notes）\n")
    if meta.get("is_mock"):
        lines.append("> **MOCK 示例数据**：全部交易为虚构合成数据，仅用于功能演示，不代表真实账单结论。\n")
    lines.append(f"生成时间：{meta['generated_at']}。\n")
    lines.append("## 1. 数据来源\n")
    for s in meta["sources"]:
        lines.append(f"- **{s.get('name', s.get('id', ''))}**：文件 `{s.get('file', '') or '未提供'}`，原始记录 {s.get('records', 0)} 条。")
    lines.append("")
    lines.append("## 2. 关键数字\n")
    lines.append(f"- 外部收入：**{h['external_income']:.2f}** 元；外部支出：**{h['external_expense']:.2f}** 元；净结余：**{h['net_surplus']:.2f}** 元；储蓄率：**{h['savings_rate']:.2f}%**。")
    lines.append(f"- 纳入统计的交易：{h['record_count']} 行（收入 {h['income_row_count']}、支出 {h['expense_row_count']}、退款 {h['refund_row_count']}）。")
    lines.append("")
    lines.append("## 3. 口径说明\n")
    lines.append("- 收入与支出只统计外部资金流动；微信零钱提现、花呗/信用还款、ATM 取现与存现列为内部流转。")
    lines.append("- 退款按原交易匹配并冲减支出，不计为收入；匹配不到原交易时按退款自身说明分类。")
    lines.append("- 银行侧与平台侧重复的卡支付只保留平台侧；平台退款在银行侧再次出现时不重复冲减。")
    lines.append("- 分类由关键词和平台原始分类共同判断；原始字段与最终字段都保留在 `transactions.csv`。")
    lines.append("")
    lines.append("## 4. 对账摘要\n")
    balance_check = rec["balance_check"]
    if balance_check["status"] == "not_applicable":
        lines.append(f"- {balance_check['detail']}")
    else:
        lines.append(f"- 银行余额连续性校验：{'通过' if balance_check['ok'] else '未通过'}（{balance_check['detail']}）")
    if rec["bank_rows"]:
        lines.append(f"- 银行记录 {rec['bank_rows']} 条；借方 {rec['bank_debit']:.2f}，贷方 {rec['bank_credit']:.2f}。")
        lines.append(f"- 匹配到平台的银行支付：支付宝 {rec['matched_bank_to_alipay']['count']} 笔，微信 {rec['matched_bank_to_wechat']['count']} 笔。")
        lines.append(f"- 内部流转净额 {rec['internal_net']:.2f}；未观测净头寸差异 {rec['residual']:.2f}。")
    lines.append("")
    lines.append("## 5. 数据质量与未决项\n")
    for q in summary.get("quality", []):
        lines.append(f"- **{q.get('issue', '')}**：{q.get('impact', '')} {q.get('handling', '')}")
    lines.append("")
    lines.append("## 6. 复现\n")
    lines.append("```bash")
    lines.append("python3 skills/income-expense-analyst/scripts/finance_analyzer.py \\")
    lines.append("  --wechat <微信账单.xlsx> --alipay <支付宝明细.csv> \\")
    lines.append("  [--bank <银行流水.pdf> --password <PDF密码>] --out-dir <输出目录>")
    lines.append("python3 skills/income-expense-analyst/assets/render_report.py --summary <输出目录>/summary.json --out-dir <报告目录>")
    lines.append("```")
    lines.append("")
    return "\n".join(lines)



def main():
    ap = argparse.ArgumentParser(description="收支分析整理：解析微信/支付宝/银行流水，去重、分类、对账并生成账本与 summary。")
    ap.add_argument("--wechat", required=True, help="微信支付账单 .xlsx")
    ap.add_argument("--alipay", required=True, help="支付宝交易明细 .csv")
    ap.add_argument("--bank", default="", help="银行流水 PDF（可选，需配合 --password）")
    ap.add_argument("--bank-json", default="", help="已解析的银行流水 JSON（调试/复核用；与 --bank 二选一）")
    ap.add_argument("--password", default="", help="银行 PDF 密码（如加密）")
    ap.add_argument("--skip-bank", action="store_true", help="不解析银行流水（仅微信+支付宝）")
    ap.add_argument("--demo", action="store_true", help="合成演示数据标记：写入 meta.is_mock=true（仅用于仓库虚构样例）")
    ap.add_argument("--out-dir", default="work/output", help="输出目录")
    args = ap.parse_args()
    out = Path(args.out_dir); out.mkdir(parents=True, exist_ok=True)
    cwd = Path.cwd()
    wx_path = (cwd / args.wechat) if not Path(args.wechat).is_absolute() else Path(args.wechat)
    ali_path = (cwd / args.alipay) if not Path(args.alipay).is_absolute() else Path(args.alipay)
    bank_path = (cwd / args.bank) if args.bank and not Path(args.bank).is_absolute() else Path(args.bank)
    bank_json = (cwd / args.bank_json) if args.bank_json and not Path(args.bank_json).is_absolute() else (Path(args.bank_json) if args.bank_json else None)
    print("[finance_analyzer] 解析微信…", flush=True)
    wx_rows, wx_meta, withdrawals = parse_wechat(wx_path)
    print(f"  微信 {wx_meta['records']} 行；收入 {wx_meta['inflow']} / 支出 {wx_meta['outflow']} / 中性 {wx_meta['neutral']} / 退款 {wx_meta['refunds']}", flush=True)
    print("[finance_analyzer] 解析支付宝…", flush=True)
    ali_rows, ali_meta, repayments, failed, matched_refund_total = parse_alipay(ali_path)
    print(f"  支付宝 {ali_meta['records']} 行；支出明细 {ali_meta['outflow_raw']} / 净支出 {ali_meta['outflow_net']} / 退款 {ali_meta['refunds']} / 失败还款 {ali_meta['failed_repayments']}", flush=True)
    print("[finance_analyzer] 解析银行…", flush=True)
    bank_raw, boc_meta = load_bank(bank_path, bank_json, args.password or None, args.skip_bank)
    if bank_raw:
        print(f"  银行 {boc_meta['records']} 行；借 {boc_meta['debit']} / 贷 {boc_meta['credit']} / 余额不连续 {boc_meta.get('balance_mismatches',0)}", flush=True)
    print("[finance_analyzer] 匹配与分类…", flush=True)
    bank_rows, bank_info = process_bank(bank_raw, wx_rows, ali_rows, withdrawals, repayments)
    # 提现手续费（银行到账净额 vs 微信 gross）
    wd_gross = q2(sum(r["amount"] for r in wx_rows if r["flow"] == "内部" and r["subcategory"] == "零钱提现"))
    wd_net = q2(sum(r["amount"] for r in bank_rows if r["flow"] == "内部" and r["subcategory"] == "微信零钱提现到账"))
    fee = q2(wd_gross - wd_net) if wd_net > 0 else q2(wd_gross - sum(q2(r["amount"] / Decimal("1.001")) for r in withdrawals))
    if fee > 0:
        last_dt = max((r["dt"] for r in withdrawals), default=datetime.now())
        wx_rows.append(make_row("微信", last_dt, "支出", fee, "金融服务", "提现手续费", "财付通",
                                f"微信零钱提现手续费（{len(withdrawals)} 笔，0.1%）", "零钱", "零钱提现", "",
                                include=True, note="微信提现手续费：微信 gross 与银行到账差额；平台支出汇总未包含"))
    rows = wx_rows + ali_rows + bank_rows
    rows.sort(key=lambda r: r["time"])
    agg = build_aggregates(rows, wx_meta, ali_meta, boc_meta, bank_info, matched_refund_total, withdrawals)
    summary = build_summary(rows, wx_meta, ali_meta, boc_meta, bank_info, agg, bank_raw, boc_meta.get("balance_mismatches", 0), args)
    write_excel(out / "ledger.xlsx", rows, agg, summary)
    write_csv(out / "transactions.csv", rows)
    summary_public = {k: v for k, v in summary.items() if k != "_bank_raw"}
    (out / "summary.json").write_text(
        json.dumps(summary_public, ensure_ascii=False, indent=2,
                   default=lambda o: float(q2(o)) if isinstance(o, Decimal) else str(o)),
        encoding="utf-8",
    )
    (out / "build_notes.md").write_text(render_notes(summary, rows, args, boc_meta.get("balance_mismatches", 0)), encoding="utf-8")
    print(f"[finance_analyzer] 完成：外部收入 {summary['headline']['external_income']} / 外部支出 {summary['headline']['external_expense']} / 净结余 {summary['headline']['net_surplus']} / 储蓄率 {summary['headline']['savings_rate']}%", flush=True)
    print(f"[finance_analyzer] 输出：{out/'ledger.xlsx'}、{out/'summary.json'}、{out/'transactions.csv'}、{out/'build_notes.md'}", flush=True)


if __name__ == "__main__":
    main()
