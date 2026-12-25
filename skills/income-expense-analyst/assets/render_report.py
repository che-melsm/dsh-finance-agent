#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""收支分析报告渲染器（render_report.py）

读取 finance_analyzer 产出的 ``summary.json``，生成：

1. 自包含 HTML 报告：内联 CSS + Python 生成的纯 SVG 图表，无外网/CDN/第三方 JS；
2. 内容一致的 Markdown 报告（表格 + 文字，可独立阅读）。

设计要点
--------
* 只依赖 Python 3.12 标准库（无需 openpyxl / pypdf / pandas）。
* 所有报告数字均来自 ``summary.json``；模板不含任何真实数据。
* 核心键必需、扩展键可选：字段缺失、空数组、零除均有兜底，并在报告顶部提示。
* 渲染后自动做一致性校验（月度/分类/来源拆解/储蓄率/银行净变动），差异会被标出。
* 隐私：姓名与银行卡号脱敏；输出后再做一次完整卡号/姓名替换兜底。

用法
----
    python3 render_report.py --summary analysis/data/summary.json --out-dir analysis/report
    python3 render_report.py --summary analysis/report/mock/mock_summary.json \\
        --out-dir analysis/report/mock --basename mock_report --demo

默认输出 ``收支分析报告_<年份>.html`` 与 ``收支分析报告_<年份>.md``。
"""
from __future__ import annotations

import argparse
import html
import json
import math
import re
import shlex
import sys
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, ROUND_UP
from pathlib import Path
from typing import Any, Iterable, Optional, Sequence

VERSION = "1.0.0"
TOL = Decimal("0.01")
PCT_TOL = Decimal("0.5")
SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_TEMPLATE = SCRIPT_DIR / "report_template.html"
DEFAULT_SUMMARY = "analysis/data/summary.json"
DEFAULT_OUT_DIR = "analysis/report"
PLACEHOLDER_RE = re.compile(r"\{\{([A-Z0-9_]+)\}\}")

C_INCOME = "#0f766e"
C_EXPENSE = "#c2410c"
C_NET = "#1d4e89"
C_GOLD = "#9a6208"
C_GRID = "#e9e4d8"
C_BASELINE = "#cfc8b8"
C_AXIS = "#5b6570"
C_TEXT = "#33404b"
C_MUTED = "#8a919b"

# ---------------------------------------------------------------------------
# 基础工具：数值、格式化、转义
# ---------------------------------------------------------------------------


def e(value: Any) -> str:
    """HTML escape（含引号）。"""
    return html.escape("" if value is None else str(value), quote=True)


def md(value: Any) -> str:
    """Markdown 行内/表格单元转义（转义星号，避免脱敏卡号/姓名中的 * 触发强调）。"""
    s = "" if value is None else str(value)
    s = s.replace("\\", "\\\\").replace("|", "\\|").replace("*", "\\*")
    s = s.replace("\r\n", " ").replace("\n", " ").replace("\r", " ")
    return s


def to_dec(value: Any) -> Optional[Decimal]:
    """宽松解析为 Decimal；无法解析（None/NaN/空串）返回 None。"""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value if value.is_finite() else None
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            return None
        return Decimal(str(value))
    if isinstance(value, str):
        s = value.strip().replace(",", "").replace("，", "")
        for token in ("¥", "￥", "元", " ", "\u3000"):
            s = s.replace(token, "")
        if not s or s.lower() in {"nan", "none", "null", "-", "—", "--", "n/a"}:
            return None
        pct = s.endswith("%")
        if pct:
            s = s[:-1]
        try:
            d = Decimal(s)
        except InvalidOperation:
            return None
        return d / Decimal(100) if pct else d
    return None


def D(value: Any, default: str = "0") -> Decimal:
    d = to_dec(value)
    return Decimal(default) if d is None else d


def opt_dec(value: Any) -> Optional[Decimal]:
    """保留“缺失”语义的 Decimal（四舍五入到分）。"""
    d = to_dec(value)
    return q2(d) if d is not None else None


def opt_int(value: Any) -> Optional[int]:
    d = to_dec(value)
    if d is None:
        return None
    try:
        return int(d)
    except (ValueError, OverflowError):
        return None


def to_int(value: Any, default: int = 0) -> int:
    v = opt_int(value)
    return default if v is None else v


def q2(value: Any) -> Decimal:
    return D(value).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def fmt_money(value: Any, signed: bool = False) -> str:
    d = q2(value)
    sign = "+" if signed and d > 0 else ""
    return f"{sign}{d:,.2f}"


def fmt_yuan(value: Any, signed: bool = False) -> str:
    d = q2(value)
    if d < 0:
        return f"-¥{abs(d):,.2f}"
    if signed and d > 0:
        return f"+¥{d:,.2f}"
    return f"¥{d:,.2f}"


def fmt_pct(value: Optional[Decimal], digits: int = 1, signed: bool = False) -> str:
    if value is None:
        return "—"
    quant = Decimal(1).scaleb(-digits) if digits > 0 else Decimal("1")
    v = value.quantize(quant, rounding=ROUND_HALF_UP)
    sign = "+" if signed and v > 0 else ""
    return f"{sign}{v:,.{digits}f}%"


def fmt_count(value: Any) -> str:
    d = D(value)
    if d == d.to_integral_value():
        return f"{int(d):,}"
    return f"{d:,.2f}"


def fmt_count_opt(value: Optional[int], unit: str = "") -> str:
    if value is None:
        return "—"
    return f"{value:,}{unit}"


def count_amount(count: Optional[int], amount: Optional[Decimal]) -> str:
    parts = []
    if count is not None:
        parts.append(f"{count:,} 笔")
    if amount is not None:
        parts.append(fmt_yuan(amount))
    return "、".join(parts) if parts else "—"


def as_dict(value: Any) -> dict:
    return value if isinstance(value, dict) else {}


def as_list(value: Any) -> list:
    return value if isinstance(value, list) else []


def as_str(value: Any, default: str = "") -> str:
    if value is None:
        return default
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, (int, float, Decimal)):
        return str(value)
    return default


GENERIC_PROFILE_NAMES = {
    "用户", "匿名", "本人", "账户", "个人", "客户", "昵称", "未提供", "示例", "示例用户", "测试",
}


def mask_name(name: Any) -> str:
    s = as_str(name)
    if not s:
        return "未提供"
    if "*" in s or s in GENERIC_PROFILE_NAMES:
        return s
    if len(s) == 1:
        return s + "*"
    return s[0] + "**"


def mask_card(card: Any) -> str:
    s = as_str(card)
    if not s:
        return "未提供"
    if "*" in s:
        return s
    digits = re.sub(r"\D", "", s)
    if len(digits) <= 4:
        return "**** " + digits if digits else "未提供"
    return "**** **** **** " + digits[-4:]


class Rich:
    """同时累积 HTML 与 Markdown 两套行内文本，保证两种输出内容一致。"""

    __slots__ = ("h_parts", "m_parts")

    def __init__(self) -> None:
        self.h_parts: list[str] = []
        self.m_parts: list[str] = []

    def t(self, text: Any) -> "Rich":
        s = "" if text is None else str(text)
        self.h_parts.append(e(s))
        self.m_parts.append(md(s))
        return self

    def b(self, text: Any) -> "Rich":
        s = "" if text is None else str(text)
        self.h_parts.append(f"<strong>{e(s)}</strong>")
        self.m_parts.append(f"**{md(s)}**")
        return self

    def code(self, text: Any) -> "Rich":
        s = "" if text is None else str(text)
        self.h_parts.append(f"<code>{e(s)}</code>")
        self.m_parts.append(f"`{md(s)}`")
        return self

    def raw(self, html_str: str, md_str: str) -> "Rich":
        self.h_parts.append(html_str)
        self.m_parts.append(md_str)
        return self

    def empty(self) -> bool:
        return not self.h_parts and not self.m_parts

    def done(self) -> tuple[str, str]:
        return ("".join(self.h_parts), "".join(self.m_parts))


# ---------------------------------------------------------------------------
# 表格模型：同一份表数据同时渲染 HTML / Markdown
# ---------------------------------------------------------------------------


class Cell:
    __slots__ = ("h", "m", "num", "cls")

    def __init__(self, h: str, m: Optional[str] = None, num: bool = False, cls: str = "") -> None:
        self.h = h
        self.m = h if m is None else m
        self.num = num
        self.cls = cls


def tc(text: Any, num: bool = False, cls: str = "") -> Cell:
    s = "" if text is None else str(text)
    return Cell(e(s), md(s), num, cls)


def hc(html_str: str, md_str: str, num: bool = False, cls: str = "") -> Cell:
    return Cell(html_str, md_str, num, cls)


def weak(text: Any, cls: str = "muted") -> Cell:
    s = "" if text is None else str(text)
    return Cell(f'<span class="{cls}">{e(s)}</span>', md(s), False, cls)


def money_cell(value: Any, signed: bool = False, cls: str = "") -> Cell:
    s = fmt_money(value, signed=signed)
    return Cell(e(s), md(s), True, cls)


def yuan_cell(value: Any, signed: bool = False, cls: str = "") -> Cell:
    s = fmt_yuan(value, signed=signed)
    return Cell(e(s), md(s), True, cls)


def pct_cell(value: Optional[Decimal], digits: int = 1, signed: bool = False, cls: str = "") -> Cell:
    s = fmt_pct(value, digits=digits, signed=signed)
    return Cell(e(s), md(s), True, cls)


def count_cell(value: Optional[int], unit: str = "", cls: str = "") -> Cell:
    s = fmt_count_opt(value, unit)
    return Cell(e(s), md(s), True, cls)


def dash_cell(cls: str = "") -> Cell:
    return Cell("—", "—", False, cls)


def strong_text(text: Any) -> Cell:
    s = "" if text is None else str(text)
    return Cell(f"<strong>{e(s)}</strong>", f"**{md(s)}**")


def strong_money(value: Any, signed: bool = False) -> Cell:
    s = fmt_money(value, signed=signed)
    return Cell(f"<strong>{e(s)}</strong>", f"**{md(s)}**", True)


def strong_pct(value: Optional[Decimal], digits: int = 1) -> Cell:
    s = fmt_pct(value, digits=digits)
    return Cell(f"<strong>{e(s)}</strong>", f"**{md(s)}**", True)


def strong_count(value: Optional[int], unit: str = "") -> Cell:
    s = fmt_count_opt(value, unit)
    return Cell(f"<strong>{e(s)}</strong>", f"**{md(s)}**", True)


def make_table(
    headers: Sequence[tuple[str, bool]],
    rows: Sequence[Sequence[Cell]],
    footer: Optional[Sequence[Cell]] = None,
    cls: str = "t-mid",
) -> dict:
    return {"headers": list(headers), "rows": [list(r) for r in rows], "footer": list(footer) if footer else None, "cls": cls}


def render_html_table(spec: dict) -> str:
    parts = [f'<div class="table-wrap"><table class="{spec.get("cls", "t-mid")}">']
    parts.append("<thead><tr>")
    for label, num in spec["headers"]:
        parts.append(f'<th class="num">{e(label)}</th>' if num else f"<th>{e(label)}</th>")
    parts.append("</tr></thead><tbody>")
    for row in spec["rows"]:
        tds = []
        for c in row:
            classes = " ".join(x for x in [("num" if c.num else ""), c.cls] if x)
            tds.append(f'<td class="{classes}">{c.h}</td>' if classes else f"<td>{c.h}</td>")
        parts.append("<tr>" + "".join(tds) + "</tr>")
    parts.append("</tbody>")
    footer = spec.get("footer")
    if footer:
        parts.append("<tfoot><tr>")
        for c in footer:
            classes = " ".join(x for x in [("num" if c.num else ""), c.cls] if x)
            parts.append(f'<td class="{classes}">{c.h}</td>' if classes else f"<td>{c.h}</td>")
        parts.append("</tr></tfoot>")
    parts.append("</table></div>")
    return "\n".join(parts)


def render_md_table(spec: dict) -> str:
    headers = spec["headers"]
    lines = ["| " + " | ".join(md(label) for label, _ in headers) + " |"]
    lines.append("| " + " | ".join("---:" if num else "---" for _, num in headers) + " |")
    for row in spec["rows"]:
        lines.append("| " + " | ".join(c.m.replace("\n", " ") for c in row) + " |")
    if spec.get("footer"):
        lines.append("| " + " | ".join(c.m.replace("\n", " ") for c in spec["footer"]) + " |")
    return "\n".join(lines)


def html_table_or_empty(spec: Optional[dict], empty_msg: str) -> str:
    if not spec or not spec.get("rows"):
        return f'<div class="empty">{e(empty_msg)}</div>'
    return render_html_table(spec)


def md_table_or_empty(spec: Optional[dict], empty_msg: str) -> str:
    if not spec or not spec.get("rows"):
        return f"*{md(empty_msg)}*"
    return render_md_table(spec)


# ---------------------------------------------------------------------------
# 纯 SVG 图表（Python 生成，无 JS）
# ---------------------------------------------------------------------------


def nice_ceil(value: Decimal) -> Decimal:
    """把最大值向上取整为 1 / 2 / 2.5 / 5 / 10 × 10^n。"""
    if value <= 0:
        return Decimal("1")
    exp = value.adjusted()
    base = Decimal(1).scaleb(exp)
    frac = value / base
    for step in (Decimal("1"), Decimal("2"), Decimal("2.5"), Decimal("5"), Decimal("10")):
        if frac <= step:
            return step * base
    return Decimal("10") * base


def fmt_axis(value: Decimal, use_wan: bool) -> str:
    if value == 0:
        return "0"
    if use_wan:
        v = value / Decimal("10000")
        s = f"{v:f}"
        if "." in s:
            s = s.rstrip("0").rstrip(".")
        return s + "万"
    if value == value.to_integral_value():
        return f"{int(value):,}"
    s = f"{value.normalize():f}"
    return s


def bar_path(x: float, y: float, w: float, h: float, r: float = 3.0) -> str:
    """仅顶部圆角的柱子路径。"""
    if h <= 0 or w <= 0:
        return ""
    r = min(r, w / 2.0, h / 2.0)
    return (
        f"M{x:.2f},{y + h:.2f} L{x:.2f},{y + r:.2f} "
        f"Q{x:.2f},{y:.2f} {x + r:.2f},{y:.2f} "
        f"L{x + w - r:.2f},{y:.2f} Q{x + w:.2f},{y:.2f} {x + w:.2f},{y + r:.2f} "
        f"L{x + w:.2f},{y + h:.2f} Z"
    )


def month_label(month: str, multi_year: bool) -> str:
    s = as_str(month)
    if len(s) >= 7 and s[:4].isdigit() and s[5:7].isdigit():
        if multi_year:
            return f"{s[2:4]}/{s[5:7]}"
        return f"{int(s[5:7])}月"
    return s or "—"


def svg_monthly_chart(monthly: Sequence[dict]) -> str:
    """月度收入/支出分组柱状图。"""
    if not monthly:
        return '<div class="empty">摘要未提供月度数据，无法绘制月度趋势图。</div>'
    W, H = 840.0, 336.0
    left, right, top, bottom = 66.0, 20.0, 36.0, 44.0
    plot_w = W - left - right
    plot_h = H - top - bottom
    max_val = max([float(m["income"]) for m in monthly] + [float(m["expense"]) for m in monthly] + [0.0])
    if max_val <= 0:
        return '<div class="empty">月度收支金额均为 0，暂无可绘制数据。</div>'
    axis_max = nice_ceil(Decimal(str(max_val)))
    axis_f = float(axis_max)
    use_wan = axis_max >= Decimal("1000000")
    n = len(monthly)
    months = [as_str(m["month"]) for m in monthly]
    multi_year = len({mm[:4] for mm in months if len(mm) >= 7}) > 1
    rotate = n > 14
    if rotate:
        bottom = 58.0
        plot_h = H - top - bottom

    out: list[str] = []
    out.append(
        f'<svg class="chart-wide" viewBox="0 0 {W:.0f} {H:.0f}" role="img" '
        f'aria-label="月度收入与支出柱状图" preserveAspectRatio="xMidYMid meet">'
    )
    out.append("<title>月度收入与支出</title>")
    out.append(f'<text x="{left:.1f}" y="{top - 16:.1f}" font-size="11" fill="{C_MUTED}">单位：元</text>')

    # 网格与 Y 轴刻度（5 等分）
    ticks = 5
    for i in range(ticks + 1):
        val = axis_max * i / ticks
        y = top + plot_h - plot_h * i / ticks
        stroke = C_BASELINE if i == 0 else C_GRID
        width = "1.2" if i == 0 else "1"
        out.append(
            f'<line x1="{left:.1f}" y1="{y:.1f}" x2="{W - right:.1f}" y2="{y:.1f}" '
            f'stroke="{stroke}" stroke-width="{width}"/>'
        )
        out.append(
            f'<text x="{left - 9:.1f}" y="{y + 4:.1f}" text-anchor="end" font-size="11" fill="{C_AXIS}">'
            f'{e(fmt_axis(val, use_wan))}</text>'
        )

    group_w = plot_w / n
    bar_w = min(22.0, max(9.0, group_w * 0.28))
    gap = min(6.0, bar_w * 0.35)
    for i, m in enumerate(monthly):
        center = left + group_w * (i + 0.5)
        x_inc = center - bar_w - gap / 2.0
        x_exp = center + gap / 2.0
        inc = max(float(m["income"]), 0.0)
        exp = max(float(m["expense"]), 0.0)
        for x, val, color, label in (
            (x_inc, inc, C_INCOME, "收入"),
            (x_exp, exp, C_EXPENSE, "支出"),
        ):
            if val <= 0:
                continue
            h = plot_h * val / axis_f
            if h < 2.0:
                h = 2.0
            y = top + plot_h - h
            path = bar_path(x, y, bar_w, h)
            title = f"{m['month']} {label} {fmt_yuan(val)}"
            out.append(f'<path d="{path}" fill="{color}"><title>{e(title)}</title></path>')
        # 月份标签
        label = month_label(m["month"], multi_year)
        lx = center
        ly = top + plot_h + 19
        if rotate:
            out.append(
                f'<text x="{lx:.1f}" y="{ly:.1f}" text-anchor="end" font-size="11" fill="{C_AXIS}" '
                f'transform="rotate(-42 {lx:.1f} {ly:.1f})">{e(label)}</text>'
            )
        else:
            out.append(
                f'<text x="{lx:.1f}" y="{ly:.1f}" text-anchor="middle" font-size="11.5" fill="{C_AXIS}">{e(label)}</text>'
            )
    out.append("</svg>")
    return "".join(out)


def truncate_text(text: str, max_len: int = 11) -> str:
    s = as_str(text)
    if len(s) <= max_len:
        return s
    return s[: max_len - 1] + "…"


def svg_category_chart(
    rows: Sequence[dict],
    *,
    max_items: int = 10,
    merge_rest: bool = True,
    colors: Optional[Sequence[str]] = None,
    default_color: str = C_EXPENSE,
    rest_label: Optional[str] = None,
) -> tuple[str, Optional[str]]:
    """横向条形图。返回 (svg_or_empty, caption_or_None)。"""
    if not rows:
        return ('<div class="empty">暂无分类数据，无法绘制条形图。</div>', None)
    display: list[dict] = []
    caption: Optional[str] = None
    shown = list(rows[:max_items]) if merge_rest else list(rows)
    rest = list(rows[max_items:]) if merge_rest else []
    for idx, r in enumerate(shown):
        item = dict(r)
        item["_color"] = colors[idx] if colors and idx < len(colors) else default_color
        display.append(item)
    if rest:
        rest_amount = sum((r["amount"] for r in rest), Decimal("0"))
        rest_count = sum((r["count"] or 0) for r in rest)
        rest_share = sum((r.get("share_pct") or Decimal("0") for r in rest), Decimal("0"))
        display.append(
            {
                "category": rest_label or f"其余 {len(rest)} 类",
                "amount": rest_amount,
                "count": rest_count,
                "share_pct": rest_share,
                "_color": "#94a3b8",
            }
        )
        caption = (
            f"图表展示金额最高的 {max_items} 类，其余 {len(rest)} 类合并为「{rest_label or ('其余 ' + str(len(rest)) + ' 类')}」；"
            "完整分类见下表。"
        )
    max_amount = max((r["amount"] for r in display), default=Decimal("0"))
    if max_amount <= 0:
        return ('<div class="empty">分类金额均为 0，暂无可绘制数据。</div>', caption)
    W = 760.0
    label_x = 4.0
    bar_x0 = 158.0
    bar_area = 470.0
    amount_x = 638.0
    share_x = 756.0
    row_h = 31.0
    header_h = 22.0
    H = header_h + row_h * len(display) + 8.0
    max_f = float(max_amount)
    out: list[str] = []
    out.append(
        f'<svg class="chart-cat" viewBox="0 0 {W:.0f} {H:.0f}" role="img" '
        f'aria-label="分类金额横向条形图" preserveAspectRatio="xMidYMid meet">'
    )
    out.append("<title>分类金额排行</title>")
    out.append(f'<text x="{label_x:.1f}" y="13" font-size="11" fill="{C_MUTED}">分类</text>')
    out.append(f'<text x="{amount_x:.1f}" y="13" font-size="11" fill="{C_MUTED}">金额（元）</text>')
    out.append(f'<text x="{share_x:.1f}" y="13" text-anchor="end" font-size="11" fill="{C_MUTED}">占比</text>')
    for idx, r in enumerate(display):
        y0 = header_h + row_h * idx
        y_text = y0 + 20.0
        name = as_str(r["category"]) or "未命名"
        shown_name = truncate_text(name, 11)
        share = r.get("share_pct")
        share_txt = fmt_pct(share) if share is not None else "—"
        val_txt = fmt_money(r["amount"])
        tip = f"{name}：{fmt_yuan(r['amount'])}（{share_txt}）"
        if r.get("count") is not None:
            tip += f"，{fmt_count(r['count'])} 笔"
        color = r.get("_color") or default_color
        bar_w = bar_area * float(r["amount"]) / max_f if max_f > 0 else 0.0
        if r["amount"] > 0:
            bar_w = max(bar_w, 3.0)
        out.append(f"<g><title>{e(tip)}</title>")
        out.append(
            f'<text x="{label_x:.1f}" y="{y_text:.1f}" font-size="12.5" font-weight="600" fill="{C_TEXT}">'
            f'{e(shown_name)}</text>'
        )
        out.append(
            f'<rect x="{bar_x0:.1f}" y="{y0 + 9:.1f}" width="{bar_area:.1f}" height="13" rx="6.5" fill="#f0ece3"/>'
        )
        if bar_w > 0:
            out.append(
                f'<rect x="{bar_x0:.1f}" y="{y0 + 9:.1f}" width="{bar_w:.2f}" height="13" rx="{min(6.5, bar_w / 2):.2f}" fill="{color}"/>'
            )
        out.append(
            f'<text x="{amount_x:.1f}" y="{y_text:.1f}" font-size="12" fill="{C_TEXT}" '
            f'style="font-variant-numeric:tabular-nums">{e(val_txt)}</text>'
        )
        out.append(
            f'<text x="{share_x:.1f}" y="{y_text:.1f}" text-anchor="end" font-size="11.5" fill="{C_MUTED}" '
            f'style="font-variant-numeric:tabular-nums">{e(share_txt)}</text>'
        )
        out.append("</g>")
    out.append("</svg>")
    return ("".join(out), caption)


# ---------------------------------------------------------------------------
# 归一化：来源 / 头条 / 月度 / 分类 / 对账 / 扩展字段
# ---------------------------------------------------------------------------

SOURCE_DEFAULT_NAMES = {"wechat": "微信支付", "alipay": "支付宝", "boc": "中国银行借记卡"}
SOURCE_BADGES = {"wechat": "微信", "alipay": "支付宝", "boc": "银行"}
SOURCE_DEFAULT_NOTES = {
    "wechat": "退款冲减支出、不计收入；零钱提现属内部流转，不计收入；原始收入中的退款行已剔除。",
    "alipay": "退款冲减支出；不计收支中的还款失败完全不计；成功花呗还款属内部流转，不计支出。",
    "boc": "银行是资金清算层：与平台重复的卡支付只保留平台侧，仅银行唯一的外部收支并入总额。",
}
SOURCE_STAT_ORDER = {
    "wechat": ["inflow", "outflow", "neutral", "refunds", "net_expense", "cleaned_inflow", "cleaned_outflow"],
    "alipay": ["outflow_raw", "refunds", "outflow_net", "not_counted", "failed_repayments", "cleaned_inflow", "cleaned_outflow"],
    "boc": ["debit", "credit", "cleaned_inflow", "cleaned_outflow"],
}
SOURCE_STAT_LABELS = {
    "records": "记录数",
    "inflow": "原始收入",
    "outflow": "原始支出",
    "neutral": "中性 / 内部流转",
    "refunds": "退款（冲减）",
    "net_expense": "净支出（剔除退款）",
    "outflow_raw": "原始支出合计",
    "outflow_net": "净支出（剔除退款）",
    "not_counted": "不计收支合计",
    "failed_repayments": "其中：还款失败（不计）",
    "debit": "借方合计",
    "credit": "贷方合计",
    "cleaned_inflow": "计入报告收入",
    "cleaned_outflow": "计入报告支出",
}

AUTO_LIMITATIONS = [
    "平台交易时间与银行记账时间可能存在跨日或跨期差异，月度归属以各源原始时间为准。",
    "分类依赖交易对方与商品说明，少量语义模糊的交易可能归入「其他支出 / 待分类」。",
    "预算建议为基于本报告实际数据的测算，未考虑下一年度收入变化、价格波动与大额计划性支出。",
    "报销回款与科研劳务可能具有跨期或专项性质，不等同于稳定可支配收入。",
]
AUTO_BANK_LIMITATION = "银行净变动与外部净结余之间的差异受平台钱包余额、花呗额度、现金存取与跨期结算影响；摘要未提供期初/期末余额时无法逐分闭环。"
AUTO_NO_BANK_LIMITATION = "未提供银行流水，银行对账（余额连续性校验）未执行；本报告仅反映已提供的平台账单，不代表银行侧余额已验证或对账已通过。"
NO_BANK_BALANCE_DETAIL = "未提供银行流水；银行对账（余额连续性校验）未执行。"

SUBSCRIPTION_KEYWORDS = ("会员", "订阅", "续费", "网盘", "视频", "音乐", "自动续费", "VIP", "vip", "会员费")


def normalize_sources(meta: dict) -> list[dict]:
    out: list[dict] = []
    for i, item in enumerate(as_list(meta.get("sources"))):
        if not isinstance(item, dict):
            continue
        sid = as_str(item.get("id") or item.get("source")) or f"source{i + 1}"
        name = as_str(item.get("name")) or SOURCE_DEFAULT_NAMES.get(sid, sid)
        nums: dict[str, Decimal] = {}
        for k, v in item.items():
            if k in {"id", "name", "file", "notes"}:
                continue
            d = to_dec(v)
            if d is not None:
                nums[k] = q2(d)
        records = opt_int(item.get("records")) if "records" in item else None
        if records is None and "records" in nums:
            records = opt_int(nums.pop("records"))
        nums.pop("records", None)
        out.append(
            {
                "id": sid,
                "name": name,
                "file": as_str(item.get("file")),
                "records": records,
                "nums": nums,
                "notes": as_str(item.get("notes")),
            }
        )
    return out


def build_headline(h: dict, warnings: list[dict]) -> dict:
    hp = set(h.keys())
    if h and "external_income" not in h:
        warnings.append({"level": "warn", "text": "headline 缺少核心键 `external_income`，按 0 兜底。"})
    if h and "external_expense" not in h:
        warnings.append({"level": "warn", "text": "headline 缺少核心键 `external_expense`，按 0 兜底。"})
    inc = q2(D(h.get("external_income")))
    exp = q2(D(h.get("external_expense")))
    net_provided = opt_dec(h.get("net_surplus"))
    net = net_provided if net_provided is not None else (inc - exp)
    if h and net_provided is None:
        warnings.append({"level": "warn", "text": "headline 缺少 `net_surplus`，已按「外部收入 − 外部支出」重算。"})

    computed_sr: Optional[Decimal] = (net / inc * Decimal(100)) if inc > 0 else None
    raw_sr = to_dec(h.get("savings_rate"))
    sr_pct: Optional[Decimal] = None
    sr_provided: Optional[Decimal] = None
    if inc > 0:
        if raw_sr is not None:
            cand_pct = raw_sr
            cand_frac = raw_sr * Decimal(100)
            if computed_sr is not None and abs(cand_frac - computed_sr) < abs(cand_pct - computed_sr):
                sr_provided = cand_frac
            else:
                sr_provided = cand_pct
            sr_pct = sr_provided
            if computed_sr is not None and abs(sr_provided - computed_sr) > PCT_TOL:
                warnings.append(
                    {
                        "level": "warn",
                        "text": (
                            f"headline.savings_rate={raw_sr} 与「净结余 ÷ 外部收入」重算值 {fmt_pct(computed_sr, 2)} "
                            f"差异较大；报告按摘要值展示，并在一致性校验中标注。"
                        ),
                    }
                )
        else:
            sr_pct = computed_sr
            warnings.append({"level": "warn", "text": "headline 缺少 `savings_rate`，已按「净结余 ÷ 外部收入」重算展示。"})
    else:
        sr_pct = None
        if raw_sr is not None and raw_sr != 0:
            warnings.append({"level": "warn", "text": "外部收入为 0，储蓄率不适用；已忽略 headline.savings_rate 的展示。"})

    # 可支配视角（扩展字段）
    raw_disp = h.get("disposable_income") if h.get("disposable_income") is not None else h.get("disposable")
    disp_income: Optional[Decimal] = None
    disp_surplus: Optional[Decimal] = None
    disp_note = as_str(h.get("disposable_note"))
    if isinstance(raw_disp, dict):
        ddict = raw_disp
        dv = ddict.get("income") if ddict.get("income") is not None else ddict.get("amount")
        disp_income = opt_dec(dv)
        disp_surplus = opt_dec(ddict.get("surplus") if ddict.get("surplus") is not None else ddict.get("net"))
        disp_note = disp_note or as_str(ddict.get("note") or ddict.get("label"))
    elif raw_disp is not None:
        disp_income = opt_dec(raw_disp)
    ds_raw = h.get("disposable_surplus")
    if ds_raw is not None:
        disp_surplus = opt_dec(ds_raw)
    if disp_surplus is None and disp_income is not None:
        disp_surplus = q2(disp_income - exp)

    return {
        "external_income": inc,
        "external_expense": exp,
        "net_surplus": net,
        "net_provided": net_provided is not None,
        "savings_rate_pct": sr_pct,
        "savings_rate_provided": sr_provided,
        "savings_rate_computed": computed_sr,
        "savings_rate_raw": raw_sr,
        "family_support": q2(D(h.get("family_support"))),
        "research_income": q2(D(h.get("research_income"))),
        "reimbursement": q2(D(h.get("reimbursement"))),
        "refund_total": q2(D(h.get("refund_total"))),
        "internal_transfer_total": q2(D(h.get("internal_transfer_total"))),
        "withdrawal_fee": q2(D(h.get("withdrawal_fee"))),
        "bank_net_change": None,
        "record_count": opt_int(h.get("record_count")) if "record_count" in h else None,
        "deduped_bank_rows": opt_int(h.get("deduped_bank_rows")) if "deduped_bank_rows" in h else None,
        "disposable_income": disp_income,
        "disposable_surplus": disp_surplus,
        "disposable_note": disp_note,
        "present": hp,
    }


def normalize_monthly(raw: Any) -> list[dict]:
    out: list[dict] = []
    for item in as_list(raw):
        if not isinstance(item, dict):
            continue
        month = as_str(item.get("month") or item.get("ym") or item.get("date"))
        income = q2(D(item.get("income")))
        expense = q2(D(item.get("expense")))
        net_provided = opt_dec(item.get("net"))
        net = net_provided if net_provided is not None else (income - expense)
        out.append(
            {
                "month": month,
                "income": income,
                "expense": expense,
                "net": net,
                "family_support": q2(D(item.get("family_support"))),
                "research": q2(D(item.get("research"))),
                "reimbursement": q2(D(item.get("reimbursement"))),
            }
        )
    out.sort(key=lambda r: r["month"])
    return out


def assign_shares(items: list[dict], total_hint: Optional[Decimal]) -> list[dict]:
    total = q2(total_hint) if total_hint is not None else Decimal("0")
    if total <= 0:
        total = sum((x["amount"] for x in items), Decimal("0"))
    for x in items:
        x["share_pct"] = Decimal("0")
    if total <= 0 or not items:
        return items
    provided = [x.get("raw_share") for x in items if x.get("raw_share") is not None]
    pct_mode = any(r > Decimal("1.0001") for r in provided) if provided else False
    vals: list[Decimal] = []
    for x in items:
        r = x.get("raw_share")
        if r is None:
            vals.append(x["amount"] / total * Decimal(100))
        else:
            vals.append(r if pct_mode else r * Decimal(100))
    if provided and abs(sum(vals, Decimal("0")) - Decimal("100")) > Decimal("5"):
        vals = [x["amount"] / total * Decimal(100) for x in items]
    for x, v in zip(items, vals):
        x["share_pct"] = v
    return items


def normalize_categories(raw_items: Any, total_hint: Optional[Decimal]) -> list[dict]:
    items: list[dict] = []
    for item in as_list(raw_items):
        if isinstance(item, str):
            items.append(
                {
                    "category": item.strip() or "未命名",
                    "amount": Decimal("0"),
                    "count": None,
                    "raw_share": None,
                    "subcategories": [],
                    "share_pct": Decimal("0"),
                }
            )
            continue
        if not isinstance(item, dict):
            continue
        cat = as_str(item.get("category") or item.get("name") or item.get("label") or item.get("group")) or "未命名"
        amount = q2(D(item.get("amount") if "amount" in item else item.get("value")))
        count = opt_int(item.get("count")) if "count" in item else None
        subs: list[dict] = []
        for s in as_list(item.get("subcategories")):
            if isinstance(s, dict):
                sname = as_str(s.get("name") or s.get("category") or s.get("label"))
                if not sname:
                    continue
                subs.append(
                    {
                        "name": sname,
                        "amount": q2(D(s.get("amount"))),
                        "count": opt_int(s.get("count")) if "count" in s else None,
                    }
                )
            elif isinstance(s, str) and s.strip():
                subs.append({"name": s.strip(), "amount": Decimal("0"), "count": None})
        if any(sub["amount"] > 0 for sub in subs):
            subs.sort(key=lambda x: x["amount"], reverse=True)
        items.append(
            {
                "category": cat,
                "amount": amount,
                "count": count,
                "raw_share": to_dec(item.get("share")),
                "subcategories": subs,
                "share_pct": Decimal("0"),
            }
        )
    assign_shares(items, total_hint)
    return sorted(items, key=lambda x: x["amount"], reverse=True)


def normalize_breakdown(raw_val: Any, total_hint: Optional[Decimal]) -> list[dict]:
    src = raw_val
    if isinstance(src, dict):
        if isinstance(src.get("groups"), list):
            src = src["groups"]
        elif isinstance(src.get("items"), list):
            src = src["items"]
        else:
            conv = []
            for k, v in src.items():
                if isinstance(v, dict):
                    d = dict(v)
                    d.setdefault("group", k)
                    conv.append(d)
                else:
                    conv.append({"group": k, "amount": v})
            src = conv
    items: list[dict] = []
    for item in as_list(src):
        if not isinstance(item, dict):
            continue
        group = as_str(item.get("group") or item.get("category") or item.get("name") or item.get("label"))
        if not group:
            continue
        amount = q2(D(item.get("amount") if "amount" in item else item.get("value")))
        count = opt_int(item.get("count")) if "count" in item else None
        subs: list[dict] = []
        for s in as_list(item.get("items") or item.get("subcategories")):
            if isinstance(s, dict):
                sname = as_str(s.get("name") or s.get("label") or s.get("group") or s.get("category"))
                if not sname:
                    continue
                subs.append(
                    {
                        "name": sname,
                        "amount": q2(D(s.get("amount"))),
                        "count": opt_int(s.get("count")) if "count" in s else None,
                    }
                )
            elif isinstance(s, str) and s.strip():
                subs.append({"name": s.strip(), "amount": Decimal("0"), "count": None})
        items.append(
            {
                "category": group,
                "amount": amount,
                "count": count,
                "raw_share": to_dec(item.get("share")),
                "subcategories": subs,
                "share_pct": Decimal("0"),
            }
        )
    assign_shares(items, total_hint)
    return items


def normalize_campus(raw_val: Any) -> tuple[list[dict], str]:
    items: list[dict] = []
    note = ""
    if isinstance(raw_val, dict):
        note = as_str(raw_val.get("note"))
        has_named = any(k in raw_val for k in ("campus", "offcampus", "off_campus", "校内", "校外"))
        if has_named:
            mapping = [("campus", "校园内消费"), ("校内", "校园内消费"), ("offcampus", "校外消费"), ("off_campus", "校外消费"), ("校外", "校外消费")]
            seen: set[str] = set()
            for k, label in mapping:
                if k not in raw_val or k in seen:
                    continue
                seen.add(k)
                v = raw_val[k]
                if label in [it["category"] for it in items]:
                    continue
                if isinstance(v, dict):
                    items.append({"category": label, "amount": q2(D(v.get("amount"))), "count": opt_int(v.get("count")) if "count" in v else None, "share_pct": Decimal("0")})
                else:
                    items.append({"category": label, "amount": q2(D(v)), "count": None, "share_pct": Decimal("0")})
        else:
            for k, v in raw_val.items():
                if k == "note":
                    continue
                if isinstance(v, dict):
                    items.append({"category": as_str(v.get("name") or k) or k, "amount": q2(D(v.get("amount"))), "count": opt_int(v.get("count")) if "count" in v else None, "share_pct": Decimal("0")})
                elif to_dec(v) is not None:
                    items.append({"category": k, "amount": q2(D(v)), "count": None, "share_pct": Decimal("0")})
    elif isinstance(raw_val, list):
        for it in raw_val:
            if isinstance(it, dict):
                items.append(
                    {
                        "category": as_str(it.get("name") or it.get("category") or it.get("label")) or "未命名",
                        "amount": q2(D(it.get("amount"))),
                        "count": opt_int(it.get("count")) if "count" in it else None,
                        "share_pct": Decimal("0"),
                    }
                )
    total = sum((x["amount"] for x in items), Decimal("0"))
    assign_shares(items, total)
    return items, note


def normalize_merchants(raw_items: Any) -> list[dict]:
    out: list[dict] = []
    for item in as_list(raw_items):
        if not isinstance(item, dict):
            continue
        out.append(
            {
                "name": as_str(item.get("name") or item.get("merchant")) or "未命名商家",
                "amount": q2(D(item.get("amount"))),
                "count": opt_int(item.get("count")) if "count" in item else None,
                "category": as_str(item.get("category")),
            }
        )
    return sorted(out, key=lambda x: x["amount"], reverse=True)


def normalize_flows(raw_val: Any) -> dict:
    raw = as_dict(raw_val)
    present = bool(raw)

    def block(key: str, count_key: str = "count", amount_key: str = "amount") -> dict:
        d = as_dict(raw.get(key))
        return {
            "present": bool(d),
            "count": opt_int(d.get(count_key)) if count_key in d else None,
            "amount": opt_dec(d.get(amount_key)) if amount_key in d else None,
        }

    wd_raw = as_dict(raw.get("wechat_withdrawal"))
    wd = {
        "present": bool(wd_raw),
        "count": opt_int(wd_raw.get("count")) if "count" in wd_raw else None,
        "gross": opt_dec(wd_raw.get("gross")) if "gross" in wd_raw else None,
        "net": opt_dec(wd_raw.get("net")) if "net" in wd_raw else None,
        "fee": opt_dec(wd_raw.get("fee")) if "fee" in wd_raw else None,
    }
    huabei = block("alipay_huabei_repayment")
    dup = block("bank_duplicate_payments")
    known = {"wechat_withdrawal", "alipay_huabei_repayment", "bank_duplicate_payments"}
    extras: list[dict] = []
    for k, v in raw.items():
        if k in known or not isinstance(v, dict):
            continue
        c = opt_int(v.get("count")) if "count" in v else None
        a = opt_dec(v.get("amount")) if "amount" in v else None
        if c is not None or a is not None:
            extras.append({"key": k, "count": c, "amount": a})
    return {
        "present": present,
        "wechat_withdrawal": wd,
        "alipay_huabei_repayment": huabei,
        "bank_duplicate_payments": dup,
        "extras": extras,
    }


def normalize_recon(raw_val: Any, sources: list[dict]) -> dict:
    raw = as_dict(raw_val)
    present = bool(raw)
    boc = next((s for s in sources if s["id"] == "boc"), None)

    def pair(key: str) -> dict:
        d = as_dict(raw.get(key))
        return {
            "count": opt_int(d.get("count")) if "count" in d else None,
            "amount": opt_dec(d.get("amount")) if "amount" in d else None,
        }

    bank_rows = opt_int(raw.get("bank_rows")) if "bank_rows" in raw else None
    bank_debit = opt_dec(raw.get("bank_debit")) if "bank_debit" in raw else None
    bank_credit = opt_dec(raw.get("bank_credit")) if "bank_credit" in raw else None
    if boc:
        if bank_rows is None and boc["records"] is not None:
            bank_rows = boc["records"]
        if bank_debit is None:
            bank_debit = boc["nums"].get("debit")
        if bank_credit is None:
            bank_credit = boc["nums"].get("credit")

    unmatched: list[dict] = []
    for it in as_list(raw.get("unmatched_bank")):
        if isinstance(it, dict):
            unmatched.append(
                {
                    "date": as_str(it.get("date")),
                    "amount": q2(D(it.get("amount"))),
                    "name": as_str(it.get("name") or it.get("counterparty")),
                    "memo": as_str(it.get("memo") or it.get("note")),
                    "reason": as_str(it.get("reason")),
                }
            )
        elif isinstance(it, str) and it.strip():
            unmatched.append({"date": "", "amount": Decimal("0"), "name": it.strip(), "memo": "", "reason": ""})
    unmatched_total = sum((x["amount"] for x in unmatched), Decimal("0"))

    bank_covered = bool((bank_rows or 0) > 0 or (boc is not None and (boc.get("records") or 0) > 0))
    bc = as_dict(raw.get("balance_check"))
    raw_status = as_str(bc.get("status")).lower()
    ok_val = bc.get("ok")
    ok: Optional[bool] = ok_val if isinstance(ok_val, bool) else None
    detail = as_str(bc.get("detail"))
    if not bank_covered:
        # 没有银行流水时，零行/零差异不能视为校验通过；同时兼容旧摘要中的空泛 ok=true。
        status = "not_applicable"
        ok = None
        detail = NO_BANK_BALANCE_DETAIL
    elif bank_rows == 1:
        # 旧摘要可能把没有相邻行可比较的单笔流水标记为通过。
        status = "not_applicable"
        ok = None
        detail = "银行流水仅 1 行，无法比较相邻余额；银行余额连续性校验未执行。"
    elif raw_status in {"not_applicable", "skipped"}:
        status = "not_applicable"
        ok = None
        detail = detail or NO_BANK_BALANCE_DETAIL
    elif ok is True:
        status = "passed"
    elif ok is False:
        status = "failed"
    elif raw_status in {"passed", "failed"}:
        status = raw_status
        ok = raw_status == "passed"
    else:
        status = "unknown"
        detail = detail or "摘要未提供银行对账结论，无法判断银行余额连续性是否已校验。"

    return {
        "present": present,
        "bank_rows": bank_rows,
        "bank_debit": bank_debit,
        "bank_credit": bank_credit,
        "matched_bank_to_alipay": pair("matched_bank_to_alipay"),
        "matched_bank_to_wechat": pair("matched_bank_to_wechat"),
        "unmatched_bank": unmatched,
        "unmatched_total": unmatched_total,
        "unmatched_platform_card_payments": pair("unmatched_platform_card_payments"),
        "balance_check": {"status": status, "ok": ok, "detail": detail},
    }


def normalize_quality(raw_val: Any) -> list[dict]:
    out: list[dict] = []
    for it in as_list(raw_val):
        if isinstance(it, dict):
            issue = as_str(it.get("issue") or it.get("problem") or it.get("title"))
            impact = as_str(it.get("impact"))
            handling = as_str(it.get("handling") or it.get("resolution") or it.get("action"))
            if issue or impact or handling:
                out.append({"issue": issue, "impact": impact, "handling": handling})
        elif isinstance(it, str) and it.strip():
            out.append({"issue": it.strip(), "impact": "", "handling": ""})
    return out


def normalize_insights(raw_val: Any) -> list[dict]:
    out: list[dict] = []
    for it in as_list(raw_val):
        if isinstance(it, dict):
            title = as_str(it.get("title") or it.get("name"))
            detail = as_str(it.get("detail") or it.get("description") or it.get("text"))
            evidence = as_str(it.get("evidence") or it.get("basis"))
            if title or detail:
                out.append({"title": title, "detail": detail, "evidence": evidence})
        elif isinstance(it, str) and it.strip():
            out.append({"title": "", "detail": it.strip(), "evidence": ""})
    return out


def normalize_large_expenses(raw_val: Any) -> list[dict]:
    out: list[dict] = []
    for it in as_list(raw_val):
        if not isinstance(it, dict):
            continue
        name = as_str(it.get("name") or it.get("item") or it.get("merchant"))
        amount = q2(D(it.get("amount")))
        if not name and amount == 0:
            continue
        out.append(
            {
                "date": as_str(it.get("date")),
                "name": name or "未命名项目",
                "amount": amount,
                "category": as_str(it.get("category")),
                "note": as_str(it.get("note") or it.get("reason")),
            }
        )
    return out


def normalize_subscriptions(raw_val: Any) -> list[dict]:
    out: list[dict] = []
    for it in as_list(raw_val):
        if not isinstance(it, dict):
            continue
        name = as_str(it.get("name") or it.get("item"))
        amount = q2(D(it.get("amount")))
        if not name and amount == 0:
            continue
        out.append(
            {
                "name": name or "未命名订阅",
                "amount": amount,
                "count": opt_int(it.get("count")) if "count" in it else None,
                "note": as_str(it.get("note") or it.get("category")),
            }
        )
    return sorted(out, key=lambda x: x["amount"], reverse=True)


def derive_subscriptions(expense_categories: list[dict]) -> list[dict]:
    out: list[dict] = []
    seen: set[str] = set()
    for c in expense_categories:
        for s in c.get("subcategories") or []:
            name = s["name"]
            if s["amount"] <= 0:
                continue
            # 避免把「手续费 / 服务费 / 账户管理费」中的「续费」误判为订阅续费
            if any(x in name for x in ("手续费", "服务费", "账户管理费", "还款手续费")):
                continue
            if not any(k in name for k in SUBSCRIPTION_KEYWORDS):
                continue
            label = name if c["category"] in name else f"{c['category']} · {name}"
            if label in seen:
                continue
            seen.add(label)
            out.append({"name": label, "amount": s["amount"], "count": s["count"], "note": "由二级分类自动归纳"})
    return sorted(out, key=lambda x: x["amount"], reverse=True)


# ---------------------------------------------------------------------------
# 自动洞察 / 发现 / 执行摘要 / 预算 / 行动清单
# ---------------------------------------------------------------------------


def build_auto_insights(model: dict) -> list[dict]:
    h = model["headline"]
    inc, exp, net, sr = h["external_income"], h["external_expense"], h["net_surplus"], h["savings_rate_pct"]
    ins: list[dict] = []
    if inc > 0:
        if net >= 0:
            detail = f"全年外部收入 {fmt_yuan(inc)}，外部支出 {fmt_yuan(exp)}，净结余 {fmt_yuan(net)}，储蓄率 {fmt_pct(sr)}。"
        else:
            detail = f"全年外部收入 {fmt_yuan(inc)}，外部支出 {fmt_yuan(exp)}，净流出 {fmt_yuan(abs(net))}（支出超过收入），储蓄率 {fmt_pct(sr)}。"
        ins.append({"title": "全年结余与储蓄率", "detail": detail, "evidence": "headline.external_income / external_expense / net_surplus / savings_rate"})
    cats = model["expense_categories"]
    if cats and exp > 0:
        top = cats[0]
        detail = f"支出最集中的类别是「{top['category']}」，全年 {fmt_yuan(top['amount'])}（{fmt_pct(top['share_pct'])}，{fmt_count(top['count'])} 笔）。"
        if len(cats) >= 2:
            second = cats[1]
            comb = top["amount"] + second["amount"]
            detail += f" 加上「{second['category']}」后，前两类合计 {fmt_yuan(comb)}（{fmt_pct(comb / exp * 100)}）。"
        ins.append({"title": "支出集中度", "detail": detail, "evidence": "expense_categories（按金额降序）"})
    if inc > 0 and (model["income_categories"] or h["family_support"] or h["research_income"] or h["reimbursement"]):
        parts: list[str] = []
        fam = next((c for c in model["income_categories"] if "家庭" in c["category"]), None)
        if fam is not None:
            parts.append(f"家庭支持占收入 {fmt_pct(fam['share_pct'])}（{fmt_yuan(fam['amount'])}）")
        elif h["family_support"] > 0:
            parts.append(f"家庭支持 {fmt_yuan(h['family_support'])}（占收入 {fmt_pct(h['family_support'] / inc * 100)}）")
        non_disp = h["research_income"] + h["reimbursement"]
        if non_disp > 0:
            parts.append(
                f"科研劳务/补助 {fmt_yuan(h['research_income'])} 与报销回款 {fmt_yuan(h['reimbursement'])} 合计 {fmt_yuan(non_disp)}"
                f"（占收入 {fmt_pct(non_disp / inc * 100)}），属于劳务或垫付返还性质，规划日常支出时不宜全部视为可支配收入"
            )
        if parts:
            ins.append({"title": "收入结构与可支配性", "detail": "；".join(parts) + "。", "evidence": "headline.family_support / research_income / reimbursement；income_categories"})
    tms = model["top_merchants"]
    if tms and exp > 0:
        tm = tms[0]
        ins.append(
            {
                "title": "最大单一商家",
                "detail": f"最大单一商家为「{tm['name']}」，全年累计 {fmt_yuan(tm['amount'])}（占外部支出 {fmt_pct(tm['amount'] / exp * 100)}，{fmt_count(tm['count'])} 笔）。",
                "evidence": "top_merchants[0] 与 headline.external_expense",
            }
        )
    wd = model["internal_flows"]["wechat_withdrawal"]
    hb = model["internal_flows"]["alipay_huabei_repayment"]
    parts = []
    if wd["count"] or wd["gross"] or wd["net"] or wd["fee"]:
        seg = "微信零钱提现"
        if wd["count"] is not None:
            seg += f" {fmt_count(wd['count'])} 笔"
        if wd["gross"] is not None:
            seg += f"、合计 {fmt_yuan(wd['gross'])}"
        extra = []
        if wd["net"] is not None:
            extra.append(f"到账 {fmt_yuan(wd['net'])}")
        if wd["fee"] is not None:
            extra.append(f"手续费 {fmt_yuan(wd['fee'])}")
        if extra:
            seg += "（" + "，".join(extra) + "）"
        parts.append(seg)
    if hb["count"] is not None or hb["amount"] is not None:
        parts.append("花呗还款 " + count_amount(hb["count"], hb["amount"]))
    if parts:
        detail = "；".join(parts) + "。以上均为本人账户间流转，未计入收入或支出。"
        status = model["reconciliation"]["balance_check"].get("status")
        source_word = model.get("source_word", "")
        if status == "passed":
            detail += f" {source_word}闭环校验通过。"
        elif status == "failed":
            detail += f" {source_word}闭环校验存在差异，详见第五节。"
        elif status == "not_applicable":
            detail += " 银行对账未执行，详见第五节。" if model.get("has_bank_data") else " 未提供银行流水，银行对账未执行，详见第五节。"
        elif status == "unknown":
            detail += " 摘要未提供有效的对账结论，详见第五节。"
        ins.append({"title": "内部流转与对账", "detail": detail, "evidence": "internal_flows；reconciliation.balance_check"})
    return ins[:5]


def build_finding(model: dict) -> dict:
    bf = model.get("biggest_finding")
    if bf:
        return {
            "label": "最大发现",
            "title": bf,
            "detail": model.get("biggest_finding_detail", ""),
            "evidence": "headline.biggest_finding",
        }
    ins = model["insights"]
    if ins:
        first = ins[0]
        ev = first.get("evidence", "")
        if model.get("auto_insights"):
            ev = ("自动归纳 · " + ev) if ev else "自动归纳"
        return {
            "label": "最大发现",
            "title": first.get("title") or "关键发现",
            "detail": first.get("detail", ""),
            "evidence": ev,
        }
    return {
        "label": "最大发现",
        "title": "暂无可归纳的发现",
        "detail": "摘要数据为空或缺失，无法形成结论；请先核对 summary.json。",
        "evidence": "",
    }


def build_exec_bullets(model: dict) -> list[tuple[str, str]]:
    h = model["headline"]
    inc, exp, net, sr = h["external_income"], h["external_expense"], h["net_surplus"], h["savings_rate_pct"]
    bullets: list[tuple[str, str]] = []

    # 1. 收支与结余
    r = Rich()
    if inc > 0:
        r.t("全年外部收入 ").b(fmt_yuan(inc)).t("、外部支出 ").b(fmt_yuan(exp)).t("，")
        if net >= 0:
            r.t("净结余 ").b(fmt_yuan(net)).t("，储蓄率 ").b(fmt_pct(sr)).t("。")
        else:
            r.t("净流出 ").b(fmt_yuan(abs(net))).t("（支出超过收入），储蓄率 ").b(fmt_pct(sr)).t("；资金缺口可结合家庭支持、报销回款或以前结余核对。")
    else:
        r.t("外部收入为 ").b(fmt_yuan(inc)).t("，外部支出为 ").b(fmt_yuan(exp)).t("；收入为 0 时储蓄率不适用，请先检查收入数据是否完整。")
    bullets.append(r.done())

    # 2. 支出集中度
    r = Rich()
    cats = model["expense_categories"]
    if cats and exp > 0:
        top = cats[0]
        r.t("支出主要集中在「").b(top["category"]).t("」（").b(fmt_yuan(top["amount"])).t("，占 ").b(fmt_pct(top["share_pct"])).t("）")
        if len(cats) >= 2:
            second = cats[1]
            comb = top["amount"] + second["amount"]
            r.t("与「").b(second["category"]).t("」（").b(fmt_yuan(second["amount"])).t("，占 ").b(fmt_pct(second["share_pct"])).t("）")
            r.t("；前两类合计 ").b(fmt_yuan(comb)).t("（").b(fmt_pct(comb / exp * 100)).t("）")
        r.t("。")
        tms = model["top_merchants"]
        if tms:
            tm = tms[0]
            r.t("最大单一商家为「").b(tm["name"]).t("」，累计 ").b(fmt_yuan(tm["amount"])).t("（占外部支出 ").b(fmt_pct(tm["amount"] / exp * 100)).t("）。")
    else:
        r.t("摘要未提供支出分类数据，无法归纳支出集中度。")
    bullets.append(r.done())

    # 3. 收入性质与对账
    r = Rich()
    if inc > 0:
        fam = next((c for c in model["income_categories"] if "家庭" in c["category"]), None)
        if fam is not None:
            r.t("收入端家庭支持占 ").b(fmt_pct(fam["share_pct"]))
        elif h["family_support"] > 0:
            r.t("收入端家庭支持 ").b(fmt_yuan(h["family_support"])).t("（占 ").b(fmt_pct(h["family_support"] / inc * 100)).t("）")
        non_disp = h["research_income"] + h["reimbursement"]
        if non_disp > 0:
            if not r.empty():
                r.t("；")
            r.t("科研劳务 ").b(fmt_yuan(h["research_income"])).t(" 与报销回款 ").b(fmt_yuan(h["reimbursement"])).t(" 合计 ").b(fmt_yuan(non_disp)).t("（占收入 ").b(fmt_pct(non_disp / inc * 100)).t("），属劳务/垫付返还性质，不宜全部当作可支配收入")
        if not r.empty():
            r.t("。")
    if model["has_flows"] or h["refund_total"] > 0:
        r.t("退款 ").b(fmt_yuan(h["refund_total"])).t(" 已冲减支出、内部流转 ").b(fmt_yuan(h["internal_transfer_total"])).t(" 不计入收支")
        status = model["reconciliation"]["balance_check"].get("status")
        source_word = model.get("source_word", "")
        if status == "passed":
            r.t(f"；{source_word}闭环校验通过。")
        elif status == "failed":
            r.t(f"；但{source_word}闭环校验存在差异，详见第五节。")
        elif status == "not_applicable":
            r.t("；银行对账未执行。" if model.get("has_bank_data") else "；未提供银行流水，银行对账未执行。")
        else:
            r.t("；摘要未提供有效的闭环校验结论。")
    if r.empty():
        r.t("摘要未提供收入结构、退款与内部流转数据。")
    bullets.append(r.done())
    return bullets


def build_income_intro(model: dict) -> tuple[str, str]:
    h = model["headline"]
    inc = h["external_income"]
    r = Rich()
    if inc > 0:
        r.t("统计区间内，外部收入合计 ").b(fmt_yuan(inc)).t(f"，月均 {fmt_yuan(inc / 12)}")
        if h["family_support"] > 0:
            r.t("；其中家庭支持 ").b(fmt_yuan(h["family_support"])).t("（占收入 ").b(fmt_pct(h["family_support"] / inc * 100)).t("）")
        if h["research_income"] > 0:
            r.t("，科研劳务/补助 ").b(fmt_yuan(h["research_income"]))
        if h["reimbursement"] > 0:
            r.t("，报销回款 ").b(fmt_yuan(h["reimbursement"]))
        r.t("。")
    else:
        r.t("摘要未提供有效的外部收入数据（external_income 为 ").b(fmt_yuan(inc)).t("），收入结构与趋势仅供参考。")
    if h["refund_total"] > 0 or h["internal_transfer_total"] > 0:
        r.t("退款 ").b(fmt_yuan(h["refund_total"])).t(" 已冲减支出、内部流转 ").b(fmt_yuan(h["internal_transfer_total"])).t(" 不计入收入。")
    if h.get("disposable_income") is not None:
        r.t("剔除报销回款后的可支配收入为 ").b(fmt_yuan(h["disposable_income"])).t("。")
    r.t("收入分类与月度节奏见下方图表与表格。")
    return r.done()


def build_expense_intro(model: dict) -> tuple[str, str]:
    h = model["headline"]
    exp = h["external_expense"]
    r = Rich()
    if exp > 0:
        r.t("统计区间内，外部支出合计 ").b(fmt_yuan(exp)).t(f"，月均 {fmt_yuan(exp / 12)}")
        cats = model["expense_categories"]
        if cats:
            top = cats[0]
            r.t("；最大支出类别为「").b(top["category"]).t("」（").b(fmt_yuan(top["amount"])).t("，占 ").b(fmt_pct(top["share_pct"])).t("）")
        if h["refund_total"] > 0:
            r.t("；退款 ").b(fmt_yuan(h["refund_total"])).t(" 已冲减支出")
        r.t("。")
    else:
        r.t("摘要未提供有效的外部支出数据（external_expense 为 ").b(fmt_yuan(exp)).t("），支出结构仅供参考。")
    r.t("分类按交易对方与商品说明重新判定，不直接沿用平台分类；图表按金额降序展示，完整分类与二级分类见下表。")
    return r.done()


def build_sources_intro(model: dict) -> tuple[str, str]:
    sources = model["sources"]
    h = model["headline"]
    r = Rich()
    if sources:
        total_records = sum(s["records"] for s in sources if s["records"] is not None)
        names = "、".join(s["name"] for s in sources)
        r.t("本次分析合并 ").b(f"{len(sources)} 个来源").t(f"（{names}）")
        if total_records:
            r.t("，共解析原始记录 ").b(f"{total_records:,} 笔")
        if h["record_count"]:
            r.t("；清洗后纳入总账的外部交易 ").b(f"{h['record_count']:,} 笔").t("（不含纯内部流转）")
        r.t("。")
    else:
        r.t("摘要未提供来源列表（meta.sources），无法展示各源规模与原始汇总；请检查 summary.json。")
    if h["deduped_bank_rows"]:
        r.t("银行侧共剔除 ").b(f"{h['deduped_bank_rows']:,} 行").t("重复或内部流转记录，避免与平台侧重复计算。")
    return r.done()


def build_disposable_callout(model: dict) -> Optional[dict]:
    h = model["headline"]
    di = h.get("disposable_income")
    if di is None:
        return None
    ds = h.get("disposable_surplus")
    r = Rich()
    r.t("外部收入 ").b(fmt_yuan(h["external_income"])).t(" − 报销回款 ").b(fmt_yuan(h["reimbursement"])).t(" = 可支配收入 ").b(fmt_yuan(di))
    if ds is not None:
        r.t("；可支配结余（可支配收入 − 外部支出）为 ").b(fmt_yuan(ds))
        if ds < 0:
            r.t("，为负值：剔除报销回款后，日常可支配收入不足以覆盖全部支出，差额可能来自报销垫付返还、以前结余或其他未纳入统计的资金来源，建议关注垫付与报销节奏。")
        else:
            r.t("。")
    else:
        r.t("。")
    if h.get("disposable_note"):
        r.t(" " + h["disposable_note"])
    h_str, m_str = r.done()
    cls = "callout-warn" if (ds is not None and ds < 0) else "callout-info"
    return {"class": cls, "h": h_str, "m": m_str}


def build_balance_check(model: dict) -> Optional[dict]:
    rec = model["reconciliation"]
    h = model["headline"]
    if not rec["present"] and h.get("bank_net_change") is None and h["net_surplus"] == 0 and h["external_income"] == 0 and h["external_expense"] == 0:
        return {
            "class": "callout-info",
            "title": "闭环校验",
            "h": "摘要未提供对账与银行净变动数据，无法进行闭环说明。",
            "m": "摘要未提供对账与银行净变动数据，无法进行闭环说明。",
        }
    status = rec["balance_check"].get("status")
    detail = rec["balance_check"].get("detail", "")
    if status == "not_applicable":
        r = Rich()
        r.t(detail or NO_BANK_BALANCE_DETAIL)
        r.t(" 仅依据已提供来源生成收支汇总，不据此判断银行余额是否连续，也不视为银行对账或校验已通过。")
        h_str, m_str = r.done()
        return {"class": "callout-info", "title": "银行对账未执行", "h": h_str, "m": m_str}
    ok = rec["balance_check"].get("ok")
    r = Rich()
    r.t("外部收入 − 外部支出 = 净结余 ").b(fmt_yuan(h["net_surplus"]))
    if h.get("bank_net_change") is not None:
        r.t("；银行账面净变动（贷方 − 借方）= ").b(fmt_yuan(h["bank_net_change"]))
    r.t("。")
    if h.get("bank_net_change") is not None and h["net_surplus"] != h["bank_net_change"]:
        diff = h["net_surplus"] - h["bank_net_change"]
        r.t("两者差额为 ").b(fmt_yuan(abs(diff))).t("，可能由平台钱包余额变动、现金存取、花呗额度与跨期结算等因素造成；若期初/期末余额未知，无法逐分闭环，需结合摘要说明理解。")
    if detail:
        r.t(" 摘要说明：").t(detail)
    elif not rec["present"]:
        r.t(" 摘要未提供更详细的闭环说明与未匹配清单。")
    if ok is False:
        r.t(" 校验未通过：请核对未匹配清单、期初/期末余额假设与平台内部流转。")
    h_str, m_str = r.done()
    if status == "passed":
        cls, title = "callout-ok", "闭环校验通过"
    elif status == "failed":
        cls, title = "callout-danger", "闭环校验存在差异"
    else:
        cls, title = "callout-info", "闭环校验（摘要未提供结论）"
    return {"class": cls, "title": title, "h": h_str, "m": m_str}


def build_security_note(model: dict) -> tuple[str, str]:
    has_boc = bool(model.get("has_bank_data"))
    r = Rich()
    if has_boc:
        r.t("银行流水 PDF 为加密文件，解析时使用用户提供的密码在本地内存中解密；密码与完整卡号、账号、邮箱不写入报告或日志，报告中卡号仅保留后四位（如有）。原始账单文件保留在工作目录，未做修改或删除。")
    else:
        r.t("本次分析未纳入银行流水（或用户选择跳过）；报告仅覆盖已提供的平台账单，银行对账未执行，不形成银行侧余额结论。原始账单文件保留在工作目录，未做修改或删除。")
    return r.done()


def build_privacy_note(model: dict) -> tuple[str, str]:
    prof = model["profile"]
    r = Rich()
    r.t("隐私说明：姓名脱敏为「").t(prof["name_masked"]).t("」")
    if prof["card_masked"] not in ("未提供", ""):
        r.t("，银行卡号仅保留后四位（").t(prof["card_masked"]).t("）")
    r.t("；报告不含完整卡号、账号、密码或邮箱；原始账单文件未改动。本报告为个人收支复盘，不构成投资、税务或信贷建议。")
    return r.done()


def build_scope_items(model: dict) -> list[tuple[str, str]]:
    h = model["headline"]
    sources = model["sources"]
    ids = {s["id"]: s for s in sources}
    items: list[tuple[str, str]] = []

    r = Rich()
    if model["period_text"] == "统计区间未提供":
        r.b("覆盖范围").t("：本次分析未提供统计区间")
        if sources:
            r.t("（来源：").t("、".join(s["name"] for s in sources)).t("）")
        else:
            r.t("（摘要未提供来源列表）")
        r.t("；")
    else:
        r.b("覆盖范围").t("：本次分析覆盖 ").b(model["period_text"]).t(" 的账单")
        if sources:
            r.t("（").t("、".join(s["name"] for s in sources)).t("）")
        else:
            r.t("（摘要未提供来源列表）")
        r.t("；")
    if model.get("has_bank_data"):
        if model["period"]["bank_end"]:
            r.t("银行流水截至 ").b(model["period"]["bank_end"]).t("。")
        else:
            r.t("银行流水截止日未提供。")
    else:
        r.t("未纳入银行流水，银行对账未执行。")
    items.append(r.done())

    r = Rich()
    r.b("外部现金流").t("：仅统计本人与外部之间的真实收支；本人账户之间的搬钱（零钱提现、花呗还款、同名账户互转、ATM 存取现等）不计收入或支出；退款冲减原支出、不计收入；所有金额按分位四舍五入。")
    items.append(r.done())

    if "wechat" in ids:
        n = ids["wechat"]["nums"]
        r = Rich()
        r.b("微信口径").t("：以账单「收/支」方向为准")
        if "inflow" in n or "outflow" in n:
            r.t("：原始收入 ").b(fmt_yuan(n.get("inflow", Decimal("0")))).t("、原始支出 ").b(fmt_yuan(n.get("outflow", Decimal("0"))))
        if "refunds" in n:
            r.t("；退款 ").b(fmt_yuan(n["refunds"])).t(" 冲减支出")
        if "net_expense" in n:
            r.t("（净支出 ").b(fmt_yuan(n["net_expense"])).t("）")
        if "neutral" in n:
            r.t("；零钱提现等中性交易 ").b(fmt_yuan(n["neutral"])).t(" 属内部流转，不计收入")
        if h["withdrawal_fee"]:
            r.t("；提现手续费 ").b(fmt_yuan(h["withdrawal_fee"])).t(" 单列展示")
        r.t("。")
        items.append(r.done())
    else:
        r = Rich()
        r.b("微信口径").t("：本次未纳入微信支付数据。")
        items.append(r.done())

    if "alipay" in ids:
        n = ids["alipay"]["nums"]
        r = Rich()
        r.b("支付宝口径").t("：原始支出（明细）").b(fmt_yuan(n.get("outflow_raw", Decimal("0"))))
        if "refunds" in n:
            r.t("，退款 ").b(fmt_yuan(n["refunds"])).t(" 冲减后净支出 ").b(fmt_yuan(n.get("outflow_net", n.get("outflow_raw", Decimal("0")) - n["refunds"])))
        elif "outflow_net" in n:
            r.t("，净支出 ").b(fmt_yuan(n["outflow_net"]))
        if "not_counted" in n:
            r.t("；不计收支 ").b(fmt_yuan(n["not_counted"])).t(" 中，还款失败 ").b(fmt_yuan(n.get("failed_repayments", Decimal("0")))).t(" 完全不计")
        hb = model["internal_flows"]["alipay_huabei_repayment"]
        if hb["count"] is not None or hb["amount"] is not None:
            r.t("；成功花呗还款 ").b(count_amount(hb["count"], hb["amount"])).t(" 属内部流转，不计支出")
        r.t("；交易关闭与对应退款不双重冲减。")
        items.append(r.done())
    else:
        r = Rich()
        r.b("支付宝口径").t("：本次未纳入支付宝数据。")
        items.append(r.done())

    if "boc" in ids:
        n = ids["boc"]["nums"]
        rec = model["reconciliation"]
        r = Rich()
        r.b("银行口径").t("：银行流水是资金清算层；原始借方 ").b(fmt_yuan(n.get("debit", rec["bank_debit"] or Decimal("0")))).t("、贷方 ").b(fmt_yuan(n.get("credit", rec["bank_credit"] or Decimal("0"))))
        r.t("；微信提现到账、花呗还款与平台重复卡支付均标为内部流转或剔除，仅银行唯一的外部收入（家庭/亲友转账、劳务/报销、利息等）与唯一支出（直连消费、银行手续费、POS 退货冲减等）并入总额。")
        items.append(r.done())
    else:
        r = Rich()
        r.b("银行口径").t("：本次未纳入银行流水，报告仅覆盖平台侧数据。")
        items.append(r.done())

    r = Rich()
    r.b("分类口径").t("：按交易对方与商品说明进行语义分类，不直接沿用平台分类；每条交易全额归主分类，不做无依据拆分；无法判定的归入「其他支出 / 待分类」。")
    items.append(r.done())

    r = Rich()
    r.b("匹配与去重").t("：银行↔平台匹配采用「金额相等 + 时间窗口 + 对方/摘要」综合判断，同一笔只保留明细更全的平台侧；内部配对与未匹配项详见第五节。")
    items.append(r.done())

    r = Rich()
    r.b("隐私").t("：姓名脱敏为「").t(model["profile"]["name_masked"]).t("」，银行卡号仅保留后四位")
    if model["profile"]["card_masked"] not in ("未提供", ""):
        r.t("（").t(model["profile"]["card_masked"]).t("）")
    r.t("；不展示完整卡号、账号、密码与邮箱；原始账单文件保留不动。")
    items.append(r.done())

    r = Rich()
    r.b("声明").t("：本报告为个人收支复盘，不构成投资、税务或信贷建议。")
    items.append(r.done())
    return items


def build_limitations(model: dict) -> list[tuple[str, str]]:
    raw = model["raw"]
    raw_lim = raw.get("limitations")
    if raw_lim is None:
        raw_lim = model["raw_meta"].get("limitations")
    items: list[tuple[str, str]] = []
    if isinstance(raw_lim, dict):
        raw_lim = raw_lim.get("items") or raw_lim.get("limitations") or []
    for it in as_list(raw_lim):
        if isinstance(it, str) and it.strip():
            r = Rich()
            r.t(it.strip())
            items.append(r.done())
        elif isinstance(it, dict):
            title = as_str(it.get("title") or it.get("name"))
            detail = as_str(it.get("detail") or it.get("text") or it.get("description"))
            r = Rich()
            if title and detail:
                r.b(title).t("：" + detail)
            else:
                r.t(title or detail)
            if not r.empty():
                items.append(r.done())
    if not items:
        active_sources = [s for s in model["sources"] if s["records"] is None or s["records"] > 0]
        r = Rich()
        if active_sources:
            r.t(f"覆盖范围限于实际纳入的 {len(active_sources)} 个来源（{'、'.join(s['name'] for s in active_sources)}）；现金、其他银行卡及未绑定平台的第三方支付未纳入。")
        else:
            r.t("覆盖范围限于摘要列出的账单来源；现金、其他银行卡及未绑定平台的第三方支付未纳入。")
        items.append(r.done())
        r = Rich()
        r.t(AUTO_BANK_LIMITATION if model.get("has_bank_data") else AUTO_NO_BANK_LIMITATION)
        items.append(r.done())
        for s in AUTO_LIMITATIONS:
            r = Rich()
            r.t(s)
            items.append(r.done())
    return items


def build_budget(model: dict, warnings: list[dict]) -> dict:
    h = model["headline"]
    inc = h["external_income"]
    exp = h["external_expense"]
    cats = model["expense_categories"]
    exp_by_name = {c["category"]: c for c in cats}
    raw = model["raw"]
    raw_bs = raw.get("budget_suggestions")
    if raw_bs is None:
        raw_bs = raw.get("budget_2027")
    budget_notes = as_str(raw.get("budget_notes"))
    if isinstance(raw_bs, dict):
        budget_notes = budget_notes or as_str(raw_bs.get("notes") or raw_bs.get("note"))
        raw_bs = raw_bs.get("items") or raw_bs.get("suggestions") or raw_bs.get("categories") or []
    supplied: list[dict] = []
    for it in as_list(raw_bs):
        if not isinstance(it, dict):
            continue
        cat = as_str(it.get("category") or it.get("name") or it.get("title")) or "未分类"
        actual = opt_dec(it.get("actual_2026") if "actual_2026" in it else it.get("actual"))
        if actual is None and cat in exp_by_name:
            actual = exp_by_name[cat]["amount"]
        suggested = opt_dec(
            it.get("suggested_2027")
            if "suggested_2027" in it
            else (it.get("suggested") if "suggested" in it else it.get("budget"))
        )
        monthly = opt_dec(it.get("monthly_cap")) if "monthly_cap" in it else None
        rationale = as_str(it.get("rationale") or it.get("note") or it.get("detail"))
        if suggested is None and actual is None:
            continue
        if monthly is None and suggested is not None:
            if suggested >= Decimal("100"):
                monthly = (suggested / Decimal("12") / Decimal("10")).quantize(Decimal("1"), rounding=ROUND_UP) * Decimal("10")
            else:
                monthly = None
        supplied.append(
            {
                "category": cat,
                "actual": actual,
                "suggested": suggested,
                "monthly_cap": monthly,
                "delta": (suggested - actual) if (suggested is not None and actual is not None) else None,
                "delta_pct": ((suggested - actual) / actual * Decimal(100)) if (suggested is not None and actual is not None and actual > 0) else None,
                "rationale": rationale,
            }
        )

    mode = "supplied" if supplied else "auto"
    rows: list[dict] = []
    factor: Optional[Decimal] = None
    notes: list[tuple[str, str]] = []
    scenario: Optional[tuple[str, str]] = None
    if mode == "supplied":
        rows = supplied
        if not rows:
            mode = "auto"
    if mode == "auto":
        if exp <= 0 or not cats:
            return {
                "mode": "empty",
                "rows": [],
                "total_actual": None,
                "total_suggested": None,
                "effective_target": None,
                "uncovered_actual": Decimal("0"),
                "uncovered_count": 0,
                "coverage_note": None,
                "factor": None,
                "notes": [],
                "scenario": None,
                "table": None,
                "intro": None,
                "actions_heading": None,
            }
        net = h["net_surplus"]
        sr = h["savings_rate_pct"]
        if net < 0:
            factor = Decimal("0.90")
            goal = "先实现收支平衡"
        elif sr is not None and sr < Decimal("20"):
            factor = Decimal("0.92")
            goal = "把储蓄率提升到 20% 以上"
        elif sr is not None and sr < Decimal("35"):
            factor = Decimal("0.95")
            goal = "在现有基础上稳步提高储蓄率"
        else:
            factor = Decimal("0.98")
            goal = "保持较高储蓄率并留出弹性"
        for c in cats:
            actual = c["amount"]
            if actual <= 0:
                continue
            if actual < Decimal("100"):
                suggested = actual
                monthly = None
                rationale = "小额类别维持实际金额"
            else:
                suggested = (actual * factor / Decimal("10")).quantize(Decimal("1"), rounding=ROUND_HALF_UP) * Decimal("10")
                if suggested <= 0:
                    suggested = Decimal("10")
                monthly = (suggested / Decimal("12") / Decimal("10")).quantize(Decimal("1"), rounding=ROUND_UP) * Decimal("10")
                rationale = f"按 {model['year']} 实际 × {factor} 测算并取整到 10 元"
            rows.append(
                {
                    "category": c["category"],
                    "actual": actual,
                    "suggested": suggested,
                    "monthly_cap": monthly,
                    "delta": suggested - actual,
                    "delta_pct": ((suggested - actual) / actual * Decimal(100)) if actual > 0 else None,
                    "rationale": rationale,
                }
            )
        r = Rich()
        r.t(f"摘要未提供预算建议，以下为渲染器按 {model['year']} 年实际分类支出自动测算：以 ").b(f"「{goal}」").t(" 为目标，对金额 ≥ 100 元的类别按 ").b(f"{factor * 100:.0f}%").t(" 测算并取整到 10 元，小额类别（< 100 元）维持实际金额；月度参考上限 = 年度预算 ÷ 12 向上取整到 10 元。该测算为机械规则，未考虑价格变化、收入变化与大额计划性支出。")
        notes.append(r.done())
    else:
        r = Rich()
        r.t("以下预算建议来自 summary.json 的 ").code("budget_suggestions").t("（由数据分析阶段基于实际分类金额测算）；实际执行请结合收入变化与大额计划调整。")
        notes.append(r.done())
        if budget_notes:
            r2 = Rich()
            r2.t(budget_notes)
            notes.append(r2.done())

    actuals = [r["actual"] for r in rows if r["actual"] is not None]
    suggests = [r["suggested"] for r in rows if r["suggested"] is not None]
    total_actual = sum(actuals, Decimal("0")) if actuals else None
    total_suggested = sum(suggests, Decimal("0")) if suggests else None

    # 覆盖度：外部提供的预算建议可能只列主要类别；未列类别按 2026 年实际维持计入情景测算
    def _norm_cat(name: Any) -> str:
        return re.sub(r"[\s/／·]+", "", as_str(name))

    row_norm = {_norm_cat(r["category"]) for r in rows}
    uncovered_cats = [c for c in cats if _norm_cat(c["category"]) not in row_norm and c["amount"] > 0]
    if total_actual is None:
        uncovered_count = 0
        uncovered_actual = Decimal("0")
    else:
        uncovered_actual = q2(exp - total_actual)
        if uncovered_actual <= TOL:
            uncovered_actual = Decimal("0")
            uncovered_count = 0
        else:
            uncovered_count = len(uncovered_cats)
            if uncovered_count == 0:
                uncovered_count = max(1, sum(1 for c in cats if c["amount"] > 0) - len(rows))
    effective_target = (total_suggested + uncovered_actual) if total_suggested is not None else None
    coverage_note: Optional[tuple[str, str]] = None
    if uncovered_count > 0 and total_suggested is not None and effective_target is not None:
        rc = Rich()
        rc.t(f"覆盖说明：预算表列出 {len(rows)} 个类别；其余 {uncovered_count} 个类别（{model['year']} 年合计 ").b(fmt_yuan(uncovered_actual)).t("）未单列，在情景测算中按维持实际计入。因此 ").b(f"{model['next_year']} 年外部支出目标合计").t(" = 已列建议 ").b(fmt_yuan(total_suggested)).t(" + 未列类别 ").b(fmt_yuan(uncovered_actual)).t(" = ").b(fmt_yuan(effective_target)).t("。")
        coverage_note = rc.done()

    if effective_target is not None and inc > 0 and len(suggests) == len(rows):
        expected_net = inc - effective_target
        expected_sr = expected_net / inc * Decimal(100)
        r = Rich()
        r.t("若 ").b(f"{model['next_year']} 年收入与 {model['year']} 年持平（{fmt_yuan(inc)}）").t("，按建议预算合计（").b(fmt_yuan(effective_target))
        if uncovered_actual > 0:
            r.t("，含未单列类别维持 ").b(fmt_yuan(uncovered_actual))
        r.t("）测算，预计可结余 ").b(fmt_yuan(expected_net)).t("，储蓄率约 ").b(fmt_pct(expected_sr)).t("。")
        if exp > 0:
            delta = effective_target - exp
            r.t(f" 相较 {model['year']} 年支出 ").b(fmt_yuan(exp))
            if delta <= 0:
                r.t("，减少 ").b(fmt_yuan(abs(delta))).t("（").b(fmt_pct(delta / exp * 100, signed=True)).t("）")
            else:
                r.t("，增加 ").b(fmt_yuan(abs(delta))).t("（").b(fmt_pct(delta / exp * 100, signed=True)).t("）")
            r.t("。")
        scenario = r.done()

    # 预算表
    headers = [("类别", False), (f"{model['year']} 实际（元）", True), (f"{model['next_year']} 建议预算（元）", True), ("月度参考上限（元）", True), (f"较 {model['year']} 变化", True), ("依据", False)]
    trows: list[list[Cell]] = []
    for r0 in rows:
        actual = r0["actual"]
        suggested = r0["suggested"]
        delta = r0["delta"]
        if delta is not None and actual is not None and actual > 0:
            dtxt = f"{fmt_money(delta, signed=True)}（{fmt_pct(delta / actual * 100, signed=True)}）"
        elif delta is not None:
            dtxt = fmt_money(delta, signed=True)
        else:
            dtxt = "—"
        trows.append(
            [
                tc(r0["category"]),
                money_cell(actual) if actual is not None else dash_cell(),
                money_cell(suggested) if suggested is not None else dash_cell(),
                money_cell(r0["monthly_cap"]) if r0["monthly_cap"] is not None else dash_cell(),
                tc(dtxt, num=True, cls=("pos" if (delta is not None and delta < 0) else ("neg" if (delta is not None and delta > 0) else ""))),
                tc(r0["rationale"] or "—", cls="muted"),
            ]
        )
    tfoot: Optional[list[Cell]] = None
    if total_actual is not None or total_suggested is not None:
        tot_delta = (total_suggested - total_actual) if (total_actual is not None and total_suggested is not None) else None
        if tot_delta is not None and total_actual is not None and total_actual > 0:
            dtot = f"{fmt_money(tot_delta, signed=True)}（{fmt_pct(tot_delta / total_actual * 100, signed=True)}）"
        elif tot_delta is not None:
            dtot = fmt_money(tot_delta, signed=True)
        else:
            dtot = "—"
        tfoot = [
            strong_text("合计（已列类别）" if uncovered_count > 0 else "合计"),
            strong_money(total_actual) if total_actual is not None else dash_cell(),
            strong_money(total_suggested) if total_suggested is not None else dash_cell(),
            dash_cell(),
            strong_text(dtot),
            dash_cell(),
        ]
    table = make_table(headers, trows, tfoot, cls="t-wide") if trows else None
    return {
        "mode": mode,
        "rows": rows,
        "total_actual": total_actual,
        "total_suggested": total_suggested,
        "effective_target": effective_target,
        "uncovered_actual": uncovered_actual,
        "uncovered_count": uncovered_count,
        "coverage_note": coverage_note,
        "factor": factor,
        "notes": notes,
        "scenario": scenario,
        "table": table,
        "intro": None,
        "actions_heading": None,
    }


def build_actions(model: dict) -> list[tuple[str, str]]:
    h = model["headline"]
    inc, exp = h["external_income"], h["external_expense"]
    raw_actions = model["raw"].get("action_items")
    if isinstance(raw_actions, dict):
        raw_actions = raw_actions.get("items") or raw_actions.get("actions") or []
    supplied: list[tuple[str, str]] = []
    for it in as_list(raw_actions):
        if isinstance(it, str) and it.strip():
            r = Rich()
            r.t(it.strip())
            supplied.append(r.done())
        elif isinstance(it, dict):
            title = as_str(it.get("title") or it.get("name"))
            detail = as_str(it.get("detail") or it.get("text") or it.get("action"))
            r = Rich()
            if title and detail:
                r.b(title).t("：" + detail)
            else:
                r.t(title or detail)
            if not r.empty():
                supplied.append(r.done())
    if supplied:
        return supplied

    acts: list[tuple[str, str]] = []
    budget = model["budget"]
    rows = budget["rows"]
    target = budget.get("effective_target") if budget.get("effective_target") is not None else budget.get("total_suggested")

    # 1. 年度支出目标
    if inc > 0 and target is not None and exp > 0:
        r = Rich()
        cut = exp - target
        suffix = "（含未单列类别维持实际）" if budget.get("uncovered_actual", Decimal("0")) > 0 else ""
        if cut > 0:
            r.t(f"{model['next_year']} 年外部支出目标控制在 ").b(fmt_yuan(target)).t(f" 以内{suffix}（较 {model['year']} 年减少 ").b(fmt_yuan(cut)).t(f"）；若收入与 {model['year']} 年持平，预计可结余 ").b(fmt_yuan(inc - target)).t("。")
        else:
            r.t(f"{model['next_year']} 年外部支出目标约 ").b(fmt_yuan(target)).t(f"{suffix}；若收入与 {model['year']} 年持平，预计可结余 ").b(fmt_yuan(inc - target)).t("。")
        acts.append(r.done())

    # 2. 首要管控类别
    if rows:
        top = rows[0]
        r = Rich()
        if top["monthly_cap"] is not None:
            r.t("把「").b(top["category"]).t(f"」作为首要管控项：{model['year']} 年支出 ").b(fmt_yuan(top["actual"])).t("，建议按月上限约 ").b(fmt_yuan(top["monthly_cap"])).t(" 执行，并在每月末复盘一次。")
        else:
            r.t("「").b(top["category"]).t(f"」{model['year']} 年支出 ").b(fmt_yuan(top["actual"])).t(" 属小额类别，维持现有节奏即可，无需额外压缩。")
        acts.append(r.done())

    # 3. 提现手续费
    wd = model["internal_flows"]["wechat_withdrawal"]
    if h["withdrawal_fee"] > 0:
        r = Rich()
        cnt = f"{fmt_count(wd['count'])} 笔、" if wd["count"] else ""
        r.t("微信零钱提现 ").t(cnt).t("手续费合计 ").b(fmt_yuan(h["withdrawal_fee"])).t("：优先使用银行卡直付或保留零钱直接消费，减少提现次数，可避免这部分手续费。")
        acts.append(r.done())

    # 4. 订阅 / 自动续费
    subs = model["subscriptions"]
    if subs:
        total = sum((s["amount"] for s in subs), Decimal("0"))
        r = Rich()
        r.t(f"逐项核对订阅 / 自动续费类支出（{len(subs)} 项、年度累计 ").b(fmt_yuan(total)).t("）：取消不再使用的会员，保留的优先选择性价比更高的付费周期。")
        acts.append(r.done())

    # 5. 报销与劳务单独记账
    non_disp = h["research_income"] + h["reimbursement"]
    if non_disp > 0:
        r = Rich()
        r.t("把报销回款（").b(fmt_yuan(h["reimbursement"])).t("）与科研劳务（").b(fmt_yuan(h["research_income"])).t("）单独记账")
        if inc > 0:
            r.t("，合计占收入 ").b(fmt_pct(non_disp / inc * 100))
        r.t("；垫付报销到账后优先补齐日常账户，避免被误当作可支配收入花掉。")
        acts.append(r.done())

    # 6. 最大商家提醒
    tms = model["top_merchants"]
    if tms and exp > 0:
        tm = tms[0]
        share = tm["amount"] / exp * Decimal(100)
        if share >= Decimal("8"):
            r = Rich()
            r.t("对最大单一商家「").b(tm["name"]).t(f"」设置月度消费提醒：{model['year']} 年累计 ").b(fmt_yuan(tm["amount"])).t("（占支出 ").b(fmt_pct(share)).t(f"，{fmt_count(tm['count'])} 笔）。")
            acts.append(r.done())

    # 7. 可支配口径为负
    ds = h.get("disposable_surplus")
    if ds is not None and ds < 0:
        r = Rich()
        r.t("可支配口径下结余为 ").b(fmt_yuan(ds)).t("：剔除报销回款后，日常收入不足以覆盖全部支出，建议检视垫付节奏与可压缩支出。")
        acts.append(r.done())

    if not acts:
        r = Rich()
        r.t("当前数据不足以生成具体行动建议；建议先核对 summary.json 的收入、支出与分类明细。")
        acts.append(r.done())
    return acts[:6]


# ---------------------------------------------------------------------------
# 一致性校验
# ---------------------------------------------------------------------------


def fmt_check_value(value: Optional[Decimal], kind: str) -> str:
    if value is None:
        return "—"
    if kind == "money":
        return fmt_money(value)
    if kind == "pct":
        return fmt_pct(value)
    if kind == "count":
        return fmt_count(value)
    return str(value)


def fmt_check_diff(value: Optional[Decimal], kind: str) -> str:
    if value is None:
        return "—"
    if kind == "money":
        return fmt_money(value, signed=True)
    if kind == "pct":
        return fmt_pct(value, signed=True)
    if kind == "count":
        if value == 0:
            return "0"
        return ("+" if value > 0 else "") + fmt_count(value)
    return str(value)


def build_checks(model: dict) -> list[dict]:
    h = model["headline"]
    rec = model["reconciliation"]
    checks: list[dict] = []

    def add(
        item: str,
        formula: str,
        left: Optional[Decimal] = None,
        right: Optional[Decimal] = None,
        *,
        kind: str = "money",
        tol: Decimal = TOL,
        skip_reason: Optional[str] = None,
    ) -> None:
        if skip_reason is not None or left is None or right is None:
            checks.append(
                {
                    "item": item,
                    "formula": formula,
                    "left": None,
                    "right": None,
                    "diff": None,
                    "kind": kind,
                    "status": "skip",
                    "note": skip_reason or "数据缺失",
                }
            )
            return
        diff = left - right
        ok = abs(diff) <= tol
        checks.append(
            {
                "item": item,
                "formula": formula,
                "left": left,
                "right": right,
                "diff": diff,
                "kind": kind,
                "status": "ok" if ok else "diff",
                "note": "",
            }
        )

    # 1. 净结余恒等式
    if h["net_provided"]:
        add(
            "净结余 = 外部收入 − 外部支出",
            "external_income − external_expense vs headline.net_surplus",
            h["external_income"] - h["external_expense"],
            h["net_surplus"],
        )
    else:
        add("净结余 = 外部收入 − 外部支出", "external_income − external_expense vs headline.net_surplus", skip_reason="摘要未提供 net_surplus，已按收入 − 支出重算")

    # 2. 月度合计
    monthly = model["monthly"]
    if monthly:
        add("月度收入合计 = 外部收入", "Σ monthly[].income vs headline.external_income", sum((m["income"] for m in monthly), Decimal("0")), h["external_income"])
        add("月度支出合计 = 外部支出", "Σ monthly[].expense vs headline.external_expense", sum((m["expense"] for m in monthly), Decimal("0")), h["external_expense"])
        add("月度净额合计 = 净结余", "Σ monthly[].net vs headline.net_surplus", sum((m["net"] for m in monthly), Decimal("0")), h["net_surplus"])
    else:
        add("月度收入合计 = 外部收入", "Σ monthly[].income vs headline.external_income", skip_reason="摘要未提供月度数据")
        add("月度支出合计 = 外部支出", "Σ monthly[].expense vs headline.external_expense", skip_reason="摘要未提供月度数据")
        add("月度净额合计 = 净结余", "Σ monthly[].net vs headline.net_surplus", skip_reason="摘要未提供月度数据")

    # 3. 分类合计与占比
    ic = model["income_categories"]
    if ic and h["external_income"] > 0:
        add("收入分类合计 = 外部收入", "Σ income_categories[].amount vs headline.external_income", sum((c["amount"] for c in ic), Decimal("0")), h["external_income"])
        add("收入分类占比合计 = 100%", "Σ income_categories[].share × 100", sum((c["share_pct"] for c in ic), Decimal("0")), Decimal("100"), kind="pct", tol=PCT_TOL)
    else:
        add("收入分类合计 = 外部收入", "Σ income_categories[].amount vs headline.external_income", skip_reason="摘要未提供收入分类数据或收入为 0")
        add("收入分类占比合计 = 100%", "Σ income_categories[].share × 100", skip_reason="摘要未提供收入分类数据或收入为 0")

    ec = model["expense_categories"]
    if ec and h["external_expense"] > 0:
        add("支出分类合计 = 外部支出", "Σ expense_categories[].amount vs headline.external_expense", sum((c["amount"] for c in ec), Decimal("0")), h["external_expense"])
        add("支出分类占比合计 = 100%", "Σ expense_categories[].share × 100", sum((c["share_pct"] for c in ec), Decimal("0")), Decimal("100"), kind="pct", tol=PCT_TOL)
    else:
        add("支出分类合计 = 外部支出", "Σ expense_categories[].amount vs headline.external_expense", skip_reason="摘要未提供支出分类数据或支出为 0")
        add("支出分类占比合计 = 100%", "Σ expense_categories[].share × 100", skip_reason="摘要未提供支出分类数据或支出为 0")

    # 4. 储蓄率
    if h["external_income"] > 0:
        if h["savings_rate_provided"] is not None and h["savings_rate_computed"] is not None:
            add("储蓄率 = 净结余 ÷ 外部收入", "headline.savings_rate（归一化）vs 重算值", h["savings_rate_pct"], h["savings_rate_computed"], kind="pct", tol=PCT_TOL)
        else:
            add("储蓄率 = 净结余 ÷ 外部收入", "headline.savings_rate（归一化）vs 重算值", skip_reason="摘要未提供 savings_rate，已按净结余 ÷ 外部收入重算展示")
    else:
        add("储蓄率 = 净结余 ÷ 外部收入", "headline.savings_rate（归一化）vs 重算值", skip_reason="外部收入为 0，储蓄率不适用")

    # 5. 来源拆解
    if model["has_cleaned"]:
        add("来源拆解收入合计 = 外部收入", "Σ sources[].cleaned_inflow vs headline.external_income", model["cleaned_inflow_sum"], h["external_income"])
        add("来源拆解支出合计 = 外部支出", "Σ sources[].cleaned_outflow vs headline.external_expense", model["cleaned_outflow_sum"], h["external_expense"])

    # 6. 银行净变动 = 贷方 − 借方
    if h.get("bank_net_change") is not None and rec["bank_credit"] is not None and rec["bank_debit"] is not None:
        add("银行净变动 = 贷方 − 借方", "reconciliation.bank_credit − bank_debit vs headline.bank_net_change", rec["bank_credit"] - rec["bank_debit"], h["bank_net_change"])
    else:
        add("银行净变动 = 贷方 − 借方", "reconciliation.bank_credit − bank_debit vs headline.bank_net_change", skip_reason="摘要未提供银行借贷合计或 bank_net_change")

    # 7. 银行流水行数 = 来源记录数
    boc = next((s for s in model["sources"] if s["id"] == "boc"), None)
    if boc and boc["records"] is not None and rec["bank_rows"] is not None:
        add("银行流水行数 = 来源记录数", "reconciliation.bank_rows vs meta.sources[boc].records", Decimal(rec["bank_rows"]), Decimal(boc["records"]), kind="count", tol=Decimal("0"))
    return checks


def build_consistency_summary(checks: list[dict]) -> tuple[str, str, bool]:
    n_ok = sum(1 for c in checks if c["status"] == "ok")
    n_diff = sum(1 for c in checks if c["status"] == "diff")
    n_skip = sum(1 for c in checks if c["status"] == "skip")
    ok = n_diff == 0
    r = Rich()
    if n_diff == 0:
        r.b("自检结论：未发现差异。").t(f" 可校验项 {n_ok + n_diff} 项全部通过，另有 {n_skip} 项因数据缺失跳过。")
    else:
        r.b(f"自检结论：发现 {n_diff} 项差异。").t(f" 通过 {n_ok} 项，跳过 {n_skip} 项；差异项已在报告顶部提示，请核对 summary.json 与数据生成脚本。")
    h_str, m_str = r.done()
    return h_str, m_str, ok


# ---------------------------------------------------------------------------
# 表格构建
# ---------------------------------------------------------------------------


def source_raw_summary(s: dict) -> str:
    n = s["nums"]
    sid = s["id"]
    parts: list[str] = []
    if s["records"] is not None:
        parts.append(f"{s['records']:,} 笔")
    if sid == "wechat":
        if "inflow" in n:
            parts.append(f"收入 {fmt_money(n['inflow'])}")
        if "outflow" in n:
            parts.append(f"支出 {fmt_money(n['outflow'])}")
        if "neutral" in n:
            parts.append(f"中性 {fmt_money(n['neutral'])}")
    elif sid == "alipay":
        if "outflow_raw" in n:
            parts.append(f"支出（明细） {fmt_money(n['outflow_raw'])}")
        if "not_counted" in n:
            parts.append(f"不计收支 {fmt_money(n['not_counted'])}")
    elif sid == "boc":
        if "debit" in n:
            parts.append(f"借方 {fmt_money(n['debit'])}")
        if "credit" in n:
            parts.append(f"贷方 {fmt_money(n['credit'])}")
    if not parts or (len(parts) == 1 and s["records"] is not None):
        for k, v in n.items():
            if k in {"cleaned_inflow", "cleaned_outflow", "records"}:
                continue
            parts.append(f"{SOURCE_STAT_LABELS.get(k, k)} {fmt_money(v)}")
    return " · ".join(parts) if parts else "—"


def source_clean_summary(s: dict, model: dict) -> str:
    n = s["nums"]
    sid = s["id"]
    h = model["headline"]
    if sid == "wechat":
        p: list[str] = []
        if "refunds" in n:
            p.append(f"退款 {fmt_money(n['refunds'])} 冲减支出")
        if "net_expense" in n:
            p.append(f"净支出 {fmt_money(n['net_expense'])}")
        if "neutral" in n:
            p.append(f"提现等中性 {fmt_money(n['neutral'])} 属内部流转")
        return "；".join(p) if p else "—"
    if sid == "alipay":
        p = []
        if "refunds" in n:
            net = n.get("outflow_net", n.get("outflow_raw", Decimal("0")) - n["refunds"])
            p.append(f"退款 {fmt_money(n['refunds'])} 冲减 → 净支出 {fmt_money(net)}")
        elif "outflow_net" in n:
            p.append(f"净支出 {fmt_money(n['outflow_net'])}")
        if "failed_repayments" in n:
            p.append(f"还款失败 {fmt_money(n['failed_repayments'])} 不计")
        return "；".join(p) if p else "—"
    if sid == "boc":
        p = []
        if h["deduped_bank_rows"]:
            p.append(f"剔除重复 / 内部流转 {h['deduped_bank_rows']:,} 行")
        if h.get("bank_net_change") is not None:
            p.append(f"银行净变动 {fmt_money(h['bank_net_change'])}")
        p.append("仅银行唯一外部收支并入总额")
        return "；".join(p)
    return "—"


def source_included(s: dict) -> str:
    n = s["nums"]
    if "cleaned_inflow" in n and "cleaned_outflow" in n:
        return f"收入 {fmt_money(n['cleaned_inflow'])} · 支出 {fmt_money(n['cleaned_outflow'])}"
    return "见合计（摘要未按源拆分）"


def build_source_cards(model: dict) -> str:
    sources = model["sources"]
    if not sources:
        return '<div class="empty">摘要未提供来源信息（meta.sources）。</div>'
    meta_notes = as_dict(model["raw_meta"].get("source_notes"))
    cards: list[str] = []
    for s in sources:
        sid = s["id"]
        n = s["nums"]
        badge = SOURCE_BADGES.get(sid, "来源")
        badge_src = sid if sid in SOURCE_BADGES else "other"
        stats: list[tuple[str, str]] = []
        if s["records"] is not None:
            stats.append(("记录数", f"{s['records']:,} 笔"))
        if sid in SOURCE_STAT_ORDER:
            for k in SOURCE_STAT_ORDER[sid]:
                if k in n:
                    stats.append((SOURCE_STAT_LABELS.get(k, k), fmt_yuan(n[k])))
                if sid == "boc" and k == "credit" and "debit" in n:
                    stats.append(("账面净变动（贷方 − 借方）", fmt_yuan(n["credit"] - n["debit"])))
        else:
            for k, v in n.items():
                if k in {"cleaned_inflow", "cleaned_outflow"}:
                    continue
                stats.append((SOURCE_STAT_LABELS.get(k, k), fmt_yuan(v)))
            for k in ("cleaned_inflow", "cleaned_outflow"):
                if k in n:
                    stats.append((SOURCE_STAT_LABELS.get(k, k), fmt_yuan(n[k])))
        note = s["notes"] or as_str(meta_notes.get(sid)) or SOURCE_DEFAULT_NOTES.get(sid, "")
        file_html = f'<p class="source-file" title="{e(s["file"])}">{e(s["file"])}</p>' if s["file"] else ""
        stats_html = "".join(f"<div><dt>{e(k)}</dt><dd>{e(v)}</dd></div>" for k, v in stats)
        note_html = f'<p class="source-note">{e(note).replace(chr(10), "<br>")}</p>' if note else ""
        cards.append(
            f'<article class="source-card">'
            f'<div class="source-head"><span class="source-badge" data-src="{e(badge_src)}">{e(badge)}</span><h3>{e(s["name"])}</h3></div>'
            f"{file_html}"
            f'<dl class="stat-list">{stats_html}</dl>'
            f"{note_html}"
            f"</article>"
        )
    return '<div class="source-grid">' + "".join(cards) + "</div>"


def build_source_notes_md(model: dict) -> list[str]:
    meta_notes = as_dict(model["raw_meta"].get("source_notes"))
    out: list[str] = []
    for s in model["sources"]:
        note = s["notes"] or as_str(meta_notes.get(s["id"])) or SOURCE_DEFAULT_NOTES.get(s["id"], "")
        if note:
            out.append(f"- **{md(s['name'])}**：{md(note)}")
    return out


def table_key_metrics(model: dict) -> dict:
    h = model["headline"]
    hp = h["present"]
    inc = h["external_income"]
    exp = h["external_expense"]
    rows: list[list[Cell]] = []

    def add(label: str, value: Cell, note: str) -> None:
        rows.append([tc(label), value, tc(note)])

    add("外部收入", yuan_cell(inc), "最终纳入报告的现金流入（不含退款与内部流转）")
    add("外部支出", yuan_cell(exp), "最终纳入报告的现金流出（已冲减退款）")
    add("净结余", yuan_cell(h["net_surplus"]), "外部收入 − 外部支出")
    add("储蓄率", pct_cell(h["savings_rate_pct"]), "净结余 ÷ 外部收入" if h["savings_rate_pct"] is not None else "外部收入为 0，储蓄率不适用")
    if "family_support" in hp or h["family_support"] != 0:
        note = f"占收入 {fmt_pct(h['family_support'] / inc * 100)}" if inc > 0 else "收入为 0，占比不适用"
        add("家庭支持", yuan_cell(h["family_support"]), note)
    if "research_income" in hp or h["research_income"] != 0:
        note = f"占收入 {fmt_pct(h['research_income'] / inc * 100)}；劳务/补助性质" if inc > 0 else "劳务/补助性质"
        add("科研劳务 / 补助", yuan_cell(h["research_income"]), note)
    if "reimbursement" in hp or h["reimbursement"] != 0:
        note = f"占收入 {fmt_pct(h['reimbursement'] / inc * 100)}；垫付返还性质" if inc > 0 else "垫付返还性质"
        add("报销回款", yuan_cell(h["reimbursement"]), note)
    if h.get("disposable_income") is not None:
        note = h.get("disposable_note") or "外部收入 − 报销回款（可支配口径）"
        add("可支配收入", yuan_cell(h["disposable_income"]), note)
    if h.get("disposable_surplus") is not None:
        note = "可支配收入 − 外部支出"
        if h["disposable_surplus"] < 0:
            note += "（为负，日常可支配收入不足以覆盖支出）"
        add("可支配结余", yuan_cell(h["disposable_surplus"]), note)
    if "refund_total" in hp or h["refund_total"] != 0:
        add("退款冲减", yuan_cell(h["refund_total"]), "已冲减外部支出，不计收入")
    if "internal_transfer_total" in hp or h["internal_transfer_total"] != 0:
        add("内部流转合计", yuan_cell(h["internal_transfer_total"]), "提现、花呗还款、银行重复卡支付等，不计收支")
    if "withdrawal_fee" in hp or h["withdrawal_fee"] != 0:
        add("提现手续费", yuan_cell(h["withdrawal_fee"]), "微信零钱提现手续费（金融服务支出）")
    if h.get("bank_net_change") is not None:
        add("银行账面净变动", yuan_cell(h["bank_net_change"]), "银行贷方 − 借方；不等同于净结余")
    if h["record_count"] is not None:
        add("清洗后记录数", count_cell(h["record_count"], " 笔"), "纳入总账的外部交易行数（不含纯内部流转）")
    if h["deduped_bank_rows"] is not None:
        add("银行重复剔除行数", count_cell(h["deduped_bank_rows"], " 行"), "与平台卡支付匹配后从银行侧剔除")
    return make_table([("指标", False), ("数值", True), ("说明", False)], rows, cls="t-mid")


def table_raw_vs_clean(model: dict) -> Optional[dict]:
    sources = model["sources"]
    if not sources:
        return None
    meta_notes = as_dict(model["raw_meta"].get("source_notes"))
    rows: list[list[Cell]] = []
    for s in sources:
        file_part = f"（{s['file']}）" if s["file"] else ""
        name_h = f'<span class="cell-strong">{e(s["name"])}</span>'
        if s["file"]:
            name_h += f'<span class="cell-sub">{e(s["file"])}</span>'
        name_cell = hc(name_h, f"**{md(s['name'])}**{md(file_part)}")
        raw_txt = source_raw_summary(s)
        clean_txt = source_clean_summary(s, model)
        note = s["notes"] or as_str(meta_notes.get(s["id"])) or ""
        clean_h = e(clean_txt)
        clean_m = md(clean_txt)
        if note:
            clean_h += f'<span class="cell-sub">{e(note)}</span>'
            clean_m += f"<br>{md(note)}"
        inc_txt = source_included(s)
        rows.append([name_cell, tc(raw_txt), hc(clean_h, clean_m), tc(inc_txt)])
    h = model["headline"]
    foot = [
        strong_text("合计"),
        tc("—"),
        strong_text("外部收入 − 外部支出 = 净结余"),
        hc(
            f"收入 <strong>{e(fmt_yuan(h['external_income']))}</strong> · 支出 <strong>{e(fmt_yuan(h['external_expense']))}</strong>（净结余 <strong>{e(fmt_yuan(h['net_surplus']))}</strong>）",
            f"**收入 {fmt_yuan(h['external_income'])} · 支出 {fmt_yuan(h['external_expense'])}（净结余 {fmt_yuan(h['net_surplus'])}）**",
        ),
    ]
    headers = [("来源", False), ("原始汇总（元）", False), ("清洗调整", False), ("纳入报告的金额（元）", False)]
    return make_table(headers, rows, foot, cls="t-wide")


def table_quality(model: dict) -> Optional[dict]:
    q = model["quality"]
    if not q:
        return None
    rows = [[tc(it["issue"] or "—"), tc(it["impact"] or "—"), tc(it["handling"] or "—")] for it in q]
    return make_table([("问题", False), ("影响", False), ("处理方式", False)], rows, cls="t-wide")


def table_monthly(model: dict) -> Optional[dict]:
    monthly = model["monthly"]
    if not monthly:
        return None
    h = model["headline"]
    show_family = any(m["family_support"] != 0 for m in monthly) or h["family_support"] != 0
    show_research = any(m["research"] != 0 for m in monthly) or h["research_income"] != 0
    show_reimb = any(m["reimbursement"] != 0 for m in monthly) or h["reimbursement"] != 0
    headers: list[tuple[str, bool]] = [("月份", False), ("收入（元）", True), ("支出（元）", True), ("净额（元）", True)]
    if show_family:
        headers.append(("家庭支持（元）", True))
    if show_research:
        headers.append(("科研劳务（元）", True))
    if show_reimb:
        headers.append(("报销回款（元）", True))
    rows: list[list[Cell]] = []
    for m in monthly:
        cls = "pos" if m["net"] > 0 else ("neg" if m["net"] < 0 else "")
        row: list[Cell] = [tc(m["month"]), money_cell(m["income"]), money_cell(m["expense"]), money_cell(m["net"], signed=True, cls=cls)]
        if show_family:
            row.append(money_cell(m["family_support"]))
        if show_research:
            row.append(money_cell(m["research"]))
        if show_reimb:
            row.append(money_cell(m["reimbursement"]))
        rows.append(row)
    t_inc = sum((m["income"] for m in monthly), Decimal("0"))
    t_exp = sum((m["expense"] for m in monthly), Decimal("0"))
    t_net = sum((m["net"] for m in monthly), Decimal("0"))
    foot: list[Cell] = [strong_text("合计"), strong_money(t_inc), strong_money(t_exp), strong_money(t_net, signed=True)]
    if show_family:
        foot.append(strong_money(sum((m["family_support"] for m in monthly), Decimal("0"))))
    if show_research:
        foot.append(strong_money(sum((m["research"] for m in monthly), Decimal("0"))))
    if show_reimb:
        foot.append(strong_money(sum((m["reimbursement"] for m in monthly), Decimal("0"))))
    return make_table(headers, rows, foot, cls="t-wide")


def fmt_subcats(subs: Sequence[dict], max_items: int = 8) -> str:
    parts: list[str] = []
    for s in list(subs)[:max_items]:
        seg = as_str(s.get("name")) or "未命名"
        if s.get("amount"):
            seg += f" {fmt_money(s['amount'])}"
            if s.get("count") is not None:
                seg += f"（{fmt_count(s['count'])} 笔）"
        parts.append(seg)
    if len(subs) > max_items:
        parts.append(f"等共 {len(subs)} 项")
    return " · ".join(parts)


def table_categories(cats: list[dict], kind: str) -> Optional[dict]:
    if not cats:
        return None
    title = "收入分类（含二级）" if kind == "income" else "支出分类（含二级）"
    headers = [("排名", False), (title, False), ("金额（元）", True), ("占比", True), ("笔数", True)]
    rows: list[list[Cell]] = []
    for i, c in enumerate(cats, start=1):
        rank_h = f'<span class="rank rank-top">{i:02d}</span>' if i <= 3 else f'<span class="rank">{i:02d}</span>'
        rank_cell = hc(rank_h, str(i))
        sub_txt = fmt_subcats(c.get("subcategories") or [])
        cat_h = f'<span class="cell-strong">{e(c["category"])}</span>'
        cat_m = f"**{md(c['category'])}**"
        if sub_txt:
            cat_h += f'<span class="subcats">{e(sub_txt)}</span>'
            cat_m += f"<br>{md(sub_txt)}"
        rows.append(
            [
                rank_cell,
                hc(cat_h, cat_m),
                money_cell(c["amount"]),
                pct_cell(c["share_pct"]),
                count_cell(c["count"]) if c["count"] is not None else dash_cell(),
            ]
        )
    all_counts = [c["count"] for c in cats if c["count"] is not None]
    total_count = sum(all_counts) if all_counts else None
    foot = [
        strong_text("合计"),
        tc("—"),
        strong_money(sum((c["amount"] for c in cats), Decimal("0"))),
        strong_pct(sum((c["share_pct"] for c in cats), Decimal("0"))),
        strong_count(total_count) if total_count is not None else dash_cell(),
    ]
    return make_table(headers, rows, foot, cls="t-wide")


def table_income_breakdown(model: dict) -> Optional[dict]:
    items = model["income_breakdown"]
    if not items:
        return None
    headers = [("分组", False), ("金额（元）", True), ("占比", True), ("笔数", True)]
    rows: list[list[Cell]] = []
    for it in items:
        sub_txt = fmt_subcats(it.get("subcategories") or [])
        cat_h = f'<span class="cell-strong">{e(it["category"])}</span>'
        cat_m = f"**{md(it['category'])}**"
        if sub_txt:
            cat_h += f'<span class="subcats">{e(sub_txt)}</span>'
            cat_m += f"<br>{md(sub_txt)}"
        rows.append([hc(cat_h, cat_m), money_cell(it["amount"]), pct_cell(it["share_pct"]), count_cell(it["count"]) if it["count"] is not None else dash_cell()])
    all_counts = [it["count"] for it in items if it["count"] is not None]
    foot = [
        strong_text("合计"),
        strong_money(sum((it["amount"] for it in items), Decimal("0"))),
        strong_pct(sum((it["share_pct"] for it in items), Decimal("0"))),
        strong_count(sum(all_counts)) if all_counts else dash_cell(),
    ]
    return make_table(headers, rows, foot, cls="t-mid")


def table_large_expenses(model: dict) -> Optional[dict]:
    items = model["large_expenses"]
    if not items:
        return None
    limit = 20
    shown = items[:limit]
    headers = [("日期", False), ("项目", False), ("类别", False), ("金额（元）", True), ("说明", False)]
    rows = [[tc(it["date"] or "—"), tc(it["name"]), tc(it["category"] or "—"), money_cell(it["amount"]), tc(it["note"] or "—", cls="muted")] for it in shown]
    foot = [strong_text("展示项合计"), tc("—"), tc("—"), strong_money(sum((it["amount"] for it in shown), Decimal("0"))), tc(f"共 {len(items)} 项" + (f"，展示前 {limit} 项" if len(items) > limit else ""), cls="muted")]
    return make_table(headers, rows, foot, cls="t-wide")


def table_subscriptions(model: dict) -> Optional[dict]:
    items = model["subscriptions"]
    if not items:
        return None
    headers = [("项目", False), ("年度累计（元）", True), ("笔数", True), ("说明", False)]
    rows = [[tc(it["name"]), money_cell(it["amount"]), count_cell(it["count"]) if it["count"] is not None else dash_cell(), tc(it["note"] or "—", cls="muted")] for it in items]
    all_counts = [it["count"] for it in items if it["count"] is not None]
    foot = [strong_text("合计"), strong_money(sum((it["amount"] for it in items), Decimal("0"))), strong_count(sum(all_counts)) if all_counts else dash_cell(), tc("—")]
    return make_table(headers, rows, foot, cls="t-mid")


def table_top_merchants(model: dict) -> Optional[dict]:
    items = model["top_merchants"]
    if not items:
        return None
    limit = model["max_merchants"]
    shown = items[:limit]
    exp = model["headline"]["external_expense"]
    headers = [("排名", False), ("商家", False), ("金额（元）", True), ("占外部支出", True), ("笔数", True), ("分类", False)]
    rows: list[list[Cell]] = []
    for i, it in enumerate(shown, start=1):
        rank_h = f'<span class="rank rank-top">{i:02d}</span>' if i <= 3 else f'<span class="rank">{i:02d}</span>'
        share = (it["amount"] / exp * Decimal(100)) if exp > 0 else None
        rows.append(
            [
                hc(rank_h, str(i)),
                tc(it["name"]),
                money_cell(it["amount"]),
                pct_cell(share) if share is not None else dash_cell(),
                count_cell(it["count"]) if it["count"] is not None else dash_cell(),
                tc(it["category"] or "—", cls="muted"),
            ]
        )
    sum_amt = sum((it["amount"] for it in shown), Decimal("0"))
    sum_share = (sum_amt / exp * Decimal(100)) if exp > 0 else None
    all_counts = [it["count"] for it in shown if it["count"] is not None]
    label = "前 " + str(len(shown)) + " 家合计" if len(items) > limit else "合计"
    foot = [
        strong_text(label),
        tc("—"),
        strong_money(sum_amt),
        strong_pct(sum_share) if sum_share is not None else dash_cell(),
        strong_count(sum(all_counts)) if all_counts else dash_cell(),
        tc("—"),
    ]
    return make_table(headers, rows, foot, cls="t-wide")


def table_recon_metrics(model: dict) -> Optional[dict]:
    rec = model["reconciliation"]
    if not rec["present"]:
        return None
    h = model["headline"]
    headers = [("项目", False), ("笔数 / 行数", True), ("金额（元）", True), ("说明", False)]
    rows: list[list[Cell]] = []
    if not model.get("has_bank_data"):
        rows.append([tc("银行流水对账"), dash_cell(), dash_cell(), tc("未提供银行流水；银行对账（余额连续性校验）未执行")])
        return make_table(headers, rows, cls="t-wide")
    rows.append([tc("银行流水总行数"), count_cell(rec["bank_rows"], " 行") if rec["bank_rows"] is not None else dash_cell(), dash_cell(), tc("原始银行流水行数")])
    rows.append([tc("银行借方合计"), dash_cell(), money_cell(rec["bank_debit"]) if rec["bank_debit"] is not None else dash_cell(), tc("原始借方（支出方向）")])
    rows.append([tc("银行贷方合计"), dash_cell(), money_cell(rec["bank_credit"]) if rec["bank_credit"] is not None else dash_cell(), tc("原始贷方（收入方向）")])
    ma = rec["matched_bank_to_alipay"]
    rows.append([tc("银行 → 支付宝匹配"), count_cell(ma["count"], " 笔") if ma["count"] is not None else dash_cell(), money_cell(ma["amount"]) if ma["amount"] is not None else dash_cell(), tc("同一笔卡支付保留支付宝侧明细")])
    mw = rec["matched_bank_to_wechat"]
    rows.append([tc("银行 → 微信匹配"), count_cell(mw["count"], " 笔") if mw["count"] is not None else dash_cell(), money_cell(mw["amount"]) if mw["amount"] is not None else dash_cell(), tc("同一笔卡支付保留微信侧明细")])
    rows.append([tc("未匹配银行流水"), count_cell(len(rec["unmatched_bank"]), " 行"), money_cell(rec["unmatched_total"]), tc("逐条见下表")])
    up = rec["unmatched_platform_card_payments"]
    rows.append([tc("平台卡支付未匹配"), count_cell(up["count"], " 笔") if up["count"] is not None else dash_cell(), money_cell(up["amount"]) if up["amount"] is not None else dash_cell(), tc("平台标记为银行卡支付但银行侧未匹配")])
    rows.append([tc("银行重复 / 内部流转剔除"), count_cell(h["deduped_bank_rows"], " 行") if h["deduped_bank_rows"] is not None else dash_cell(), dash_cell(), tc("不与外部收支重复计算")])
    if h.get("bank_net_change") is not None:
        rows.append([tc("银行账面净变动"), dash_cell(), money_cell(h["bank_net_change"]), tc("贷方 − 借方；不等同于净结余")])
    return make_table(headers, rows, cls="t-wide")


def table_internal_flows(model: dict) -> Optional[dict]:
    if not model["has_flows"]:
        return None
    h = model["headline"]
    flows = model["internal_flows"]
    wd = flows["wechat_withdrawal"]
    hb = flows["alipay_huabei_repayment"]
    dup = flows["bank_duplicate_payments"]
    headers = [("类型", False), ("笔数", True), ("金额（元）", True), ("说明", False)]
    rows: list[list[Cell]] = []
    if wd["present"]:
        amount = wd["gross"] if wd["gross"] is not None else wd["net"]
        note_parts = []
        if wd["net"] is not None:
            note_parts.append(f"到账 {fmt_money(wd['net'])}")
        if wd["fee"] is not None:
            note_parts.append(f"手续费 {fmt_money(wd['fee'])}")
        note = "、".join(note_parts) + "；内部流转，不计收入" if note_parts else "内部流转，不计收入"
        rows.append([tc("微信零钱提现（零钱 → 银行卡）"), count_cell(wd["count"], " 笔") if wd["count"] is not None else dash_cell(), money_cell(amount) if amount is not None else dash_cell(), tc(note)])
    if hb["present"]:
        rows.append([tc("支付宝花呗还款"), count_cell(hb["count"], " 笔") if hb["count"] is not None else dash_cell(), money_cell(hb["amount"]) if hb["amount"] is not None else dash_cell(), tc("成功还款按内部流转处理，不计支出")])
    if dup["present"]:
        rows.append([tc("银行重复卡支付（与平台匹配）"), count_cell(dup["count"], " 笔") if dup["count"] is not None else dash_cell(), money_cell(dup["amount"]) if dup["amount"] is not None else dash_cell(), tc("保留平台侧明细，银行侧剔除；不重复计入支出")])
    for ex in flows["extras"]:
        rows.append([tc("其他：" + ex["key"]), count_cell(ex["count"], " 笔") if ex["count"] is not None else dash_cell(), money_cell(ex["amount"]) if ex["amount"] is not None else dash_cell(), tc("内部流转，不计收支")])
    hp = h["present"]
    if "refund_total" in hp or h["refund_total"] != 0:
        rows.append([tc("退款冲减（合计）"), dash_cell(), money_cell(h["refund_total"]), tc("冲减外部支出，不计收入；不重复冲减")])
    if "withdrawal_fee" in hp or h["withdrawal_fee"] != 0:
        rows.append([tc("提现手续费"), dash_cell(), money_cell(h["withdrawal_fee"]), tc("计入金融服务支出；微信提现为中性交易，手续费需单列")])
    if "internal_transfer_total" in hp or h["internal_transfer_total"] != 0:
        rows.append([tc("内部流转合计"), dash_cell(), money_cell(h["internal_transfer_total"]), tc("提现、花呗还款、银行重复卡支付等，不计入外部收支")])
    if not rows:
        return None
    return make_table(headers, rows, cls="t-wide")


def table_unmatched_bank(model: dict) -> Optional[dict]:
    rec = model["reconciliation"]
    if not rec["present"] or not rec["unmatched_bank"]:
        return None
    limit = model["max_unmatched"]
    shown = rec["unmatched_bank"][:limit]
    headers = [("日期", False), ("金额（元）", True), ("交易对方", False), ("附言 / 摘要", False), ("未匹配原因", False)]
    rows = []
    for it in shown:
        rows.append([tc(it["date"] or "—"), money_cell(it["amount"]), tc(it["name"] or "—"), tc(it["memo"] or "—"), tc(it["reason"] or "—", cls="muted")])
    foot = [
        strong_text("合计"),
        strong_money(sum((it["amount"] for it in shown), Decimal("0"))),
        tc("—"),
        tc("—"),
        tc(f"共 {len(rec['unmatched_bank'])} 行" + (f"，展示前 {limit} 行" if len(rec["unmatched_bank"]) > limit else ""), cls="muted"),
    ]
    return make_table(headers, rows, foot, cls="t-wide")


def table_consistency(model: dict) -> dict:
    checks = model["checks"]
    headers = [("校验项", False), ("计算口径", False), ("报告值", True), ("对照值", True), ("差额", True), ("结果", False)]
    rows: list[list[Cell]] = []
    for c in checks:
        formula = c["formula"]
        if c["note"]:
            formula += f"（{c['note']}）"
        if c["status"] == "skip":
            left_c, right_c, diff_c = dash_cell(), dash_cell(), dash_cell()
            res = hc('<span class="pill pill-muted">无数据</span>', "无数据")
        else:
            left_c = tc(fmt_check_value(c["left"], c["kind"]), num=True)
            right_c = tc(fmt_check_value(c["right"], c["kind"]), num=True)
            diff_c = tc(fmt_check_diff(c["diff"], c["kind"]), num=True, cls=("neg" if c["status"] == "diff" else ""))
            if c["status"] == "ok":
                res = hc('<span class="pill pill-ok">通过</span>', "通过")
            else:
                res = hc('<span class="pill pill-bad">差异</span>', "差异")
        rows.append([tc(c["item"]), tc(formula, cls="muted"), left_c, right_c, diff_c, res])
    return make_table(headers, rows, cls="t-wide")


# ---------------------------------------------------------------------------
# 模型装配
# ---------------------------------------------------------------------------


def build_clean_sum(model: dict) -> Optional[dict]:
    if not model["has_cleaned"]:
        return None
    h = model["headline"]
    names = {s["id"]: s["name"] for s in model["sources"]}
    lines: list[tuple[str, str]] = []

    def one(label: str, key: str, head_val: Decimal) -> None:
        parts_h: list[str] = []
        parts_m: list[str] = []
        total = Decimal("0")
        for s in model["sources"]:
            val = s["nums"].get(key)
            if val is None:
                continue
            total += val
            parts_h.append(f"{e(s['name'])} <b>{e(fmt_yuan(val))}</b>")
            parts_m.append(f"{md(s['name'])} {fmt_yuan(val)}")
        diff = total - head_val
        ok = abs(diff) <= TOL
        if ok:
            badge_h = '<span class="pill pill-ok">一致</span>'
            badge_m = "一致"
        else:
            badge_h = f'<span class="pill pill-bad">差异 {e(fmt_yuan(diff))}</span>'
            badge_m = f"差异 {fmt_yuan(diff)}"
        h_str = f"<strong>{e(label)}</strong> = " + " + ".join(parts_h) + f" = <b>{e(fmt_yuan(total))}</b>（headline：<b>{e(fmt_yuan(head_val))}</b>；{badge_h}）"
        m_str = f"**{md(label)}** = " + " + ".join(parts_m) + f" = **{fmt_yuan(total)}**（headline：{fmt_yuan(head_val)}；{badge_m}）"
        lines.append((h_str, m_str))

    one("外部收入", "cleaned_inflow", h["external_income"])
    one("外部支出", "cleaned_outflow", h["external_expense"])
    h_rows = "".join(f'<span class="formula-row">{h_str}</span>' for h_str, _ in lines)
    m_rows = "  \n".join(m_str for _, m_str in lines)
    return {"h": f'<div class="formula">{h_rows}</div>', "m": m_rows}


def build_model(raw: dict, ctx: dict) -> dict:
    warnings: list[dict] = []
    raw_meta = as_dict(raw.get("meta"))
    raw_headline = as_dict(raw.get("headline"))

    # ---- 核心键存在性检查 ----
    core_types = {
        "meta": dict,
        "headline": dict,
        "monthly": list,
        "income_categories": list,
        "expense_categories": list,
        "top_merchants": list,
        "internal_flows": dict,
        "reconciliation": dict,
        "quality": list,
        "insights": list,
    }
    for key, typ in core_types.items():
        if key not in raw:
            warnings.append({"level": "warn", "text": f"summary.json 缺少核心键 `{key}`，报告按空数据兜底。"})
        elif not isinstance(raw.get(key), typ):
            warnings.append({"level": "warn", "text": f"summary.json 的 `{key}` 类型异常（期望 {typ.__name__}），报告按空数据兜底。"})

    # ---- meta / 年份 / 周期 / 账户 ----
    period_raw = as_dict(raw_meta.get("period"))
    period = {
        "start": as_str(period_raw.get("start")),
        "end": as_str(period_raw.get("end")),
        "bank_end": as_str(period_raw.get("bank_end")),
    }
    generated_at = as_str(raw_meta.get("generated_at"))
    if period["start"] and period["end"]:
        period_text = f"{period['start']} 至 {period['end']}"
        if period["bank_end"] and period["bank_end"] != period["end"]:
            period_text += f"（银行流水至 {period['bank_end']}）"
    elif period["start"] or period["end"]:
        period_text = period["start"] or period["end"]
    else:
        period_text = "统计区间未提供"
        warnings.append({"level": "warn", "text": "meta.period 缺失，封面统计区间显示为「统计区间未提供」。"})

    year = ""
    for cand in (period["start"], period["end"], generated_at):
        if len(cand) >= 4 and cand[:4].isdigit():
            year = cand[:4]
            break
    if not year:
        from datetime import datetime  # 局部导入，避免顶部依赖

        year = str(datetime.now().year)
        warnings.append({"level": "warn", "text": f"未能从 period / generated_at 识别年份，按当前年份 {year} 处理。"})
    try:
        next_year = str(int(year) + 1)
    except ValueError:
        next_year = "下一年度"

    generated_display = generated_at.replace("T", " ")[:16] if generated_at else "未提供"
    profile_raw = as_dict(raw_meta.get("profile"))
    profile = {
        "name_masked": mask_name(profile_raw.get("name")),
        "card_masked": mask_card(profile_raw.get("bank_card")),
    }
    is_mock = bool(
        raw_meta.get("is_mock")
        or raw_meta.get("mock")
        or raw.get("is_mock")
        or raw.get("mock")
        or "mock" in Path(str(ctx.get("summary_path", ""))).name.lower()
        or ctx.get("demo")
    )

    title = as_str(ctx.get("title")) or as_str(raw.get("title")) or as_str(raw_meta.get("title")) or f"{year} 年收支分析报告"
    sources = normalize_sources(raw_meta)
    if not sources:
        warnings.append({"level": "warn", "text": "meta.sources 缺失或为空，报告无法展示来源明细与原始汇总。"})
    headline = build_headline(raw_headline, warnings)
    monthly = normalize_monthly(raw.get("monthly"))
    total_hint_inc = headline["external_income"] if headline["external_income"] > 0 else None
    total_hint_exp = headline["external_expense"] if headline["external_expense"] > 0 else None
    income_categories = normalize_categories(raw.get("income_categories"), total_hint_inc)
    expense_categories = normalize_categories(raw.get("expense_categories"), total_hint_exp)
    top_merchants = normalize_merchants(raw.get("top_merchants"))
    flows = normalize_flows(raw.get("internal_flows"))
    recon = normalize_recon(raw.get("reconciliation"), sources)
    active_sources = [s for s in sources if s["records"] is None or s["records"] > 0]
    n_sources = len(active_sources)
    source_word = {1: "单源", 2: "双源", 3: "三源"}.get(n_sources, f"{n_sources} 源" if n_sources else "")
    has_bank_data = bool(
        (recon["bank_rows"] or 0) > 0
        or any(s["id"] == "boc" and (s["records"] or 0) > 0 for s in sources)
    )
    if has_bank_data:
        recon_title = f"{source_word}对账与去重" if source_word else "银行流水对账与去重"
        recon_short = f"{source_word}对账" if source_word else "银行流水对账"
        recon_lead = "银行是资金清算层，不是可简单加总的独立收支：内部流转、退款冲减与银行↔平台重复项如何处理，以及余额连续性校验结果。"
    else:
        recon_title = "平台账单核对与去重"
        recon_short = "平台账单核对"
        recon_lead = "本次未纳入银行流水：仅核对已提供的平台账单收支汇总、退款冲减与内部流转；银行对账未执行，不能据此判断银行余额是否连续。"
    eyebrow = f"个人财务复盘 · {source_word}账单合并" if source_word else "个人财务复盘 · 账单合并"
    subtitle = f"从原始账单到可执行预算：收入结构、支出结构、{recon_short}与关键洞察。"
    if active_sources:
        sources_lead = f"本次报告实际纳入 {n_sources} 个来源（{'、'.join(s['name'] for s in active_sources)}）的原始规模与覆盖范围，以及从原始汇总到分析口径的调整过程。"
    else:
        sources_lead = "摘要未提供来源明细，无法展示各来源原始规模、覆盖范围与口径调整。"
    quality = normalize_quality(raw.get("quality"))
    supplied_insights = normalize_insights(raw.get("insights"))

    # 银行净变动：headline 缺失时用 贷方 − 借方 兜底
    bank_net_change = opt_dec(raw_headline.get("bank_net_change"))
    if bank_net_change is None and recon["bank_credit"] is not None and recon["bank_debit"] is not None:
        bank_net_change = q2(recon["bank_credit"] - recon["bank_debit"])
    headline["bank_net_change"] = bank_net_change
    if headline["withdrawal_fee"] == 0:
        wd_fee = flows["wechat_withdrawal"]["fee"]
        if wd_fee:
            headline["withdrawal_fee"] = wd_fee

    # 来源 cleaned 合计
    has_cleaned = bool(active_sources) and all(("cleaned_inflow" in s["nums"] and "cleaned_outflow" in s["nums"]) for s in active_sources)
    cleaned_inflow_sum = sum((s["nums"].get("cleaned_inflow", Decimal("0")) for s in active_sources), Decimal("0")) if has_cleaned else None
    cleaned_outflow_sum = sum((s["nums"].get("cleaned_outflow", Decimal("0")) for s in active_sources), Decimal("0")) if has_cleaned else None

    # 扩展字段
    income_breakdown = normalize_breakdown(raw.get("income_breakdown"), total_hint_inc)
    campus_items, campus_note = normalize_campus(raw.get("campus_vs_offcampus"))
    large_expenses = normalize_large_expenses(raw.get("large_expenses") or raw.get("one_off_expenses"))
    subscriptions = normalize_subscriptions(raw.get("subscriptions"))
    subscriptions_source = "summary"
    if not subscriptions:
        subscriptions = derive_subscriptions(expense_categories)
        subscriptions_source = "derived" if subscriptions else "none"

    biggest_finding = as_str(raw_headline.get("biggest_finding") or raw.get("biggest_finding"))
    biggest_finding_detail = as_str(raw_headline.get("biggest_finding_detail") or raw.get("biggest_finding_detail"))

    model: dict[str, Any] = {
        "raw": raw,
        "raw_meta": raw_meta,
        # records=0 的占位来源（例如空的银行文件）不参与来源计数与标题口径。
        "sources": active_sources,
        "period": period,
        "period_text": period_text,
        "year": year,
        "next_year": next_year,
        "generated_at": generated_at,
        "generated_display": generated_display,
        "profile": profile,
        "is_mock": is_mock,
        "title": title,
        "eyebrow": eyebrow,
        "subtitle": subtitle,
        "source_word": source_word,
        "has_bank_data": has_bank_data,
        "recon_title": recon_title,
        "recon_lead": recon_lead,
        "sources_lead": sources_lead,
        "headline": headline,
        "monthly": monthly,
        "income_categories": income_categories,
        "expense_categories": expense_categories,
        "top_merchants": top_merchants,
        "internal_flows": flows,
        "reconciliation": recon,
        "quality": quality,
        "income_breakdown": income_breakdown,
        "campus": campus_items,
        "campus_note": campus_note,
        "large_expenses": large_expenses,
        "subscriptions": subscriptions,
        "subscriptions_source": subscriptions_source,
        "biggest_finding": biggest_finding,
        "biggest_finding_detail": biggest_finding_detail,
        "has_cleaned": has_cleaned,
        "cleaned_inflow_sum": cleaned_inflow_sum,
        "cleaned_outflow_sum": cleaned_outflow_sum,
        "warnings": warnings,
        "max_merchants": int(ctx.get("max_merchants", 12)),
        "max_unmatched": int(ctx.get("max_unmatched", 20)),
    }

    model["has_flows"] = bool(
        flows["present"]
        or headline["internal_transfer_total"] != 0
        or headline["refund_total"] != 0
        or headline["withdrawal_fee"] != 0
    )

    # 洞察：优先 summary.insights，否则自动归纳
    auto_insights = not supplied_insights
    insights = supplied_insights if supplied_insights else build_auto_insights(model)
    model["insights"] = insights
    model["auto_insights"] = auto_insights

    # 预算、行动、摘要
    model["budget"] = build_budget(model, warnings)
    model["actions"] = build_actions(model)
    model["finding"] = build_finding(model)
    model["exec_bullets"] = build_exec_bullets(model)
    model["income_intro"] = build_income_intro(model)
    model["expense_intro"] = build_expense_intro(model)
    model["sources_intro"] = build_sources_intro(model)
    model["disposable_callout"] = build_disposable_callout(model)
    model["balance_check"] = build_balance_check(model)
    model["security_note"] = build_security_note(model)
    model["scope_items"] = build_scope_items(model)
    model["limitations"] = build_limitations(model)
    model["privacy_note"] = build_privacy_note(model)
    model["clean_sum"] = build_clean_sum(model)

    # 对账状态
    balance_status = recon["balance_check"].get("status")
    balance_detail = recon["balance_check"].get("detail") or ""
    if balance_status == "passed":
        label = f"{source_word}闭环校验通过" if source_word else "银行余额连续性校验通过"
        status = {"cls": "ok", "icon": "✓", "label": label, "detail": balance_detail or "外部收支与银行/平台流转差额已解释（详见 summary.reconciliation）。"}
    elif balance_status == "failed":
        label = f"{source_word}闭环校验存在差异" if source_word else "银行余额连续性校验存在差异"
        status = {"cls": "bad", "icon": "!", "label": label, "detail": balance_detail or "存在未能解释的差额，请查看对账总览、未匹配银行流水与数据质量。"}
    elif balance_status == "not_applicable":
        label = "银行对账未执行" if has_bank_data else "银行对账未执行（未提供银行流水）"
        status = {"cls": "neutral", "icon": "—", "label": label, "detail": balance_detail or NO_BANK_BALANCE_DETAIL}
    else:
        status = {"cls": "unknown", "icon": "?", "label": "摘要未提供闭环校验结论", "detail": balance_detail or "summary.reconciliation.balance_check 缺失或缺少有效结论，无法判断是否闭环；请以对账总览与未匹配清单为准。"}
    chips: list[tuple[str, str]] = []
    if has_bank_data and headline.get("bank_net_change") is not None:
        chips.append(("银行净变动", fmt_yuan(headline["bank_net_change"])))
    if has_bank_data and recon["present"]:
        chips.append(("未匹配银行", f"{len(recon['unmatched_bank'])} 行 / {fmt_yuan(recon['unmatched_total'])}"))
        if recon["unmatched_platform_card_payments"]["count"] is not None:
            chips.append(("平台卡支付未匹配", f"{recon['unmatched_platform_card_payments']['count']} 笔 / {fmt_yuan(recon['unmatched_platform_card_payments']['amount'] or 0)}"))
    status["chips"] = chips
    model["recon_status"] = status

    # 一致性校验（追加警告）
    checks = build_checks(model)
    for c in checks:
        if c["status"] == "diff":
            warnings.append(
                {
                    "level": "danger",
                    "text": f"数据一致性校验未通过：{c['item']}（{fmt_check_value(c['left'], c['kind'])} vs {fmt_check_value(c['right'], c['kind'])}，差额 {fmt_check_diff(c['diff'], c['kind'])}）。请核对 summary.json 与数据生成脚本。",
                }
            )
    model["checks"] = checks
    c_h, c_m, c_ok = build_consistency_summary(checks)
    model["consistency_ok"] = c_ok
    model["consistency_summary"] = (c_h, c_m)

    # 表格
    model["tables"] = {
        "key_metrics": table_key_metrics(model),
        "raw_vs_clean": table_raw_vs_clean(model),
        "quality": table_quality(model),
        "monthly": table_monthly(model),
        "income_categories": table_categories(income_categories, "income"),
        "expense_categories": table_categories(expense_categories, "expense"),
        "income_breakdown": table_income_breakdown(model),
        "large_expenses": table_large_expenses(model),
        "subscriptions": table_subscriptions(model),
        "top_merchants": table_top_merchants(model),
        "recon_metrics": table_recon_metrics(model),
        "internal_flows": table_internal_flows(model),
        "unmatched_bank": table_unmatched_bank(model),
        "consistency": table_consistency(model),
    }

    # 复现命令（需要最终 basename）
    model["repro_command"] = ctx.get("repro_command", "")

    # 页脚
    n_src = len(sources)
    model["footer_meta"] = f"{title} · 统计区间 {period_text} · 生成于 {generated_display} · 数据源 summary.json（{n_src} 个来源）"
    return model


# ---------------------------------------------------------------------------
# HTML 渲染
# ---------------------------------------------------------------------------


def render_headline_cards(model: dict) -> str:
    h = model["headline"]
    inc, exp, net, sr = h["external_income"], h["external_expense"], h["net_surplus"], h["savings_rate_pct"]
    cards: list[str] = []

    # 外部收入
    sub_parts = [f"月均 {fmt_yuan(inc / 12)}"]
    if inc > 0 and h["family_support"] > 0:
        sub_parts.append(f"家庭支持占 {fmt_pct(h['family_support'] / inc * 100)}")
    if h.get("disposable_income") is not None:
        sub_parts.append(f"可支配收入 {fmt_yuan(h['disposable_income'])}")
    cards.append(
        f'<article class="kpi kpi-income">'
        f'<div class="kpi-label">外部收入<span class="kpi-tag">已剔除退款与内部流转</span></div>'
        f'<div class="kpi-value">{e(fmt_yuan(inc))}</div>'
        f'<div class="kpi-sub">{e(" · ".join(sub_parts))}</div>'
        f"</article>"
    )

    # 外部支出
    sub_parts = [f"月均 {fmt_yuan(exp / 12)}"]
    if h["refund_total"] > 0:
        sub_parts.append(f"退款冲减 {fmt_yuan(h['refund_total'])}")
    if h["withdrawal_fee"] > 0:
        sub_parts.append(f"提现手续费 {fmt_yuan(h['withdrawal_fee'])}")
    cards.append(
        f'<article class="kpi kpi-expense">'
        f'<div class="kpi-label">外部支出<span class="kpi-tag">已冲减退款</span></div>'
        f'<div class="kpi-value">{e(fmt_yuan(exp))}</div>'
        f'<div class="kpi-sub">{e(" · ".join(sub_parts))}</div>'
        f"</article>"
    )

    # 净结余
    net_cls = "kpi kpi-net" + (" kpi-negative" if net < 0 else "")
    if net < 0:
        sub = f"净流出：支出超过收入 {fmt_yuan(abs(net))}，请关注资金缺口来源"
    elif exp > 0:
        sub = f"收入 − 支出；结余约相当于 {fmt_money(net / exp * 12)} 个月支出"
    else:
        sub = "收入 − 支出"
    cards.append(
        f'<article class="{net_cls}">'
        f'<div class="kpi-label">净结余<span class="kpi-tag">外部收入 − 外部支出</span></div>'
        f'<div class="kpi-value">{e(fmt_yuan(net))}</div>'
        f'<div class="kpi-sub">{e(sub)}</div>'
        f"</article>"
    )

    # 储蓄率
    if sr is None:
        sr_val, sr_sub = "—", "外部收入为 0，无法计算储蓄率"
        sr_cls = "kpi kpi-savings"
    else:
        sr_val = fmt_pct(sr)
        if sr >= 0:
            sr_sub = f"每 100 元收入结余约 {fmt_money(sr)} 元"
        else:
            sr_sub = f"每 100 元收入净流出约 {fmt_money(abs(sr))} 元"
        sr_cls = "kpi kpi-savings" + (" kpi-negative" if sr < 0 else "")
    cards.append(
        f'<article class="{sr_cls}">'
        f'<div class="kpi-label">储蓄率<span class="kpi-tag">净结余 ÷ 外部收入</span></div>'
        f'<div class="kpi-value">{e(sr_val)}</div>'
        f'<div class="kpi-sub">{e(sr_sub)}</div>'
        f"</article>"
    )
    return '<div class="kpi-grid">' + "".join(cards) + "</div>"


def render_finding(model: dict) -> str:
    f = model["finding"]
    detail_html = f'<p class="finding-detail">{e(f["detail"])}</p>' if f.get("detail") else ""
    ev_html = f'<span class="evidence">数据依据：{e(f["evidence"])}</span>' if f.get("evidence") else ""
    return (
        f'<div class="finding">'
        f'<div class="finding-label">{e(f["label"])}</div>'
        f'<h3>{e(f["title"])}</h3>'
        f"{detail_html}{ev_html}"
        f"</div>"
    )


def render_recon_status(model: dict) -> str:
    st = model["recon_status"]
    chips = "".join(f'<span class="recon-chip">{e(k)} <b>{e(v)}</b></span>' for k, v in st["chips"])
    chips_html = f'<div class="recon-meta">{chips}</div>' if chips else ""
    return (
        f'<div class="recon-card {e(st["cls"])}">'
        f'<span class="recon-icon" aria-hidden="true">{e(st["icon"])}</span>'
        f'<div class="recon-body">'
        f'<p class="recon-label">{e(st["label"])}</p>'
        f'<p class="recon-detail">{e(st["detail"])}</p>'
        f"{chips_html}"
        f"</div>"
        f"</div>"
    )


def render_insights(model: dict) -> str:
    ins = model["insights"]
    if not ins:
        return '<div class="empty">摘要未提供洞察数据，且现有数据不足以自动归纳。</div>'
    cards: list[str] = []
    for i, it in enumerate(ins, start=1):
        title_html = f"<h3>{e(it['title'])}</h3>" if it.get("title") else ""
        detail_html = f"<p>{e(it['detail'])}</p>" if it.get("detail") else ""
        ev_html = ""
        if it.get("evidence"):
            ev_html = f'<span class="evidence-label">数据依据</span><span class="evidence">{e(it["evidence"])}</span>'
        cards.append(
            f'<article class="insight">'
            f'<span class="insight-no">INSIGHT {i:02d}</span>'
            f"{title_html}{detail_html}{ev_html}"
            f"</article>"
        )
    note = ""
    if model.get("auto_insights"):
        note = '<p class="note-line">注：摘要未提供 insights 字段，以上要点由渲染器根据 summary.json 数据自动归纳，已尽量标注依据。</p>'
    return '<div class="insight-grid">' + "".join(cards) + "</div>" + note


def render_budget_section(model: dict) -> str:
    b = model["budget"]
    if b["mode"] == "empty" or not b.get("rows"):
        return '<div class="empty">支出分类数据为空或为 0，无法生成预算建议；请先核对 summary.json 的 expense_categories 与 external_expense。</div>'
    parts: list[str] = []
    for h_str, _ in b.get("notes", []):
        parts.append(f'<p class="section-note">{h_str}</p>')
    parts.append(render_html_table(b["table"]))
    if b.get("coverage_note"):
        parts.append(f'<p class="note-line">{b["coverage_note"][0]}</p>')
    if b.get("scenario"):
        h_str, _ = b["scenario"]
        parts.append(f'<div class="callout callout-info"><p class="callout-title">情景测算</p><p>{h_str}</p></div>')
    if model["actions"]:
        parts.append('<h4 class="subhead">行动清单</h4>')
        parts.append('<ul class="action-list">' + "".join(f"<li>{h_str}</li>" for h_str, _ in model["actions"]) + "</ul>")
    return "\n".join(parts)


def render_campus_section(model: dict) -> str:
    items = model["campus"]
    if not items:
        return ""
    rows = sorted(items, key=lambda x: x["amount"], reverse=True)
    colors = []
    for item in rows:
        if "校园" in item["category"] and "校外" not in item["category"]:
            colors.append(C_INCOME)
        elif "校外" in item["category"]:
            colors.append(C_EXPENSE)
        else:
            colors.append(C_NET)
    svg, caption = svg_category_chart(rows, max_items=10, merge_rest=False, colors=colors, default_color=C_NET)
    legend = ""
    for item, color in zip(rows, colors):
        legend += f'<span><i style="background:{color}"></i>{e(item["category"])}</span>'
    table_rows: list[list[Cell]] = []
    for item in rows:
        table_rows.append([tc(item["category"]), money_cell(item["amount"]), pct_cell(item["share_pct"]), count_cell(item["count"]) if item["count"] is not None else dash_cell()])
    total = sum((x["amount"] for x in rows), Decimal("0"))
    all_counts = [x["count"] for x in rows if x["count"] is not None]
    foot = [strong_text("合计"), strong_money(total), strong_pct(sum((x["share_pct"] for x in rows), Decimal("0"))), strong_count(sum(all_counts)) if all_counts else dash_cell()]
    table_spec = make_table([("分类", False), ("金额（元）", True), ("占比", True), ("笔数", True)], table_rows, foot, cls="t-mid")
    caption_html = f'<p class="note-line">{e(caption)}</p>' if caption else ""
    note_html = f'<p class="note-line">{e(model["campus_note"])}</p>' if model.get("campus_note") else ""
    return (
        '<div class="card chart-card">'
        '<div class="card-head"><h3>校园消费 vs 校外消费</h3>'
        f'<div class="legend">{legend}</div></div>'
        f'<div class="chart-scroll">{svg}</div>'
        '<p class="scroll-hint no-print">← 左右滑动查看完整图表 →</p>'
        f"{caption_html}{render_html_table(table_spec)}{note_html}"
        "</div>"
    )


def render_income_breakdown(model: dict) -> str:
    spec = model["tables"].get("income_breakdown")
    if not spec:
        return ""
    return (
        '<div class="card">'
        '<div class="card-head"><h3>收入构成明细</h3><span class="card-sub">按收入来源分组（summary.income_breakdown）</span></div>'
        f"{render_html_table(spec)}"
        "</div>"
    )


def render_large_expenses(model: dict) -> str:
    spec = model["tables"].get("large_expenses")
    if not spec:
        return ""
    note = "单笔金额较大或耐用品 / 一次性支出会显著抬高当期支出，不宜简单外推为月度常态；完整明细见账本。"
    if len(model["large_expenses"]) > 20:
        note += f" 共 {len(model['large_expenses'])} 项，表格仅展示前 20 项。"
    return (
        '<div class="card">'
        '<div class="card-head"><h3>大额与一次性支出</h3><span class="card-sub">单独列示，避免误判为月度常态</span></div>'
        f"{render_html_table(spec)}"
        f'<p class="note-line">{e(note)}</p>'
        "</div>"
    )


def render_subscriptions(model: dict) -> str:
    spec = model["tables"].get("subscriptions")
    if not spec:
        return ""
    if model["subscriptions_source"] == "derived":
        sub = "由支出二级分类名称中的会员 / 订阅 / 续费 / 网盘 / 视频 / 音乐等关键词自动归纳"
        note = "可能包含非自动续费支出（如单次观影、单次音乐购买），请以账单明细为准；若摘要提供 subscriptions 字段，将优先使用。"
    else:
        sub = "来自 summary.subscriptions"
        note = "建议逐项确认是否仍在使用，并核对自动续费扣款。"
    return (
        '<div class="card">'
        f'<div class="card-head"><h3>订阅 / 自动续费类支出</h3><span class="card-sub">{e(sub)}</span></div>'
        f"{render_html_table(spec)}"
        f'<p class="note-line">{e(note)}</p>'
        "</div>"
    )


def render_source_cards_parts(model: dict) -> str:
    return build_source_cards(model)


def render_repro_html(model: dict) -> str:
    return f'<code class="repro">{e(model["repro_command"])}</code>'


def build_placeholders(model: dict) -> dict[str, str]:
    tables = model["tables"]
    h = model["headline"]
    rec = model["reconciliation"]
    placeholder: dict[str, str] = {}

    # 顶部
    if model["is_mock"]:
        placeholder["MOCK_BANNER"] = '<div class="mock-banner" role="alert"><span>MOCK 示例数据</span>全部交易为虚构合成数据，仅用于功能演示，不代表真实账单结论</div>'
    else:
        placeholder["MOCK_BANNER"] = ""
    placeholder["EYEBROW"] = e(model["eyebrow"])
    placeholder["TITLE"] = e(model["title"])
    placeholder["SUBTITLE"] = e(model["subtitle"])
    placeholder["RECON_TITLE"] = e(model["recon_title"])
    placeholder["RECON_LEAD"] = e(model["recon_lead"])
    placeholder["SOURCES_LEAD"] = e(model["sources_lead"])
    placeholder["YEAR"] = e(model["year"])
    placeholder["NEXT_YEAR"] = e(model["next_year"])
    placeholder["COVER_META"] = "".join(
        f'<li class="meta-item"><span class="meta-k">{e(k)}</span><span class="meta-v">{e(v)}</span></li>'
        for k, v in [
            ("统计区间", model["period_text"]),
            ("账户", model["profile"]["name_masked"] + (" · 储蓄卡 " + model["profile"]["card_masked"] if model["profile"]["card_masked"] not in ("未提供", "") else "")),
            ("生成时间", model["generated_display"]),
            ("数据来源", "、".join(s["name"] for s in model["sources"]) + (f"（{len(model['sources'])} 个来源）" if model["sources"] else "未提供")),
        ]
        if v
    )

    # 数据提示
    warnings = model["warnings"]
    if warnings:
        notice_html = "".join(f'<div class="notice notice-{e(w["level"])}">{e(w["text"])}</div>' for w in warnings)
        placeholder["DATA_NOTICES"] = f'<div class="notices">{notice_html}</div>'
    else:
        placeholder["DATA_NOTICES"] = ""

    # 01 一页结论
    placeholder["HEADLINE_CARDS"] = render_headline_cards(model)
    placeholder["BIG_FINDING"] = render_finding(model)
    placeholder["EXEC_BULLETS"] = "".join(f"<li>{h_str}</li>" for h_str, _ in model["exec_bullets"])
    placeholder["KEY_METRICS_TABLE"] = html_table_or_empty(tables.get("key_metrics"), "摘要未提供关键指标数据。")

    # 02 来源
    placeholder["SOURCES_INTRO"] = f'<p class="section-note">{model["sources_intro"][0]}</p>'
    placeholder["SOURCE_CARDS"] = build_source_cards(model)
    placeholder["RAW_VS_CLEAN_TABLE"] = html_table_or_empty(tables.get("raw_vs_clean"), "摘要未提供来源明细（meta.sources）。")
    clean_sum = model.get("clean_sum")
    placeholder["SOURCE_CLEAN_SUM"] = clean_sum["h"] if clean_sum else ""
    sec_h, _ = model["security_note"]
    placeholder["SECURITY_NOTE"] = (
        '<div class="callout callout-info"><p class="callout-title">加密 PDF 与隐私处理</p>'
        f"<p>{sec_h}</p></div>"
    )
    placeholder["QUALITY_TABLE"] = html_table_or_empty(tables.get("quality"), "摘要未列出数据质量条目。")

    # 03 收入
    placeholder["INCOME_INTRO"] = f'<p class="section-note">{model["income_intro"][0]}</p>'
    placeholder["MONTHLY_CHART"] = svg_monthly_chart(model["monthly"])
    placeholder["MONTHLY_TABLE"] = html_table_or_empty(tables.get("monthly"), "摘要未提供月度数据。")
    inc_svg, inc_cap = svg_category_chart(model["income_categories"], max_items=10, merge_rest=True, default_color=C_INCOME)
    inc_cap_html = f'<p class="note-line">{e(inc_cap)}</p>' if inc_cap else ""
    placeholder["INCOME_CHART"] = inc_svg + inc_cap_html
    placeholder["INCOME_TABLE"] = html_table_or_empty(tables.get("income_categories"), "摘要未提供收入分类数据。")
    dc = model.get("disposable_callout")
    if dc:
        placeholder["DISPOSABLE_CALLOUT"] = (
            f'<div class="callout {dc["class"]}"><p class="callout-title">可支配视角</p><p>{dc["h"]}</p></div>'
        )
    else:
        placeholder["DISPOSABLE_CALLOUT"] = ""
    placeholder["INCOME_BREAKDOWN"] = render_income_breakdown(model)

    # 04 支出
    placeholder["EXPENSE_INTRO"] = f'<p class="section-note">{model["expense_intro"][0]}</p>'
    exp_svg, exp_cap = svg_category_chart(model["expense_categories"], max_items=10, merge_rest=True, default_color=C_EXPENSE)
    exp_cap_html = f'<p class="note-line">{e(exp_cap)}</p>' if exp_cap else ""
    placeholder["EXPENSE_CHART"] = exp_svg + exp_cap_html
    placeholder["EXPENSE_TABLE"] = html_table_or_empty(tables.get("expense_categories"), "摘要未提供支出分类数据。")
    placeholder["LARGE_EXPENSES_SECTION"] = render_large_expenses(model)
    placeholder["SUBSCRIPTIONS_SECTION"] = render_subscriptions(model)
    placeholder["TOP_MERCHANTS_TABLE"] = html_table_or_empty(tables.get("top_merchants"), "摘要未提供商家排行数据。")
    if tables.get("top_merchants") and len(model["top_merchants"]) > model["max_merchants"]:
        placeholder["TOP_MERCHANTS_TABLE"] += (
            f'<p class="note-line">共 {len(model["top_merchants"])} 家商家，表格展示前 {model["max_merchants"]} 家；完整明细见 ledger.xlsx 与 summary.json。</p>'
        )
    placeholder["CAMPUS_SECTION"] = render_campus_section(model)

    # 05 对账
    placeholder["RECON_STATUS"] = render_recon_status(model)
    placeholder["RECON_METRICS_TABLE"] = html_table_or_empty(tables.get("recon_metrics"), "摘要未提供对账明细（reconciliation）。")
    placeholder["INTERNAL_FLOWS_TABLE"] = html_table_or_empty(tables.get("internal_flows"), "摘要未提供内部流转与退款数据。")
    if not rec["present"]:
        placeholder["UNMATCHED_BANK_TABLE"] = '<div class="empty">摘要未提供对账明细，无法列出未匹配银行流水。</div>'
    elif not model.get("has_bank_data"):
        placeholder["UNMATCHED_BANK_TABLE"] = '<div class="callout callout-info"><p class="callout-title">未提供银行流水，未执行银行对账</p><p>没有可列示的未匹配银行流水，也不能据此认定银行流水已全部匹配。</p></div>'
    elif not rec["unmatched_bank"]:
        placeholder["UNMATCHED_BANK_TABLE"] = '<div class="callout callout-ok"><p class="callout-title">未匹配银行流水为 0</p><p>所有银行流水均已匹配、归类或剔除；如存在平台侧未匹配卡支付，请见对账总览。</p></div>'
    else:
        placeholder["UNMATCHED_BANK_TABLE"] = render_html_table(tables["unmatched_bank"])
        if len(rec["unmatched_bank"]) > model["max_unmatched"]:
            placeholder["UNMATCHED_BANK_TABLE"] += (
                f'<p class="note-line">共 {len(rec["unmatched_bank"])} 行未匹配，表格展示前 {model["max_unmatched"]} 行；完整清单见 summary.json 与 ledger.xlsx。</p>'
            )
    bc = model.get("balance_check")
    if bc:
        placeholder["BALANCE_CHECK"] = (
            f'<div class="callout {bc["class"]}"><p class="callout-title">{e(bc["title"])}</p><p>{bc["h"]}</p></div>'
        )
    else:
        placeholder["BALANCE_CHECK"] = ""

    # 06 洞察与预算
    placeholder["INSIGHTS_BLOCK"] = render_insights(model)
    placeholder["BUDGET_SECTION"] = render_budget_section(model)

    # 07 附录
    placeholder["SCOPE_ITEMS"] = '<ol class="scope-list">' + "".join(f"<li>{h_str}</li>" for h_str, _ in model["scope_items"]) + "</ol>"
    placeholder["LIMITATIONS"] = '<ul class="limit-list">' + "".join(f"<li>{h_str}</li>" for h_str, _ in model["limitations"]) + "</ul>"
    consistency_summary_h = model["consistency_summary"][0]
    placeholder["CONSISTENCY_TABLE"] = (
        render_html_table(tables["consistency"])
        + f'<p class="note-line">{consistency_summary_h}</p>'
    )
    placeholder["REPRO_COMMAND"] = render_repro_html(model)
    placeholder["PRIVACY_NOTE"] = f'<p class="note-line">{model["privacy_note"][0]}</p>'
    placeholder["FOOTER_META"] = e(model["footer_meta"])
    return placeholder


def render_html(model: dict, template: str) -> str:
    placeholders = build_placeholders(model)
    out = template
    for key, val in placeholders.items():
        out = out.replace("{{" + key + "}}", val)
    leftover = sorted(set(PLACEHOLDER_RE.findall(out)))
    if leftover:
        print(f"[警告] 模板存在未提供内容的占位符，已置空：{', '.join(leftover)}", file=sys.stderr)
        for key in leftover:
            out = out.replace("{{" + key + "}}", "")
    return out


# ---------------------------------------------------------------------------
# Markdown 渲染
# ---------------------------------------------------------------------------


def md_section_heading(num: str, title: str) -> str:
    return f"## {num}、{title}"


def render_markdown(model: dict) -> str:
    tables = model["tables"]
    h = model["headline"]
    rec = model["reconciliation"]
    lines: list[str] = []

    def add(text: str = "") -> None:
        lines.append(text)

    # 标题与元信息
    add(f"# {model['title']}")
    add()
    if model["is_mock"]:
        add("> **MOCK 示例数据**：全部交易为虚构合成数据，仅用于功能演示，不代表真实账单结论。")
        add()
    add(f"- 统计区间：{model['period_text']}")
    acct = model["profile"]["name_masked"] + (f" · 储蓄卡 {model['profile']['card_masked']}" if model["profile"]["card_masked"] not in ("未提供", "") else "")
    add(f"- 账户：{acct}")
    add(f"- 生成时间：{model['generated_display']}")
    add(f"- 数据来源：{'、'.join(s['name'] for s in model['sources']) if model['sources'] else '未提供'}")
    add()
    if model["warnings"]:
        add(f"> **数据提示（{len(model['warnings'])} 条）**")
        add(">")
        for w in model["warnings"]:
            add(f"> - {w['text']}")
        add()
    add("> 本报告由 `render_report.py` 读取 `summary.json` 自动生成；所有数字来自摘要，未手工改写。Markdown 版与 HTML 版内容一致，图表数据以表格呈现。")
    add()

    # 一、一页结论
    add(md_section_heading("一", "一页结论"))
    add()
    add("| 外部收入 | 外部支出 | 净结余 | 储蓄率 |")
    add("| ---: | ---: | ---: | ---: |")
    add(f"| {fmt_yuan(h['external_income'])} | {fmt_yuan(h['external_expense'])} | {fmt_yuan(h['net_surplus'])} | {fmt_pct(h['savings_rate_pct'])} |")
    add()
    f = model["finding"]
    add(f"> **{f['label']}：{f['title']}**")
    if f.get("detail"):
        add(">")
        add(f"> {f['detail']}")
    if f.get("evidence"):
        add(">")
        add(f"> 数据依据：`{f['evidence']}`")
    add()
    add("**核心发现**")
    add()
    for i, (_, m_str) in enumerate(model["exec_bullets"], start=1):
        add(f"{i}. {m_str}")
    add()
    add("### 关键指标一览")
    add()
    add(md_table_or_empty(tables.get("key_metrics"), "摘要未提供关键指标数据。"))
    add()

    # 二、数据来源与可信度
    add(md_section_heading("二", "数据来源与可信度"))
    add()
    add(model["sources_intro"][1])
    add()
    add(md_table_or_empty(tables.get("raw_vs_clean"), "摘要未提供来源明细（meta.sources）。"))
    add()
    if model.get("clean_sum"):
        add(model["clean_sum"]["m"])
        add()
    if model["sources"]:
        notes = build_source_notes_md(model)
        if notes:
            add("**来源备注**")
            add()
            lines.extend(notes)
            add()
    sec_h, sec_m = model["security_note"]
    add(f"> **加密 PDF 与隐私处理**：{sec_m}")
    add()
    add("### 数据质量与已知问题")
    add()
    add(md_table_or_empty(tables.get("quality"), "摘要未列出数据质量条目。"))
    add()

    # 三、收入结构与月度趋势
    add(md_section_heading("三", "收入结构与月度趋势"))
    add()
    add(model["income_intro"][1])
    add()
    add("### 月度收入与支出")
    add()
    if model["monthly"]:
        add("（HTML 版为分组柱状图；以下为完整月度数据。）")
        add()
        add(md_table_or_empty(tables.get("monthly"), "摘要未提供月度数据。"))
    else:
        add("*摘要未提供月度数据。*")
    add()
    add("### 收入分类构成")
    add()
    if model["income_categories"]:
        add("（HTML 版为横向条形图；以下为完整分类与二级分类。）")
        add()
        add(md_table_or_empty(tables.get("income_categories"), "摘要未提供收入分类数据。"))
    else:
        add("*摘要未提供收入分类数据。*")
    add()
    dc = model.get("disposable_callout")
    if dc:
        add(f"> **可支配视角**：{dc['m']}")
        add()
    if tables.get("income_breakdown"):
        add("### 收入构成明细")
        add()
        add("按收入来源分组（`summary.income_breakdown`）。")
        add()
        add(render_md_table(tables["income_breakdown"]))
        add()

    # 四、支出结构与 Top 商家
    add(md_section_heading("四", "支出结构与 Top 商家"))
    add()
    add(model["expense_intro"][1])
    add()
    add("### 支出分类排行")
    add()
    if model["expense_categories"]:
        add("（HTML 版为横向条形图；以下为完整分类与二级分类。）")
        add()
        add(md_table_or_empty(tables.get("expense_categories"), "摘要未提供支出分类数据。"))
    else:
        add("*摘要未提供支出分类数据。*")
    add()
    if tables.get("large_expenses"):
        add("### 大额与一次性支出")
        add()
        add("单笔金额较大或耐用品 / 一次性支出会显著抬高当期支出，不宜简单外推为月度常态。")
        add()
        add(render_md_table(tables["large_expenses"]))
        if len(model["large_expenses"]) > 20:
            add()
            add(f"*共 {len(model['large_expenses'])} 项，表格仅展示前 20 项；完整明细见账本。*")
        add()
    if tables.get("subscriptions"):
        add("### 订阅 / 自动续费类支出")
        add()
        if model["subscriptions_source"] == "derived":
            add("由支出二级分类名称中的会员 / 订阅 / 续费 / 网盘 / 视频 / 音乐等关键词自动归纳，可能包含非自动续费支出，请以账单明细为准。")
        else:
            add("来自 `summary.subscriptions`；建议逐项确认是否仍在使用。")
        add()
        add(render_md_table(tables["subscriptions"]))
        add()
    add("### Top 商家")
    add()
    if tables.get("top_merchants"):
        add(render_md_table(tables["top_merchants"]))
        if len(model["top_merchants"]) > model["max_merchants"]:
            add()
            add(f"*共 {len(model['top_merchants'])} 家商家，表格展示前 {model['max_merchants']} 家；完整明细见 ledger.xlsx 与 summary.json。*")
    else:
        add("*摘要未提供商家排行数据。*")
    add()
    if model["campus"]:
        add("### 校园消费 vs 校外消费")
        add()
        rows = sorted(model["campus"], key=lambda x: x["amount"], reverse=True)
        crawl: list[str] = ["| 分类 | 金额（元） | 占比 | 笔数 |", "| --- | ---: | ---: | ---: |"]
        for item in rows:
            crawl.append(f"| {md(item['category'])} | {fmt_money(item['amount'])} | {fmt_pct(item['share_pct'])} | {fmt_count_opt(item['count'])} |")
        total = sum((x["amount"] for x in rows), Decimal("0"))
        crawl.append(f"| **合计** | **{fmt_money(total)}** | **{fmt_pct(sum((x['share_pct'] for x in rows), Decimal('0')))}** | — |")
        lines.extend(crawl)
        if model.get("campus_note"):
            add()
            add(f"*{model['campus_note']}*")
        add()

    # 五、对账与去重
    add(md_section_heading("五", model["recon_title"]))
    add()
    st = model["recon_status"]
    add(f"> **对账状态：{st['label']}**")
    add(">")
    add(f"> {st['detail']}")
    if st["chips"]:
        add(">")
        add("> " + " · ".join(f"{k}：{v}" for k, v in st["chips"]))
    add()
    add("### 对账总览")
    add()
    add(md_table_or_empty(tables.get("recon_metrics"), "摘要未提供对账明细（reconciliation）。"))
    add()
    add("### 内部流转与退款冲减")
    add()
    add(md_table_or_empty(tables.get("internal_flows"), "摘要未提供内部流转与退款数据。"))
    add()
    add("### 未匹配银行流水")
    add()
    if not rec["present"]:
        add("*摘要未提供对账明细，无法列出未匹配银行流水。*")
    elif not model.get("has_bank_data"):
        add("未提供银行流水，未执行银行对账：没有可列示的未匹配银行流水，也不能据此认定银行流水已全部匹配。")
    elif not rec["unmatched_bank"]:
        add("未匹配银行流水为 0：所有银行流水均已匹配、归类或剔除；如存在平台侧未匹配卡支付，请见对账总览。")
    else:
        add(render_md_table(tables["unmatched_bank"]))
        if len(rec["unmatched_bank"]) > model["max_unmatched"]:
            add()
            add(f"*共 {len(rec['unmatched_bank'])} 行未匹配，表格展示前 {model['max_unmatched']} 行；完整清单见 summary.json 与 ledger.xlsx。*")
    add()
    bc = model.get("balance_check")
    if bc:
        add(f"> **{bc['title']}**：{bc['m']}")
        add()

    # 六、关键洞察与预算建议
    add(md_section_heading("六", f"关键洞察与 {model['next_year']} 预算建议"))
    add()
    add("以下洞察优先采用 `summary.json` 的 `insights` 字段；若摘要未提供，则由渲染器依据摘要数据自动归纳并明确标注。所有建议均以本报告数字为依据，不构成投资、税务或信贷意见。")
    add()
    add("### 关键洞察")
    add()
    if model["insights"]:
        for i, it in enumerate(model["insights"], start=1):
            if it.get("title"):
                add(f"**{i}. {it['title']}**")
                add()
                if it.get("detail"):
                    add(it["detail"])
                    add()
            else:
                add(f"{i}. {it['detail']}")
                add()
            if it.get("evidence"):
                add(f"数据依据：`{it['evidence']}`")
                add()
        if model.get("auto_insights"):
            add("*注：摘要未提供 insights 字段，以上要点由渲染器根据 summary.json 数据自动归纳，已尽量标注依据。*")
            add()
    else:
        add("*摘要未提供洞察数据，且现有数据不足以自动归纳。*")
        add()
    add(f"### {model['next_year']} 年预算与行动建议")
    add()
    b = model["budget"]
    if b["mode"] == "empty" or not b.get("rows"):
        add("*支出分类数据为空或为 0，无法生成预算建议；请先核对 summary.json 的 expense_categories 与 external_expense。*")
        add()
        if model["actions"]:
            add("**行动清单**")
            add()
            for h_str, m_str in model["actions"]:
                add(f"- {m_str}")
            add()
    else:
        for _, m_str in b.get("notes", []):
            add(m_str)
            add()
        add(render_md_table(b["table"]))
        add()
        if b.get("coverage_note"):
            add(b["coverage_note"][1])
            add()
        if b.get("scenario"):
            add(f"> **情景测算**：{b['scenario'][1]}")
            add()
        if model["actions"]:
            add("**行动清单**")
            add()
            for _, m_str in model["actions"]:
                add(f"- {m_str}")
            add()

    # 七、附录
    add(md_section_heading("七", "附录：口径与局限"))
    add()
    add("### 口径说明")
    add()
    for i, (_, m_str) in enumerate(model["scope_items"], start=1):
        add(f"{i}. {m_str}")
    add()
    add("### 局限与待改进")
    add()
    for _, m_str in model["limitations"]:
        add(f"- {m_str}")
    add()
    add("### 数据一致性校验")
    add()
    add(render_md_table(tables["consistency"]))
    add()
    add(model["consistency_summary"][1])
    add()
    add("### 复现方式与隐私说明")
    add()
    add("本报告由渲染器读取 `summary.json` 自动生成，未手工改写任何数字。重跑命令：")
    add()
    add("```bash")
    add(model["repro_command"])
    add("```")
    add()
    add(model["privacy_note"][1])
    add()
    add("---")
    add()
    add(f"*{model['footer_meta']}*")
    add()
    add("*金额单位：人民币元；金额四舍五入到分，个别合计可能存在尾差；本报告不构成投资、税务或信贷建议。*")
    add()
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# 隐私兜底与入口
# ---------------------------------------------------------------------------


def sanitize_output(text: str, model: dict) -> str:
    """对输出再做一次完整卡号 / 姓名替换，防止摘要文字中带出敏感信息。"""
    prof_raw = as_dict(model["raw_meta"].get("profile"))
    card = as_str(prof_raw.get("bank_card"))
    name = as_str(prof_raw.get("name"))
    if card:
        digits = re.sub(r"\D", "", card)
        if len(digits) >= 8:
            masked = "**** **** **** " + digits[-4:]
            spaced = " ".join(digits[i : i + 4] for i in range(0, len(digits), 4))
            for variant in {card, digits, spaced}:
                if variant and variant != masked and len(variant) >= 8:
                    text = text.replace(variant, masked)
    if name and len(name) >= 2 and name not in GENERIC_PROFILE_NAMES and "*" not in name and not any(ch.isdigit() for ch in name):
        masked_name = mask_name(name)
        if masked_name != name:
            text = text.replace(name, masked_name)
    return text


def _relative_posix(path: Any, base: Path) -> str:
    try:
        return Path(path).resolve().relative_to(base).as_posix()
    except (OSError, ValueError):
        return ""


def display_path(path: Any) -> str:
    """返回相对于当前目录或仓库根目录的 POSIX 路径；无法安全表示时返回空串。"""
    renderer_abs = Path(__file__).resolve()
    repo_root = renderer_abs.parents[3]
    for base in (Path.cwd().resolve(), repo_root):
        ref = _relative_posix(path, base)
        if ref:
            return ref
    return ""


def make_repro_command(summary_path: Path, out_dir: Path, basename: str, demo: bool = False) -> str:
    """生成不含绝对路径的复现命令；仓库外路径用可替换占位符表示。"""
    renderer_abs = Path(__file__).resolve()
    repo_root = renderer_abs.parents[3]
    renderer = summary_ref = out_ref = ""
    for base in (Path.cwd().resolve(), repo_root):
        r = _relative_posix(renderer_abs, base)
        s = _relative_posix(summary_path, base)
        o = _relative_posix(out_dir, base)
        if r and s and o:
            renderer, summary_ref, out_ref = r, s, o
            break
    if not renderer:
        renderer = _relative_posix(renderer_abs, repo_root) or renderer_abs.name
        summary_ref = _relative_posix(summary_path, repo_root) or "<summary.json 路径>"
        out_ref = _relative_posix(out_dir, repo_root) or "<报告输出目录>"
    parts = [
        "python3",
        renderer,
        "--summary",
        summary_ref,
        "--out-dir",
        out_ref,
        "--basename",
        basename,
    ]
    if demo:
        parts.append("--demo")
    return " ".join(shlex.quote(p) for p in parts)


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="render_report.py",
        description="读取 summary.json，生成自包含 HTML 与同步 Markdown 收支分析报告（纯 Python 标准库，无 JS/CDN）。",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例：\n"
            "  python3 render_report.py --summary analysis/data/summary.json --out-dir analysis/report\n"
            "  python3 render_report.py --summary analysis/report/mock/mock_summary.json \\\n"
            "      --out-dir analysis/report/mock --basename mock_report --demo\n"
            "\n"
            "退出码：0 成功；2 输入/模板读取失败。存在一致性差异时仍会生成报告，并在顶部与附录提示。"
        ),
    )
    parser.add_argument("--summary", default=DEFAULT_SUMMARY, help=f"summary.json 路径（默认：{DEFAULT_SUMMARY}）")
    parser.add_argument("--out-dir", default=DEFAULT_OUT_DIR, help=f"输出目录（默认：{DEFAULT_OUT_DIR}）")
    parser.add_argument("--basename", default=None, help="输出文件名（不含扩展名）；默认 收支分析报告_<年份>")
    parser.add_argument("--template", default=str(DEFAULT_TEMPLATE), help="HTML 模板路径（默认：脚本同目录 report_template.html）")
    parser.add_argument("--title", default=None, help="报告标题（默认：<年份> 年收支分析报告）")
    parser.add_argument("--demo", action="store_true", help="按合成演示数据处理：即使摘要未标记，也在报告中显示 MOCK 横幅")
    parser.add_argument("--max-merchants", type=int, default=12, help="Top 商家最多展示条数（默认 12）")
    parser.add_argument("--max-unmatched", type=int, default=20, help="未匹配银行流水最多展示条数（默认 20）")
    group = parser.add_mutually_exclusive_group()
    group.add_argument("--html-only", action="store_true", help="仅生成 HTML")
    group.add_argument("--md-only", action="store_true", help="仅生成 Markdown")
    parser.add_argument("--version", action="version", version=f"%(prog)s {VERSION}")
    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> int:
    # Windows 的重定向/管道可能使用 GBK，报告中的 ¥ 等符号不可编码时不应让已生成的报告以非零码退出。
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(errors="replace")
            except (OSError, ValueError):
                pass
    args = parse_args(argv)
    summary_path = Path(args.summary)
    out_dir = Path(args.out_dir)
    template_path = Path(args.template)

    if not summary_path.is_file():
        print(f"[错误] 找不到 summary.json：{summary_path}", file=sys.stderr)
        print("提示：先运行 scripts/finance_analyzer.py 生成 summary.json，或用 --summary 指定路径。", file=sys.stderr)
        return 2
    try:
        raw = json.loads(summary_path.read_text(encoding="utf-8-sig"))
    except Exception as exc:  # noqa: BLE001 - 需要给出友好报错
        print(f"[错误] 读取 / 解析 summary.json 失败：{exc}", file=sys.stderr)
        return 2
    if not isinstance(raw, dict):
        print("[错误] summary.json 顶层必须是 JSON 对象。", file=sys.stderr)
        return 2

    template = ""
    if not args.md_only:
        if not template_path.is_file():
            print(f"[错误] 找不到 HTML 模板：{template_path}", file=sys.stderr)
            return 2
        template = template_path.read_text(encoding="utf-8")

    try:
        out_dir.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        print(f"[错误] 无法创建输出目录 {out_dir}：{exc}", file=sys.stderr)
        return 2

    # 先取年份以决定默认 basename
    meta = as_dict(raw.get("meta"))
    period = as_dict(meta.get("period"))
    year = ""
    for cand in (as_str(period.get("start")), as_str(period.get("end")), as_str(meta.get("generated_at"))):
        if len(cand) >= 4 and cand[:4].isdigit():
            year = cand[:4]
            break
    if not year:
        from datetime import datetime

        year = str(datetime.now().year)
    basename = args.basename or f"收支分析报告_{year}"
    repro_command = make_repro_command(summary_path, out_dir, basename, demo=args.demo)
    ctx = {
        "summary_path": summary_path,
        "out_dir": out_dir,
        "basename": basename,
        "title": args.title,
        "max_merchants": max(1, args.max_merchants),
        "max_unmatched": max(1, args.max_unmatched),
        "repro_command": repro_command,
        "demo": args.demo,
    }

    model = build_model(raw, ctx)
    if model["is_mock"]:
        print("[render_report] 数据性质：MOCK 合成示例数据")
    html_out = out_dir / f"{basename}.html"
    md_out = out_dir / f"{basename}.md"
    wrote: list[Path] = []

    try:
        if not args.md_only:
            html_doc = render_html(model, template)
            html_doc = sanitize_output(html_doc, model)
            html_out.write_text(html_doc, encoding="utf-8")
            wrote.append(html_out)
        if not args.html_only:
            md_doc = render_markdown(model)
            md_doc = sanitize_output(md_doc, model)
            md_out.write_text(md_doc, encoding="utf-8")
            wrote.append(md_out)
    except OSError as exc:
        print(f"[错误] 写入报告失败：{exc}", file=sys.stderr)
        return 2

    # 控制台摘要（便于流水线/QA 留痕）
    h = model["headline"]
    print(f"[render_report] v{VERSION} 输入：{summary_path}")
    for p in wrote:
        print(f"[render_report] 已生成：{p}（{p.stat().st_size:,} bytes）")
    print(
        "[render_report] 核心数字："
        f"外部收入 {fmt_yuan(h['external_income'])} / 外部支出 {fmt_yuan(h['external_expense'])} / "
        f"净结余 {fmt_yuan(h['net_surplus'])} / 储蓄率 {fmt_pct(h['savings_rate_pct'])}"
    )
    print(
        f"[render_report] 记录：月度 {len(model['monthly'])} 行，收入分类 {len(model['income_categories'])} 类，"
        f"支出分类 {len(model['expense_categories'])} 类，商家 {len(model['top_merchants'])} 家，"
        f"洞察 {len(model['insights'])} 条（{'自动归纳' if model.get('auto_insights') else '来自 summary'}）"
    )
    print(
        f"[render_report] 一致性：{'通过' if model['consistency_ok'] else '存在差异'}；"
        f"警告 {len(model['warnings'])} 条"
    )
    for w in model["warnings"]:
        print(f"[render_report][{w['level']}] {w['text']}", file=sys.stderr)
    if model["consistency_ok"]:
        print("[render_report] 一致性校验：全部可校验项通过（容差 0.01 元 / 0.5 个百分点）。")
    else:
        print("[render_report] 注意：存在一致性差异，已在报告顶部与附录「数据一致性校验」中列出。", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
