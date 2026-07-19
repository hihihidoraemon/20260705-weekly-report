#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
网盟广告数据周报分析
输入：Excel [sum] sheet
输出：多 sheet 周报 Excel
"""

from __future__ import annotations

import argparse
import math
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# 常量
# ---------------------------------------------------------------------------

BUDGET_DIMS = ["source", "Advertiser", "Offer ID", "Adv Offer ID", "App ID", "GEO"]
SUM_COLS = [
    "Total Clicks",
    "Total Conversions",
    "Total Revenue",
    "Total Cost",
    "Total Profit",
    "reject",
]
DAYS_PER_WEEK = 7
PROFIT_CHANGE_USD = 5.0
PROFIT_CHANGE_PCT = 0.05
FACTOR_CUM_THRESHOLD = 0.80


# ---------------------------------------------------------------------------
# 工具函数
# ---------------------------------------------------------------------------

def fmt_date(ts: Any) -> str:
    t = pd.Timestamp(ts)
    return f"{t.year}/{t.month}/{t.day}"


def fmt_money(v: float) -> str:
    return f"${v:,.2f}"


def fmt_pct(v: float) -> str:
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return "N/A"
    return f"{v * 100:.2f}%"


def safe_div(a: float, b: float) -> float:
    if b == 0 or (isinstance(b, float) and math.isnan(b)):
        return 0.0
    return a / b


def pct_change(cur: float, prev: float) -> float:
    if prev == 0 or (isinstance(prev, float) and math.isnan(prev)):
        return float("nan")
    return (cur - prev) / prev


def wow_change(cur: float, prev: float) -> float | str:
    """周环比：上周无数据、本周有数据时展示「新增」。"""
    if prev == 0 or (isinstance(prev, float) and math.isnan(prev)):
        return "新增" if cur > 0 else ""
    return pct_change(cur, prev)


def wow_is_significant(wow: float | str, threshold: float = PROFIT_CHANGE_PCT) -> bool:
    if wow == "新增":
        return True
    if wow == "" or (isinstance(wow, float) and math.isnan(wow)):
        return False
    return abs(wow) >= threshold


def week_label(period: pd.Period) -> str:
    return f"{period.start_time.date()}--{period.end_time.date()}"


def change_desc(delta: float, wow: float | str) -> str:
    word = "增加" if delta >= 0 else "减少"
    if wow == "新增":
        return f"{word}{fmt_money(abs(delta))}（新增）"
    if wow == "" or (isinstance(wow, float) and math.isnan(wow)):
        return f"{word}{fmt_money(abs(delta))}（N/A）"
    return f"{word}{fmt_money(abs(delta))}（{fmt_pct(abs(wow))}）"


def profit_rate(revenue: float, profit: float) -> float:
    return safe_div(profit, revenue)


def reject_rate(reject: float, conversions: float) -> float:
    return safe_div(reject, reject + conversions)


def symmetric_split(r0: float, m0: float, r1: float, m1: float) -> tuple[float, float]:
    """Total Revenue 与 Total Profit Rate 对称分解。"""
    eff_r = (r1 - r0) * (m0 + m1) / 2
    eff_m = (m1 - m0) * (r0 + r1) / 2
    return eff_r, eff_m


def funnel_split(
    clicks0: float,
    cr0: float,
    price0: float,
    rate0: float,
    clicks1: float,
    cr1: float,
    price1: float,
    rate1: float,
) -> dict[str, float]:
    """Total Clicks × CR × 单价 × Total Profit Rate 对称分解。"""
    c = (clicks0 + clicks1) / 2
    cr = (cr0 + cr1) / 2
    p = (price0 + price1) / 2
    r = (rate0 + rate1) / 2
    return {
        "Total Clicks": (clicks1 - clicks0) * cr * p * r,
        "CR": c * (cr1 - cr0) * p * r,
        "单价": c * cr * (price1 - price0) * r,
        "Total Profit Rate": c * cr * p * (rate1 - rate0),
    }


def top_factors(impacts: dict[str, float], threshold: float = FACTOR_CUM_THRESHOLD) -> list[str]:
    total = sum(abs(v) for v in impacts.values())
    if total == 0:
        return []
    ranked = sorted(impacts.items(), key=lambda x: abs(x[1]), reverse=True)
    picked, cum = [], 0.0
    for name, val in ranked:
        if abs(val) < 1e-9:
            continue
        picked.append(name)
        cum += abs(val) / total
        if cum >= threshold:
            break
    return picked


def merge_source_cells(path: str, sheet_name: str, source_col: str = "source") -> None:
    wb = load_workbook(path)
    if sheet_name not in wb.sheetnames:
        wb.save(path)
        return
    ws = wb[sheet_name]
    headers = [c.value for c in ws[1]]
    if source_col not in headers:
        wb.save(path)
        return
    col = headers.index(source_col) + 1
    start = 2
    while start <= ws.max_row:
        val = ws.cell(start, col).value
        end = start
        while end + 1 <= ws.max_row and ws.cell(end + 1, col).value == val:
            end += 1
        if end > start:
            ws.merge_cells(start_row=start, start_column=col, end_row=end, end_column=col)
            ws.cell(start, col).alignment = Alignment(vertical="center")
        start = end + 1
    wb.save(path)


def apply_formats(path: str) -> None:
    wb = load_workbook(path)
    money = '"$"#,##0.00'
    pct = "0.00%"

    def _col_width(header: str, content_max: int) -> float:
        if "分Affiliate" in header or "结论" in header:
            return min(max(content_max + 2, 40), 80)
        if "Advertiser" in header or "Affiliate" in header or "Offer Name" in header:
            return min(max(content_max + 2, 18), 45)
        return min(max(content_max + 2, 14), 35)

    for ws in wb.worksheets:
        headers = [c.value for c in ws[1]]
        col_max_len = [len(str(h)) if h else 8 for h in headers]

        for ci, h in enumerate(headers, 1):
            if not h:
                continue
            hs = str(h)
            is_rate_delta = "Rate" in hs and "变化幅度" in hs
            is_pct = is_rate_delta or "Rate" in hs and "环比" in hs or "比例" in hs or hs == "CR" or "周环比" in hs or "日环比" in hs
            is_money = any(k in hs for k in ("Revenue", "Profit", "Cost", "利润", "影响", "流水")) and not is_pct
            fmt = pct if is_pct else (money if is_money else None)

            for ri in range(2, ws.max_row + 1):
                cell = ws.cell(ri, ci)
                val = cell.value
                if val is not None:
                    col_max_len[ci - 1] = max(col_max_len[ci - 1], len(str(val)))
                if fmt and isinstance(val, (int, float)):
                    cell.number_format = fmt

        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, str) and "\n" in cell.value:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")

        for ci, h in enumerate(headers, 1):
            ws.column_dimensions[get_column_letter(ci)].width = _col_width(str(h or ""), col_max_len[ci - 1])

    wb.save(path)


# ---------------------------------------------------------------------------
# 数据加载
# ---------------------------------------------------------------------------

def load_sum(path: str, sheet: str) -> pd.DataFrame:
    raw = pd.read_excel(path, sheet_name=sheet, engine="openpyxl")
    required = ["Time", "Advertiser", "Affiliate", "Offer ID", "Adv Offer ID", "App ID", "GEO", "Total Revenue", "Total Profit"]
    miss = [c for c in required if c not in raw.columns]
    if miss:
        raise ValueError(f"缺少必要列: {miss}")

    df = raw.copy()
    df["Time"] = pd.to_datetime(df["Time"], errors="coerce")
    df = df[df["Time"].notna()].copy()
    df["Date"] = df["Time"].dt.normalize()
    df["Week"] = df["Date"].dt.to_period("W-SUN")

    if "source" not in df.columns:
        df["source"] = df["System"] if "System" in df.columns else ""
    df["source"] = df["source"].fillna("").astype(str)

    for c in ["Status", "Adv Offer ID", "App ID", "GEO", "Offer ID"]:
        if c in df.columns:
            df[c] = df[c].fillna("").astype(str)

    for c in SUM_COLS:
        if c not in df.columns:
            df[c] = 0.0
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)

    return df


def agg(df: pd.DataFrame, keys: list[str], cols: list[str] | None = None) -> pd.DataFrame:
    cols = cols or SUM_COLS
    use = [c for c in cols if c in df.columns]
    if not keys:
        return df[use].sum().to_frame().T
    return df.groupby(keys, dropna=False)[use].sum().reset_index()


def latest_two_weeks(df: pd.DataFrame) -> tuple[pd.Period, pd.Period]:
    weeks = sorted(df["Week"].unique())
    if len(weeks) < 2:
        raise ValueError("至少需要两周数据")
    return weeks[-1], weeks[-2]


def latest_dates(df: pd.DataFrame, n: int) -> list[pd.Timestamp]:
    ds = sorted(df["Date"].unique())
    if len(ds) < n:
        raise ValueError(f"至少需要 {n} 天数据")
    return list(ds[-n:])


def budget_tag(rev_cur: float, rev_prev: float) -> str:
    return "新预算" if rev_cur > 0 and rev_prev <= 0 else "旧预算"


def natural_week_summary(df: pd.DataFrame, week: pd.Period) -> dict[str, float]:
    """
    自然周指标：先按天求和 → 周合计 → 再除以 7 得日均。
    自然周内有数据缺失的日期按 0 计入，分母固定为 7。
    """
    start = pd.Timestamp(week.start_time).normalize()
    end = pd.Timestamp(week.end_time).normalize()
    sub = df[(df["Date"] >= start) & (df["Date"] <= end)]

    calendar = pd.date_range(start, end, freq="D")
    if sub.empty:
        weekly = pd.Series({c: 0.0 for c in SUM_COLS})
    else:
        daily = sub.groupby("Date")[SUM_COLS].sum()
        daily = daily.reindex(calendar, fill_value=0.0)
        weekly = daily.sum()

    revenue = float(weekly["Total Revenue"])
    profit = float(weekly["Total Profit"])
    cost = float(weekly["Total Cost"])
    return {
        "weekly_revenue": revenue,
        "weekly_profit": profit,
        "weekly_cost": cost,
        "avg_daily_revenue": revenue / DAYS_PER_WEEK,
        "avg_daily_profit": profit / DAYS_PER_WEEK,
        "profit_rate": profit_rate(revenue, profit),
        "days_with_data": int((daily["Total Revenue"] > 0).sum()) if not sub.empty else 0,
    }


def natural_week_summary_by(df: pd.DataFrame, week: pd.Period, group_cols: list[str]) -> pd.DataFrame:
    """按维度（如 source、Advertiser）先求周合计，再计算日均。"""
    start = pd.Timestamp(week.start_time).normalize()
    end = pd.Timestamp(week.end_time).normalize()
    sub = df[(df["Date"] >= start) & (df["Date"] <= end)]
    if sub.empty:
        return pd.DataFrame(columns=group_cols + ["weekly_revenue", "weekly_profit", "avg_daily_revenue", "avg_daily_profit", "profit_rate"])

    weekly = agg(sub, group_cols)
    weekly = weekly.rename(columns={"Total Revenue": "weekly_revenue", "Total Profit": "weekly_profit"})
    weekly["avg_daily_revenue"] = weekly["weekly_revenue"] / DAYS_PER_WEEK
    weekly["avg_daily_profit"] = weekly["weekly_profit"] / DAYS_PER_WEEK
    weekly["profit_rate"] = [
        profit_rate(r, p) for r, p in zip(weekly["weekly_revenue"], weekly["weekly_profit"])
    ]
    return weekly

# ---------------------------------------------------------------------------
# Affiliate 归因文案
# ---------------------------------------------------------------------------

def affiliate_narrative(
    part: pd.DataFrame,
    budget_dprofit: float,
    clicks_col: tuple[str, str] = ("C0", "C1"),
    conv_col: tuple[str, str] = ("V0", "V1"),
    rev_col: tuple[str, str] = ("R0", "R1"),
    prof_col: tuple[str, str] = ("P0", "P1"),
) -> str:
    if part.empty:
        return "该预算无同向变动 Affiliate"

    lines: list[str] = []
    for _, row in part.iterrows():
        p0, p1 = float(row[prof_col[0]]), float(row[prof_col[1]])
        dp = p1 - p0
        if dp == 0:
            continue
        if budget_dprofit != 0 and dp * budget_dprofit < 0:
            continue

        r0, r1 = float(row[rev_col[0]]), float(row[rev_col[1]])
        m0, m1 = profit_rate(r0, p0), profit_rate(r1, p1)
        ir, im = symmetric_split(r0, m0, r1, m1)

        c0 = float(row.get(clicks_col[0], 0))
        c1 = float(row.get(clicks_col[1], 0))
        v0 = float(row.get(conv_col[0], 0))
        v1 = float(row.get(conv_col[1], 0))
        cr0, cr1 = safe_div(v0, c0), safe_div(v1, c1)
        u0, u1 = safe_div(r0, v0), safe_div(r1, v1)

        factors = funnel_split(c0, cr0, u0, m0, c1, cr1, u1, m1)
        mains = top_factors(factors)

        direction = "增加" if dp >= 0 else "减少"
        main_txt = []
        for f in mains:
            val = factors[f]
            fd = "增加" if val >= 0 else "减少"
            if f == "Total Clicks":
                main_txt.append(f"主因Total Clicks{fd}利润{fmt_money(abs(val))}，从{c0:.0f}变化到{c1:.0f}")
            elif f == "CR":
                main_txt.append(f"主因CR{fd}利润{fmt_money(abs(val))}，从{fmt_pct(cr0)}变化到{fmt_pct(cr1)}")
            elif f == "单价":
                main_txt.append(f"主因单价{fd}利润{fmt_money(abs(val))}，从{fmt_money(u0)}变化到{fmt_money(u1)}")
            else:
                main_txt.append(f"主因Total Profit Rate{fd}利润{fmt_money(abs(val))}，从{fmt_pct(m0)}变化到{fmt_pct(m1)}")

        ir_w = "增加" if ir >= 0 else "减少"
        im_w = "增加" if im >= 0 else "减少"
        lines.append(
            f"{row['Affiliate']}共{direction}利润{fmt_money(abs(dp))}，"
            f"其中Total Revenue{ir_w}{fmt_money(abs(ir))}、Total Profit Rate{im_w}{fmt_money(abs(im))}，"
            + "；".join(main_txt)
            + "。"
        )

    if not lines:
        return "该预算无同向变动 Affiliate"
    return "该预算影响Affiliate如下\n" + "\n".join(lines)


def budget_tuple(row_or_dict) -> tuple[str, ...]:
    if isinstance(row_or_dict, dict):
        return tuple(str(row_or_dict[k]) for k in BUDGET_DIMS)
    return tuple(str(row_or_dict[k]) for k in BUDGET_DIMS)


class AffiliateEngine:
    """预聚合 Affiliate 数据，避免逐预算全表扫描。"""

    def __init__(self, df: pd.DataFrame) -> None:
        self._empty = pd.DataFrame(columns=["Affiliate", "C0", "V0", "R0", "P0", "C1", "V1", "R1", "P1"])
        self._store: dict[tuple[str, ...], pd.DataFrame] = {}

    @classmethod
    def from_periods(
        cls,
        df: pd.DataFrame,
        period_col: str,
        period_prev: Any,
        period_cur: Any,
    ) -> "AffiliateEngine":
        engine = cls(df)
        keys = BUDGET_DIMS + ["Affiliate", period_col]
        part = agg(df[df[period_col].isin([period_prev, period_cur])], keys)
        part["_budget"] = part.apply(budget_tuple, axis=1)
        prev = part[part[period_col] == period_prev].rename(
            columns={"Total Clicks": "C0", "Total Conversions": "V0", "Total Revenue": "R0", "Total Profit": "P0"}
        )
        cur = part[part[period_col] == period_cur].rename(
            columns={"Total Clicks": "C1", "Total Conversions": "V1", "Total Revenue": "R1", "Total Profit": "P1"}
        )
        merged = cur.merge(
            prev[["_budget", "Affiliate", "C0", "V0", "R0", "P0"]],
            on=["_budget", "Affiliate"],
            how="outer",
        ).fillna(0.0)
        engine._store = {
            bt: grp.drop(columns="_budget").reset_index(drop=True)
            for bt, grp in merged.groupby("_budget", sort=False)
        }
        return engine

    def narrative(self, budget: dict[str, str] | pd.Series, dprofit: float) -> str:
        bt = budget_tuple(budget)
        part = self._store.get(bt, self._empty)
        return affiliate_narrative(part, dprofit)


    @classmethod
    def from_long(
        cls,
        long_df: pd.DataFrame,
        period_col: str,
        period_prev: Any,
        period_cur: Any,
    ) -> "AffiliateEngine":
        engine = cls(long_df)
        part = long_df[long_df[period_col].isin([period_prev, period_cur])].copy()
        prev = part[part[period_col] == period_prev].rename(
            columns={"Total Clicks": "C0", "Total Conversions": "V0", "Total Revenue": "R0", "Total Profit": "P0"}
        )
        cur = part[part[period_col] == period_cur].rename(
            columns={"Total Clicks": "C1", "Total Conversions": "V1", "Total Revenue": "R1", "Total Profit": "P1"}
        )
        merged = cur.merge(
            prev[["_budget", "Affiliate", "C0", "V0", "R0", "P0"]],
            on=["_budget", "Affiliate"],
            how="outer",
        ).fillna(0.0)
        engine._store = {
            bt: grp.drop(columns="_budget").reset_index(drop=True)
            for bt, grp in merged.groupby("_budget", sort=False)
        }
        return engine


def build_affiliate_long(df: pd.DataFrame, period_col: str) -> pd.DataFrame:
    long_df = agg(df, BUDGET_DIMS + ["Affiliate", period_col])
    long_df["_budget"] = long_df.apply(budget_tuple, axis=1)
    return long_df


def affiliate_text_between(
    aff_long: pd.DataFrame,
    period_col: str,
    budget: dict[str, str] | pd.Series,
    period_prev: Any,
    period_cur: Any,
    dprofit: float,
) -> str:
    return AffiliateEngine.from_long(aff_long, period_col, period_prev, period_cur).narrative(budget, dprofit)


# ---------------------------------------------------------------------------
# 模块 2：整体结论 + 近两日波动
# ---------------------------------------------------------------------------

def module_overall(df: pd.DataFrame, w_cur: pd.Period, w_prev: pd.Period) -> pd.DataFrame:
    cur_w = natural_week_summary(df, w_cur)
    prev_w = natural_week_summary(df, w_prev)

    r1, r0 = cur_w["weekly_revenue"], prev_w["weekly_revenue"]
    p1, p0 = cur_w["weekly_profit"], prev_w["weekly_profit"]
    avg_r1, avg_r0 = cur_w["avg_daily_revenue"], prev_w["avg_daily_revenue"]
    avg_p1, avg_p0 = cur_w["avg_daily_profit"], prev_w["avg_daily_profit"]
    m1, m0 = cur_w["profit_rate"], prev_w["profit_rate"]

    dp = avg_p1 - avg_p0
    dp_wow = wow_change(avg_p1, avg_p0)
    ir, im = symmetric_split(r0, m0, r1, m1)
    ir_day, im_day = ir / DAYS_PER_WEEK, im / DAYS_PER_WEEK

    entity = "整体业务"
    if not wow_is_significant(dp_wow):
        text = (
            f"{entity}在本周日均流水为{fmt_money(avg_r1)}，相比于上周{change_desc(avg_r1 - avg_r0, wow_change(avg_r1, avg_r0))}，"
            f"日均利润率为{fmt_pct(m1)}，相比于上周{change_desc(m1 - m0, wow_change(m1, m0))}，"
            f"日均利润为{fmt_money(avg_p1)}，相比于上周{change_desc(dp, dp_wow)}，整体稳定。"
        )
    else:
        rw = "增加" if ir_day >= 0 else "减少"
        mw = "增加" if im_day >= 0 else "减少"
        text = (
            f"{entity}在本周日均流水为{fmt_money(avg_r1)}，相比于上周{change_desc(avg_r1 - avg_r0, wow_change(avg_r1, avg_r0))}，"
            f"日均利润率为{fmt_pct(m1)}，相比于上周{change_desc(m1 - m0, wow_change(m1, m0))}，"
            f"日均利润为{fmt_money(avg_p1)}，相比于上周{change_desc(dp, dp_wow)}，"
            f"其中流水{rw}影响利润{rw}{fmt_money(abs(ir_day))}，"
            f"利润率{mw}影响利润{mw}{fmt_money(abs(im_day))}。"
        )

    summary = pd.DataFrame(
        [{
            "本周": week_label(w_cur),
            "上周": week_label(w_prev),
            "本周流水合计": r1,
            "上周流水合计": r0,
            "本周日均流水": avg_r1,
            "上周日均流水": avg_r0,
            "流水周环比": wow_change(avg_r1, avg_r0),
            "本周利润合计": p1,
            "上周利润合计": p0,
            "本周日均利润": avg_p1,
            "上周日均利润": avg_p0,
            "利润周环比": dp_wow,
            "本周日均利润率": m1,
            "上周日均利润率": m0,
            "利润率周环比": wow_change(m1, m0),
            "本周有数据天数": cur_w["days_with_data"],
            "流水影响利润(日均)": ir_day,
            "利润率影响利润(日均)": im_day,
            "结论": text,
        }]
    )
    return summary


# ---------------------------------------------------------------------------
# 模块 4：近两周日均利润变化 >= $5（合并为单表，含 Affiliate 归因）
# ---------------------------------------------------------------------------

def module_budget_movers(
    df: pd.DataFrame,
    w_cur: pd.Period,
    w_prev: pd.Period,
    aff_week_long: pd.DataFrame,
) -> pd.DataFrame:
    def _week_slice(week: pd.Period) -> pd.DataFrame:
        start = pd.Timestamp(week.start_time).normalize()
        end = pd.Timestamp(week.end_time).normalize()
        return df[(df["Date"] >= start) & (df["Date"] <= end)]

    cur = agg(_week_slice(w_cur), BUDGET_DIMS + ["Status"])
    prev = agg(_week_slice(w_prev), BUDGET_DIMS)
    prev = prev.rename(columns={c: f"{c}_prev" for c in SUM_COLS})

    m = cur.merge(prev, on=BUDGET_DIMS, how="outer").fillna(0.0)
    m["日均Total Revenue_本周"] = m["Total Revenue"] / DAYS_PER_WEEK
    m["日均Total Revenue_上周"] = m["Total Revenue_prev"] / DAYS_PER_WEEK
    m["日均Total Profit_本周"] = m["Total Profit"] / DAYS_PER_WEEK
    m["日均Total Profit_上周"] = m["Total Profit_prev"] / DAYS_PER_WEEK
    m["Total Profit Rate_本周"] = [profit_rate(r, p) for r, p in zip(m["Total Revenue"], m["Total Profit"])]
    m["Total Profit Rate_上周"] = [profit_rate(r, p) for r, p in zip(m["Total Revenue_prev"], m["Total Profit_prev"])]
    m["利润变化幅度"] = m["日均Total Profit_本周"] - m["日均Total Profit_上周"]
    m = m[m["利润变化幅度"].abs() >= PROFIT_CHANGE_USD].copy()
    m["是否为新老预算"] = [budget_tag(r, rp) for r, rp in zip(m["Total Revenue"], m["Total Revenue_prev"])]

    aff_week = AffiliateEngine.from_long(aff_week_long, "Week", w_prev, w_cur)
    rows = []
    for _, r in m.iterrows():
        rows.append({
            **{k: r[k] for k in BUDGET_DIMS},
            "Status": r["Status"],
            f"日均Total Revenue({week_label(w_prev)})": r["日均Total Revenue_上周"],
            f"日均Total Revenue({week_label(w_cur)})": r["日均Total Revenue_本周"],
            f"Total Profit Rate({week_label(w_prev)})": r["Total Profit Rate_上周"],
            f"Total Profit Rate({week_label(w_cur)})": r["Total Profit Rate_本周"],
            f"日均Total Profit({week_label(w_prev)})": r["日均Total Profit_上周"],
            f"日均Total Profit({week_label(w_cur)})": r["日均Total Profit_本周"],
            "利润变化幅度": r["利润变化幅度"],
            "分Affiliate影响因素分析": aff_week.narrative(r, float(r["利润变化幅度"])),
            "是否为新老预算": r["是否为新老预算"],
        })

    out = pd.DataFrame(rows)
    if out.empty:
        return out
    return out.sort_values(f"日均Total Profit({week_label(w_cur)})", ascending=False)


# ---------------------------------------------------------------------------
# 模块 5：广告主
# ---------------------------------------------------------------------------

def module_advertiser(df: pd.DataFrame, w_cur: pd.Period, w_prev: pd.Period) -> pd.DataFrame:
    cur = natural_week_summary_by(df, w_cur, ["source", "Advertiser"]).set_index(["source", "Advertiser"])
    prev = natural_week_summary_by(df, w_prev, ["source", "Advertiser"])
    prev = prev.set_index(["source", "Advertiser"]).rename(
        columns={
            "avg_daily_revenue": "avg_daily_revenue_prev",
            "avg_daily_profit": "avg_daily_profit_prev",
            "profit_rate": "profit_rate_prev",
        }
    )
    idx = cur.index.union(prev.index)
    cur = cur.reindex(idx).fillna(0.0)
    prev = prev.reindex(idx).fillna(0.0)

    rows = []
    for key in idx:
        avg_r1 = float(cur.loc[key, "avg_daily_revenue"])
        avg_r0 = float(prev.loc[key, "avg_daily_revenue_prev"])
        avg_p1 = float(cur.loc[key, "avg_daily_profit"])
        avg_p0 = float(prev.loc[key, "avg_daily_profit_prev"])
        m1 = float(cur.loc[key, "profit_rate"])
        m0 = float(prev.loc[key, "profit_rate_prev"])
        rows.append({
            "source": key[0],
            "Advertiser": key[1],
            "日均Total Revenue(本周)": avg_r1,
            "日均Total Revenue(上周)": avg_r0,
            "日均Total Revenue变化幅度": avg_r1 - avg_r0,
            "日均Total Revenue周环比": wow_change(avg_r1, avg_r0),
            "日均Total Profit(本周)": avg_p1,
            "日均Total Profit(上周)": avg_p0,
            "日均Total Profit变化幅度": avg_p1 - avg_p0,
            "日均Total Profit周环比": wow_change(avg_p1, avg_p0),
            "Total Profit Rate(本周)": m1,
            "Total Profit Rate(上周)": m0,
            "Total Profit Rate变化幅度": m1 - m0,
            "Total Profit Rate周环比": wow_change(m1, m0),
        })
    return pd.DataFrame(rows).sort_values("日均Total Profit(本周)", ascending=False)


# ---------------------------------------------------------------------------
# 模块 6：下游 Affiliate（近两周日均对比）
# ---------------------------------------------------------------------------

def module_affiliate(df: pd.DataFrame, w_cur: pd.Period, w_prev: pd.Period) -> pd.DataFrame:
    cur = natural_week_summary_by(df, w_cur, ["source", "Affiliate"]).set_index(["source", "Affiliate"])
    prev = natural_week_summary_by(df, w_prev, ["source", "Affiliate"])
    prev = prev.set_index(["source", "Affiliate"]).rename(
        columns={
            "avg_daily_revenue": "avg_daily_revenue_prev",
            "avg_daily_profit": "avg_daily_profit_prev",
            "profit_rate": "profit_rate_prev",
        }
    )
    idx = cur.index.union(prev.index)
    cur = cur.reindex(idx).fillna(0.0)
    prev = prev.reindex(idx).fillna(0.0)

    rows = []
    for key in idx:
        avg_r1 = float(cur.loc[key, "avg_daily_revenue"])
        avg_r0 = float(prev.loc[key, "avg_daily_revenue_prev"])
        avg_p1 = float(cur.loc[key, "avg_daily_profit"])
        avg_p0 = float(prev.loc[key, "avg_daily_profit_prev"])
        m1 = float(cur.loc[key, "profit_rate"])
        m0 = float(prev.loc[key, "profit_rate_prev"])
        rows.append({
            "source": key[0],
            "Affiliate": key[1],
            "日均Total Revenue(本周)": avg_r1,
            "日均Total Revenue(上周)": avg_r0,
            "日均Total Revenue变化幅度": avg_r1 - avg_r0,
            "日均Total Revenue周环比": wow_change(avg_r1, avg_r0),
            "日均Total Profit(本周)": avg_p1,
            "日均Total Profit(上周)": avg_p0,
            "日均Total Profit变化幅度": avg_p1 - avg_p0,
            "日均Total Profit周环比": wow_change(avg_p1, avg_p0),
            "Total Profit Rate(本周)": m1,
            "Total Profit Rate(上周)": m0,
            "Total Profit Rate变化幅度": m1 - m0,
            "Total Profit Rate周环比": wow_change(m1, m0),
        })
    return pd.DataFrame(rows).sort_values("日均Total Profit(本周)", ascending=False)


# ---------------------------------------------------------------------------
# 模块 7：Top10 日均利润
# ---------------------------------------------------------------------------

def module_top10(
    df: pd.DataFrame,
    w_cur: pd.Period,
    w_prev: pd.Period,
    aff_week_long: pd.DataFrame,
) -> pd.DataFrame:
    start_cur = pd.Timestamp(w_cur.start_time).normalize()
    end_cur = pd.Timestamp(w_cur.end_time).normalize()
    start_prev = pd.Timestamp(w_prev.start_time).normalize()
    end_prev = pd.Timestamp(w_prev.end_time).normalize()
    cur = agg(df[(df["Date"] >= start_cur) & (df["Date"] <= end_cur)], BUDGET_DIMS + ["Status"])
    prev = agg(df[(df["Date"] >= start_prev) & (df["Date"] <= end_prev)], BUDGET_DIMS).rename(
        columns={"Total Revenue": "R0", "Total Profit": "P0"}
    )
    cur["日均Total Profit"] = cur["Total Profit"] / DAYS_PER_WEEK
    cur["日均Total Revenue"] = cur["Total Revenue"] / DAYS_PER_WEEK
    top = cur.sort_values("日均Total Profit", ascending=False).head(10)
    top = top.merge(prev[BUDGET_DIMS + ["R0", "P0"]], on=BUDGET_DIMS, how="left").fillna(0.0)
    top["日均Total Profit_上周"] = top["P0"] / DAYS_PER_WEEK
    top["日均Total Revenue_上周"] = top["R0"] / DAYS_PER_WEEK
    top["利润变化幅度"] = top["日均Total Profit"] - top["日均Total Profit_上周"]
    aff_week = AffiliateEngine.from_long(aff_week_long, "Week", w_prev, w_cur)

    rows = []
    for _, r in top.iterrows():
        aff = aff_week.narrative(r, float(r["利润变化幅度"]))
        rows.append({
            **{k: r[k] for k in BUDGET_DIMS},
            "Status": r["Status"],
            f"日均Total Revenue({week_label(w_prev)})": r["日均Total Revenue_上周"],
            f"日均Total Revenue({week_label(w_cur)})": r["日均Total Revenue"],
            f"Total Profit Rate({week_label(w_prev)})": profit_rate(r["R0"], r["P0"]),
            f"Total Profit Rate({week_label(w_cur)})": profit_rate(r["Total Revenue"], r["Total Profit"]),
            f"日均Total Profit({week_label(w_prev)})": r["日均Total Profit_上周"],
            f"日均Total Profit({week_label(w_cur)})": r["日均Total Profit"],
            "利润变化幅度": r["利润变化幅度"],
            "分Affiliate影响因素分析": aff,
            "是否为新老预算": budget_tag(r["Total Revenue"], r["R0"]),
        })
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# 模块 8：近4周流水连续下滑
# ---------------------------------------------------------------------------

def module_decline_4w(df: pd.DataFrame, w_cur: pd.Period, aff_week_long: pd.DataFrame) -> pd.DataFrame:
    """
    近4周中，取前三周各预算日均利润的最高值，与本周日均利润对比。
    若最高值 - 本周 >= $5，则纳入分析。
    """
    weeks = sorted(df["Week"].unique())[-4:]
    if len(weeks) < 4:
        return pd.DataFrame()

    prev_weeks = weeks[:-1]  # 前三周
    wk = agg(df[df["Week"].isin(weeks)], BUDGET_DIMS + ["Week"])
    wk["_budget"] = wk.apply(budget_tuple, axis=1)
    status_src = agg(df[df["Week"].isin(weeks)], BUDGET_DIMS + ["Status"])
    status_src["_budget"] = status_src.apply(budget_tuple, axis=1)
    status_map = status_src.groupby("_budget")["Status"].first().to_dict()

    rev_pivot = wk.groupby(["_budget", "Week"])["Total Revenue"].sum().unstack(fill_value=0.0)
    prof_pivot = wk.groupby(["_budget", "Week"])["Total Profit"].sum().unstack(fill_value=0.0)

    prof_daily = prof_pivot.div(DAYS_PER_WEEK)
    prev_daily_df = prof_daily[prev_weeks]
    peak_daily = prev_daily_df.max(axis=1)
    peak_w_series = prev_daily_df.idxmax(axis=1)
    cur_daily_series = prof_daily[w_cur] if w_cur in prof_daily.columns else pd.Series(0.0, index=prof_daily.index)
    candidates = (peak_daily - cur_daily_series)[lambda s: s >= PROFIT_CHANGE_USD]

    engine_cache: dict[tuple[pd.Period, pd.Period], AffiliateEngine] = {}
    rows = []
    for bt in candidates.index:
        peak_w = peak_w_series.at[bt]
        peak_d = float(peak_daily.at[bt])
        cur_d = float(cur_daily_series.at[bt])
        r_peak = float(rev_pivot.at[bt, peak_w]) if peak_w in rev_pivot.columns else 0.0
        r_cur = float(rev_pivot.at[bt, w_cur]) if w_cur in rev_pivot.columns else 0.0
        p_peak = peak_d * DAYS_PER_WEEK
        p_cur = cur_d * DAYS_PER_WEEK
        bd = dict(zip(BUDGET_DIMS, bt))

        key = (peak_w, w_cur)
        if key not in engine_cache:
            engine_cache[key] = AffiliateEngine.from_long(aff_week_long, "Week", peak_w, w_cur)
        aff = engine_cache[key].narrative(bd, p_cur - p_peak)

        prev_rev = float(rev_pivot.at[bt, prev_weeks[-1]]) if prev_weeks[-1] in rev_pivot.columns else 0.0
        rows.append({
            **bd,
            "Status": status_map.get(bt, ""),
            "日均利润最高周": week_label(peak_w),
            "最高周日均利润": peak_d,
            f"日均Total Profit({week_label(w_cur)})": cur_d,
            "利润变化幅度": cur_d - peak_d,
            f"日均Total Revenue(最高周)": r_peak / DAYS_PER_WEEK,
            f"日均Total Revenue({week_label(w_cur)})": r_cur / DAYS_PER_WEEK,
            f"Total Profit Rate(最高周)": profit_rate(r_peak, p_peak),
            f"Total Profit Rate({week_label(w_cur)})": profit_rate(r_cur, p_cur),
            "分Affiliate影响因素分析": aff,
            "是否为新老预算": budget_tag(r_cur, prev_rev),
        })

    out = pd.DataFrame(rows)
    if out.empty:
        return out
    return out.sort_values("利润变化幅度")


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------

def run(input_path: str, output_path: str, sheet: str = "sum") -> None:
    # 兼容 Sheet1 / sum
    xl = pd.ExcelFile(input_path)
    if sheet not in xl.sheet_names:
        sheet = xl.sheet_names[0]

    df = load_sum(input_path, sheet)
    w_cur, w_prev = latest_two_weeks(df)
    aff_week_long = build_affiliate_long(df, "Week")

    overall = module_overall(df, w_cur, w_prev)
    budget_table = module_budget_movers(df, w_cur, w_prev, aff_week_long)
    advertiser = module_advertiser(df, w_cur, w_prev)
    affiliate = module_affiliate(df, w_cur, w_prev)
    top10 = module_top10(df, w_cur, w_prev, aff_week_long)
    decline = module_decline_4w(df, w_cur, aff_week_long)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        overall.to_excel(writer, index=False, sheet_name="2_整体结论")
        budget_table.to_excel(writer, index=False, sheet_name="4_预算变动表")
        advertiser.to_excel(writer, index=False, sheet_name="5_广告主分析")
        affiliate.to_excel(writer, index=False, sheet_name="6_下游Affiliate")
        top10.to_excel(writer, index=False, sheet_name="7_Top10日均利润")
        decline.to_excel(writer, index=False, sheet_name="8_四周流水下滑")

    apply_formats(output_path)


def main() -> None:
    base = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description="网盟广告数据周报")
    parser.add_argument("--input", default=str(base / "周报数据.xlsx"), help="输入 Excel")
    parser.add_argument("--output", default=str(base / "周报输出.xlsx"), help="输出 Excel")
    parser.add_argument("--sheet", default="Sheet1", help="sum sheet 名称，默认 Sheet1")
    args = parser.parse_args()
    run(args.input, args.output, args.sheet)


if __name__ == "__main__":
    main()
