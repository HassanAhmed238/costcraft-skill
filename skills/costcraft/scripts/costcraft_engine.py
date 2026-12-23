#!/usr/bin/env python3
"""CostCraft by ESH — Deterministic Forecasting, Budgeting, Variance, Scenario, Validation & Construction EVM Engine.

Author: ESH | License: MIT
Pure Python 3.9+ standard library (optional openpyxl for .xlsx validation).
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import re
import sys
from pathlib import Path
from typing import Any

SUPPORTED_CURRENCIES = ("EGP", "USD", "EUR", "GBP", "AED", "SAR", "CAD", "AUD", "JPY")

ALL_FORECAST_METHODS = (
    "top_down",
    "bottom_up",
    "historical_trend",
    "driver_based",
    "percent_of_revenue",
    "moving_average",
    "exponential_smoothing",
    "linear_regression",
    "seasonal",
    "run_rate",
)

DEFAULT_ASSUMPTIONS: dict[str, float] = {
    "revenueGrowthRate": 10.0,
    "salesVolumeGrowth": 0.0,
    "sellingPriceChange": 0.0,
    "cogsPercent": 50.0,
    "salaryGrowthRate": 5.0,
    "marketingGrowthRate": 5.0,
    "inflationRate": 3.0,
    "opexGrowthRate": 5.0,
    "interestRate": 0.0,
    "taxRate": 22.5,
    "depreciationRate": 10.0,
    "dsoDays": 30.0,
    "dpoDays": 30.0,
    "dioDays": 30.0,
}

ZERO_SCENARIO: dict[str, Any] = {
    "revenueGrowthDelta": 0.0,
    "salesVolumeDelta": 0.0,
    "sellingPriceDelta": 0.0,
    "cogsPercentDelta": 0.0,
    "payrollGrowthDelta": 0.0,
    "marketingGrowthDelta": 0.0,
    "inflationDelta": 0.0,
    "opexGrowthDelta": 0.0,
    "interestRateDelta": 0.0,
    "customDriverDeltas": {},
}

DEFAULT_VARIANCE_RULES: dict[str, str] = {
    "productRevenue": "higher_favorable",
    "serviceRevenue": "higher_favorable",
    "subscriptionRevenue": "higher_favorable",
    "otherRevenue": "higher_favorable",
    "totalRevenue": "higher_favorable",
    "totalCogs": "lower_favorable",
    "grossProfit": "higher_favorable",
    "salariesWages": "lower_favorable",
    "marketingExpenses": "lower_favorable",
    "rent": "lower_favorable",
    "utilities": "lower_favorable",
    "administrativeExpenses": "lower_favorable",
    "researchAndDevelopment": "lower_favorable",
    "technologyExpenses": "lower_favorable",
    "depreciationAndAmortization": "lower_favorable",
    "otherOperatingExpenses": "lower_favorable",
    "totalOperatingExpenses": "lower_favorable",
    "ebitda": "higher_favorable",
    "netIncome": "higher_favorable",
}

NUMERIC_RECORD_FIELDS = (
    "productRevenue",
    "serviceRevenue",
    "subscriptionRevenue",
    "otherRevenue",
    "directLabor",
    "rawMaterials",
    "productionCosts",
    "otherDirectCosts",
    "salariesWages",
    "marketingExpenses",
    "rent",
    "utilities",
    "administrativeExpenses",
    "researchAndDevelopment",
    "technologyExpenses",
    "depreciationAndAmortization",
    "otherOperatingExpenses",
    "interestExpense",
    "financingCashFlow",
    "capex",
    "accountsReceivable",
    "accountsPayable",
    "inventory",
    "unitsSold",
    "customers",
    "headcount",
)


def _num(val: Any, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    try:
        f = float(val)
        return f if math.isfinite(f) else default
    except (TypeError, ValueError):
        return default


def _opt_num(val: Any) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    try:
        f = float(val)
        return f if math.isfinite(f) else None
    except (TypeError, ValueError):
        return None


def safe_divide(numerator: float, denominator: float, fallback: float = 0.0) -> float:
    if not math.isfinite(numerator) or not math.isfinite(denominator) or denominator == 0:
        return fallback
    return numerator / denominator


def calculate_growth_rate(current: float, previous: float) -> float | None:
    if not math.isfinite(current) or not math.isfinite(previous) or previous == 0:
        return None
    return ((current / previous) - 1.0) * 100.0


def calculate_pct_of_revenue(item: float, revenue: float) -> float:
    if not math.isfinite(item) or not math.isfinite(revenue) or revenue == 0:
        return 0.0
    return (item / revenue) * 100.0


def _annual_pct_to_monthly_mult(annual_pct: float) -> float:
    rate = annual_pct / 100.0
    if rate <= -1.0:
        return 0.0
    return (1.0 + rate) ** (1.0 / 12.0)


def _parse_period_ym(period: str, fallback_year: int = 2026, fallback_month: int = 1) -> tuple[int, int]:
    m = re.match(r"^(\d{4})[-/](\d{1,2})", str(period or "").strip())
    if m:
        yr = int(m.group(1))
        mo = max(1, min(12, int(m.group(2))))
        return yr, mo
    return fallback_year, fallback_month


def _normalize_record(raw: dict[str, Any], idx: int = 0, default_origin: str = "historical") -> dict[str, Any]:
    yr, mo = _parse_period_ym(raw.get("period", ""), int(raw.get("year", 2026)), int(raw.get("month", (idx % 12) + 1)))
    rec: dict[str, Any] = {
        "period": raw.get("period") or f"{yr}-{mo:02d}",
        "year": int(raw.get("year", yr)),
        "month": int(raw.get("month", mo)),
        "quarter": int(raw.get("quarter", (mo - 1) // 3 + 1)),
        "dataOrigin": raw.get("dataOrigin", default_origin),
    }
    for f in NUMERIC_RECORD_FIELDS:
        rec[f] = _num(raw.get(f), 0.0)
    for opt in ("taxExpense", "operatingCashFlow", "investingCashFlow", "beginningCashBalance"):
        if opt in raw and _opt_num(raw.get(opt)) is not None:
            rec[opt] = _opt_num(raw.get(opt))
    return rec


# ---------------------------------------------------------------------------
# 1. Statement Math (parity with statementMath.ts)
# ---------------------------------------------------------------------------

def compute_period_statement(
    record: dict[str, Any],
    assumptions: dict[str, float],
    previous_ending_cash: float | None = None,
    previous_non_cash_wc: float | None = None,
) -> dict[str, Any]:
    rec = _normalize_record(record)
    total_revenue = (
        rec["productRevenue"]
        + rec["serviceRevenue"]
        + rec["subscriptionRevenue"]
        + rec["otherRevenue"]
    )
    total_cogs = (
        rec["directLabor"]
        + rec["rawMaterials"]
        + rec["productionCosts"]
        + rec["otherDirectCosts"]
    )
    gross_profit = total_revenue - total_cogs
    gross_profit_margin = calculate_pct_of_revenue(gross_profit, total_revenue)

    opex_excl_da = (
        rec["salariesWages"]
        + rec["marketingExpenses"]
        + rec["rent"]
        + rec["utilities"]
        + rec["administrativeExpenses"]
        + rec["researchAndDevelopment"]
        + rec["technologyExpenses"]
        + rec["otherOperatingExpenses"]
    )
    da = rec["depreciationAndAmortization"]
    total_opex = opex_excl_da + da

    ebit = gross_profit - total_opex
    ebitda = ebit + da

    interest = rec["interestExpense"]
    pbt = ebit - interest

    explicit_tax = _opt_num(rec.get("taxExpense"))
    if explicit_tax is not None:
        computed_tax = explicit_tax
    else:
        tax_rate = _num(assumptions.get("taxRate"), 0.0)
        computed_tax = pbt * (tax_rate / 100.0) if pbt > 0 else 0.0

    net_income = pbt - computed_tax
    net_profit_margin = calculate_pct_of_revenue(net_income, total_revenue)

    ar = rec["accountsReceivable"]
    ap = rec["accountsPayable"]
    inv = rec["inventory"]
    non_cash_wc = ar + inv - ap
    wc_change = (non_cash_wc - previous_non_cash_wc) if previous_non_cash_wc is not None else 0.0

    explicit_ocf = _opt_num(rec.get("operatingCashFlow"))
    ocf = explicit_ocf if explicit_ocf is not None else (net_income + da - wc_change)

    explicit_icf = _opt_num(rec.get("investingCashFlow"))
    icf = explicit_icf if explicit_icf is not None else (-rec["capex"])

    fcf = rec["financingCashFlow"]
    net_change_cash = ocf + icf + fcf

    if previous_ending_cash is not None:
        beginning_cash = previous_ending_cash
    elif _opt_num(rec.get("beginningCashBalance")) is not None:
        beginning_cash = float(rec["beginningCashBalance"])
    else:
        beginning_cash = 0.0

    ending_cash = beginning_cash + net_change_cash
    working_capital = ending_cash + ar + inv - ap

    ann_rev = total_revenue * 12.0
    ann_cogs = total_cogs * 12.0
    dso = (ar / ann_rev) * 365.0 if ann_rev > 0 else _num(assumptions.get("dsoDays"), 30.0)
    dpo = (ap / ann_cogs) * 365.0 if ann_cogs > 0 else _num(assumptions.get("dpoDays"), 30.0)
    dio = (inv / ann_cogs) * 365.0 if ann_cogs > 0 else _num(assumptions.get("dioDays"), 30.0)

    out = dict(rec)
    out.update(
        {
            "beginningCashBalance": beginning_cash,
            "totalRevenue": total_revenue,
            "totalCogs": total_cogs,
            "grossProfit": gross_profit,
            "grossProfitMargin": gross_profit_margin,
            "operatingExpensesExclDA": opex_excl_da,
            "totalOperatingExpenses": total_opex,
            "ebitda": ebitda,
            "ebit": ebit,
            "profitBeforeTax": pbt,
            "computedTax": computed_tax,
            "netIncome": net_income,
            "netProfitMargin": net_profit_margin,
            "operatingCashFlowComputed": ocf,
            "investingCashFlow": icf,
            "financingCashFlow": fcf,
            "netChangeInCash": net_change_cash,
            "endingCashBalance": ending_cash,
            "workingCapital": working_capital,
            "dso": dso,
            "dpo": dpo,
            "dio": dio,
        }
    )
    return out


def compute_statement_series(
    records: list[dict[str, Any]],
    assumptions: dict[str, float],
    initial_opening_cash: float | None = None,
) -> list[dict[str, Any]]:
    prev_cash = initial_opening_cash
    prev_non_cash_wc: float | None = None
    result: list[dict[str, Any]] = []
    for idx, raw in enumerate(records):
        rec = _normalize_record(raw, idx)
        start_cash = (
            float(rec["beginningCashBalance"])
            if idx == 0 and _opt_num(rec.get("beginningCashBalance")) is not None
            else prev_cash
        )
        computed = compute_period_statement(rec, assumptions, start_cash, prev_non_cash_wc)
        prev_cash = computed["endingCashBalance"]
        prev_non_cash_wc = rec["accountsReceivable"] + rec["inventory"] - rec["accountsPayable"]
        result.append(computed)
    return result


def sum_statement_series(series: list[dict[str, Any]]) -> dict[str, float]:
    keys = (
        "totalRevenue",
        "totalCogs",
        "grossProfit",
        "totalOperatingExpenses",
        "ebitda",
        "ebit",
        "profitBeforeTax",
        "computedTax",
        "netIncome",
        "investingCashFlow",
        "financingCashFlow",
        "netChangeInCash",
        "capex",
    )
    if not series:
        empty = {k: 0.0 for k in keys}
        empty.update({"grossProfitMargin": 0.0, "netProfitMargin": 0.0, "operatingCashFlow": 0.0, "endingCashBalance": 0.0})
        return empty
    totals = {k: sum(_num(p.get(k)) for p in series) for k in keys}
    totals["operatingCashFlow"] = sum(_num(p.get("operatingCashFlowComputed")) for p in series)
    totals["grossProfitMargin"] = calculate_pct_of_revenue(totals["grossProfit"], totals["totalRevenue"])
    totals["netProfitMargin"] = calculate_pct_of_revenue(totals["netIncome"], totals["totalRevenue"])
    totals["endingCashBalance"] = _num(series[-1].get("endingCashBalance"))
    return totals


# ---------------------------------------------------------------------------
# 2. Forecasting Engine — All 10 Methods (parity with forecastEngine.ts)
# ---------------------------------------------------------------------------

def _merge_assumptions(base: dict[str, Any], overrides: dict[str, Any]) -> dict[str, float]:
    eff = dict(DEFAULT_ASSUMPTIONS)
    for k, v in (base or {}).items():
        if v is not None:
            eff[k] = _num(v, eff.get(k, 0.0))
    ov = dict(ZERO_SCENARIO)
    ov.update(overrides or {})
    eff["revenueGrowthRate"] += _num(ov["revenueGrowthDelta"])
    eff["salesVolumeGrowth"] += _num(ov["salesVolumeDelta"])
    eff["sellingPriceChange"] += _num(ov["sellingPriceDelta"])
    eff["cogsPercent"] = max(0.0, min(100.0, eff["cogsPercent"] + _num(ov["cogsPercentDelta"])))
    eff["salaryGrowthRate"] += _num(ov["payrollGrowthDelta"])
    eff["marketingGrowthRate"] += _num(ov["marketingGrowthDelta"])
    eff["inflationRate"] += _num(ov["inflationDelta"])
    eff["opexGrowthRate"] += _num(ov["opexGrowthDelta"])
    eff["interestRate"] = max(0.0, eff["interestRate"] + _num(ov["interestRateDelta"]))
    return eff


def compute_linear_regression(series: list[dict[str, Any]]) -> dict[str, Any]:
    n = len(series)
    if n < 2:
        val = _num(series[0]["totalRevenue"]) if n == 1 else 0.0
        return {
            "slope": 0.0,
            "intercept": val,
            "rSquared": 0.0,
            "equation": f"y = {val:.2f}",
            "fittedHistorical": [{"period": s["period"], "actual": s["totalRevenue"], "fitted": s["totalRevenue"]} for s in series],
            "caveat": "At least 2 historical periods are required for linear regression. Correlation or trend fit does not imply causation.",
        }
    sum_x = sum(i + 1 for i in range(n))
    sum_y = sum(s["totalRevenue"] for s in series)
    sum_xy = sum((i + 1) * s["totalRevenue"] for i, s in enumerate(series))
    sum_xx = sum((i + 1) ** 2 for i in range(n))
    mean_x = sum_x / n
    mean_y = sum_y / n
    denom = sum_xx - n * mean_x * mean_x
    slope = (sum_xy - n * mean_x * mean_y) / denom if denom != 0 else 0.0
    intercept = mean_y - slope * mean_x

    ss_res = 0.0
    ss_tot = 0.0
    fitted_hist = []
    for i, s in enumerate(series):
        fitted = slope * (i + 1) + intercept
        ss_res += (s["totalRevenue"] - fitted) ** 2
        ss_tot += (s["totalRevenue"] - mean_y) ** 2
        fitted_hist.append({"period": s["period"], "actual": s["totalRevenue"], "fitted": fitted})

    r_sq = max(0.0, min(1.0, 1.0 - ss_res / ss_tot)) if ss_tot > 0 else 0.0
    sign = "+" if intercept >= 0 else "-"
    return {
        "slope": slope,
        "intercept": intercept,
        "rSquared": r_sq,
        "equation": f"y = {slope:.2f}x {sign} {abs(intercept):.2f}",
        "fittedHistorical": fitted_hist,
        "caveat": "Linear regression fits a straight trend line to historical totals. Correlation or high R-squared does not imply causation, and structural, seasonal, or macroeconomic shifts are not modeled.",
    }


def compute_seasonal_indices(series: list[dict[str, Any]]) -> dict[str, Any]:
    sums = [0.0] * 12
    counts = [0] * 12
    by_year: dict[int, list[float]] = {}
    for rec in series:
        idx = (int(rec["month"]) - 1) % 12
        sums[idx] += _num(rec["totalRevenue"])
        counts[idx] += 1
        yr = int(rec["year"])
        q_idx = max(0, min(3, int(rec["quarter"]) - 1))
        by_year.setdefault(yr, [0.0, 0.0, 0.0, 0.0])[q_idx] += _num(rec["totalRevenue"])

    month_avgs = [sums[i] / counts[i] if counts[i] > 0 else 0.0 for i in range(12)]
    nz = [v for v in month_avgs if v > 0]
    overall_avg = sum(nz) / len(nz) if nz else 0.0
    indices = [(m / overall_avg if m > 0 else 1.0) for m in month_avgs] if overall_avg > 0 else [1.0] * 12
    idx_sum = sum(indices)
    if idx_sum > 0:
        indices = [(v / idx_sum) * 12.0 for v in indices]

    year_cmp = [
        {"year": yr, "quarterlyTotals": qs, "annualTotal": sum(qs)}
        for yr, qs in sorted(by_year.items())
    ]
    return {"monthlyIndices": indices, "yearComparison": year_cmp}


def _split_revenue(total_rev: float, base_rec: dict[str, Any] | None) -> dict[str, float]:
    if not base_rec:
        return {
            "productRevenue": total_rev * 0.55,
            "serviceRevenue": total_rev * 0.25,
            "subscriptionRevenue": total_rev * 0.15,
            "otherRevenue": total_rev * 0.05,
        }
    base_tot = (
        base_rec["productRevenue"]
        + base_rec["serviceRevenue"]
        + base_rec["subscriptionRevenue"]
        + base_rec["otherRevenue"]
    )
    if base_tot <= 0:
        return {"productRevenue": total_rev, "serviceRevenue": 0.0, "subscriptionRevenue": 0.0, "otherRevenue": 0.0}
    return {
        "productRevenue": total_rev * (base_rec["productRevenue"] / base_tot),
        "serviceRevenue": total_rev * (base_rec["serviceRevenue"] / base_tot),
        "subscriptionRevenue": total_rev * (base_rec["subscriptionRevenue"] / base_tot),
        "otherRevenue": total_rev * (base_rec["otherRevenue"] / base_tot),
    }


def _distribute_costs(
    revenue: float,
    month_idx: int,
    base_rec: dict[str, Any] | None,
    eff: dict[str, float],
) -> dict[str, float]:
    total_cogs = max(0.0, revenue * (eff["cogsPercent"] / 100.0))
    base_cogs = (
        base_rec["directLabor"] + base_rec["rawMaterials"] + base_rec["productionCosts"] + base_rec["otherDirectCosts"]
        if base_rec
        else 0.0
    )
    dl = base_rec["directLabor"] / base_cogs if (base_rec and base_cogs > 0) else 0.35
    rm = base_rec["rawMaterials"] / base_cogs if (base_rec and base_cogs > 0) else 0.40
    pr = base_rec["productionCosts"] / base_cogs if (base_rec and base_cogs > 0) else 0.15
    od = max(0.0, 1.0 - dl - rm - pr)

    opex_mult = _annual_pct_to_monthly_mult(eff["opexGrowthRate"] + eff["inflationRate"]) ** (month_idx + 1)
    sal_mult = _annual_pct_to_monthly_mult(eff["salaryGrowthRate"]) ** (month_idx + 1)
    mkt_mult = _annual_pct_to_monthly_mult(eff["marketingGrowthRate"]) ** (month_idx + 1)
    inf_mult = _annual_pct_to_monthly_mult(eff["inflationRate"]) ** (month_idx + 1)

    return {
        "directLabor": total_cogs * dl,
        "rawMaterials": total_cogs * rm,
        "productionCosts": total_cogs * pr,
        "otherDirectCosts": total_cogs * od,
        "salariesWages": base_rec["salariesWages"] * sal_mult if base_rec else revenue * 0.22,
        "marketingExpenses": base_rec["marketingExpenses"] * mkt_mult if base_rec else revenue * 0.08,
        "rent": base_rec["rent"] * inf_mult if base_rec else revenue * 0.04,
        "utilities": base_rec["utilities"] * opex_mult if base_rec else revenue * 0.015,
        "administrativeExpenses": base_rec["administrativeExpenses"] * opex_mult if base_rec else revenue * 0.05,
        "researchAndDevelopment": base_rec["researchAndDevelopment"] * opex_mult if base_rec else revenue * 0.04,
        "technologyExpenses": base_rec["technologyExpenses"] * opex_mult if base_rec else revenue * 0.03,
        "otherOperatingExpenses": base_rec["otherOperatingExpenses"] * opex_mult if base_rec else revenue * 0.02,
        "interestExpense": base_rec["interestExpense"] if base_rec else 0.0,
    }


def _derive_wc_capex(
    records: list[dict[str, Any]],
    eff: dict[str, float],
    wc_cfg: dict[str, Any],
    last_hist: dict[str, Any] | None,
) -> list[dict[str, Any]]:
    annual_capex = (
        _num(wc_cfg.get("capitalInvestments"))
        + _num(wc_cfg.get("equipmentPurchases"))
        + _num(wc_cfg.get("assetAcquisitions"))
    )
    monthly_capex = annual_capex / 12.0
    depr_rate = _num(eff.get("depreciationRate")) / 100.0
    cum_assets = _num(wc_cfg.get("grossFixedAssetsOpening"))
    opening_cash = last_hist["endingCashBalance"] if last_hist else _num(wc_cfg.get("beginningCashBalance"))

    enriched = []
    for idx, rec in enumerate(records):
        r = dict(rec)
        rev = r["productRevenue"] + r["serviceRevenue"] + r["subscriptionRevenue"] + r["otherRevenue"]
        cogs = r["directLabor"] + r["rawMaterials"] + r["productionCosts"] + r["otherDirectCosts"]
        cum_assets += monthly_capex
        if _num(r.get("depreciationAndAmortization")) <= 0:
            r["depreciationAndAmortization"] = (cum_assets * depr_rate) / 12.0
        r["accountsReceivable"] = (rev * 12.0 * eff["dsoDays"]) / 365.0
        r["accountsPayable"] = (cogs * 12.0 * eff["dpoDays"]) / 365.0
        r["inventory"] = (cogs * 12.0 * eff["dioDays"]) / 365.0
        if _num(r.get("capex")) <= 0:
            r["capex"] = monthly_capex
        if _opt_num(r.get("investingCashFlow")) is None or _num(r.get("investingCashFlow")) == 0:
            r["investingCashFlow"] = -r["capex"]
        if idx == 0:
            r["beginningCashBalance"] = opening_cash
        enriched.append(r)
    return enriched


def aggregate_series(series: list[dict[str, Any]], period_type: str, origin: str = "forecast") -> list[dict[str, Any]]:
    if not series:
        return []
    if period_type in ("monthly", "rolling"):
        rows = []
        for idx, p in enumerate(series):
            rows.append(
                {
                    "label": p["period"],
                    "subLabel": f"Q{p['quarter']} {p['year']}",
                    "origin": origin,
                    "totalRevenue": p["totalRevenue"],
                    "totalCogs": p["totalCogs"],
                    "grossProfit": p["grossProfit"],
                    "grossProfitMargin": p["grossProfitMargin"],
                    "totalOperatingExpenses": p["totalOperatingExpenses"],
                    "ebitda": p["ebitda"],
                    "ebit": p["ebit"],
                    "netIncome": p["netIncome"],
                    "operatingCashFlow": p["operatingCashFlowComputed"],
                    "endingCashBalance": p["endingCashBalance"],
                    "workingCapital": p["workingCapital"],
                    "growthPct": calculate_growth_rate(p["totalRevenue"], series[idx - 1]["totalRevenue"]) if idx > 0 else None,
                }
            )
        return rows

    groups: dict[str, list[dict[str, Any]]] = {}
    order: list[str] = []
    for p in series:
        key = f"{p['year']}-Q{p['quarter']}" if period_type == "quarterly" else f"FY {p['year']}"
        if key not in groups:
            groups[key] = []
            order.append(key)
        groups[key].append(p)

    rows = []
    for idx, key in enumerate(order):
        items = groups[key]
        s = sum_statement_series(items)
        prev_rev = sum(x["totalRevenue"] for x in groups[order[idx - 1]]) if idx > 0 else None
        rows.append(
            {
                "label": key,
                "subLabel": f"{len(items)} mo{'s' if len(items) != 1 else ''}",
                "origin": origin,
                "totalRevenue": s["totalRevenue"],
                "totalCogs": s["totalCogs"],
                "grossProfit": s["grossProfit"],
                "grossProfitMargin": s["grossProfitMargin"],
                "totalOperatingExpenses": s["totalOperatingExpenses"],
                "ebitda": s["ebitda"],
                "ebit": s["ebit"],
                "netIncome": s["netIncome"],
                "operatingCashFlow": s["operatingCashFlow"],
                "endingCashBalance": s["endingCashBalance"],
                "workingCapital": items[-1]["workingCapital"],
                "growthPct": calculate_growth_rate(s["totalRevenue"], prev_rev) if prev_rev is not None else None,
            }
        )
    return rows


def run_forecast(payload: dict[str, Any], method_override: str | None = None, scenario_overrides: dict[str, Any] | None = None) -> dict[str, Any]:
    currency = payload.get("currency", "EGP")
    fc_cfg = payload.get("forecastConfig", {})
    method = method_override or payload.get("method") or fc_cfg.get("activeMethod", "historical_trend")
    if method not in ALL_FORECAST_METHODS:
        raise ValueError(f"Unknown forecast method '{method}'. Choose from: {', '.join(ALL_FORECAST_METHODS)}")

    ov = dict(ZERO_SCENARIO)
    ov.update(scenario_overrides or {})
    eff = _merge_assumptions(payload.get("assumptions", {}), ov)
    wc_cfg = fc_cfg.get("workingCapitalAndCapex", payload.get("workingCapitalAndCapex", {}))
    warnings: list[str] = []

    raw_hist = sorted(payload.get("historicalData", []), key=lambda r: str(r.get("period", "")))
    hist_series = compute_statement_series(raw_hist, eff, _num(wc_cfg.get("beginningCashBalance")))
    last_hist = hist_series[-1] if hist_series else None

    period_type = payload.get("period_type") or fc_cfg.get("periodType", "monthly")
    horizon_months = int(
        payload.get("horizon_months")
        or (fc_cfg.get("rollingHorizonMonths", 12) if period_type == "rolling" else 12)
    )
    fy = int(payload.get("financialYear", 2026))
    start_year = (last_hist["year"] + 1 if last_hist["month"] == 12 else last_hist["year"]) if last_hist else fy
    start_month = (1 if last_hist["month"] == 12 else last_hist["month"] + 1) if last_hist else 1

    def ym(offset: int) -> tuple[int, int]:
        total = start_year * 12 + (start_month - 1) + offset
        return total // 12, (total % 12) + 1

    raw_fc: list[dict[str, Any]] = []
    stats: dict[str, Any] = {}

    if method == "top_down":
        td = fc_cfg.get("topDown", payload.get("topDown", {}))
        base_target = _num(td.get("totalRevenueTarget"))
        exp_growth = _num(td.get("expectedAnnualGrowth")) + _num(ov["revenueGrowthDelta"])
        annual_target = base_target * (1.0 + exp_growth / 100.0)
        if base_target <= 0:
            warnings.append("Top-Down revenue target is zero or negative. Provide a positive target.")
        mode = td.get("distributionMode", "equal")
        if mode == "seasonal_weights" and td.get("monthlyWeights"):
            ws = [max(0.0, _num(w)) for w in td["monthlyWeights"][:12]]
            ws += [1.0] * (12 - len(ws))
            s = sum(ws)
            weights = [w / s for w in ws] if s > 0 else [1.0 / 12.0] * 12
        elif mode == "quarterly_profile":
            raw_w = [0.075, 0.075, 0.08, 0.08, 0.083, 0.085, 0.085, 0.085, 0.087, 0.087, 0.088, 0.09]
            s = sum(raw_w)
            weights = [w / s for w in raw_w]
        else:
            weights = [1.0 / 12.0] * 12

        for i in range(horizon_months):
            y, m = ym(i)
            yr_target = annual_target * ((1.0 + exp_growth / 100.0) ** (i // 12))
            rev = yr_target * weights[(m - 1) % 12]
            rec = _normalize_record({"period": f"{y}-{m:02d}", "year": y, "month": m, "dataOrigin": "forecast", **_split_revenue(rev, last_hist), **_distribute_costs(rev, i, last_hist, eff)}, i, "forecast")
            raw_fc.append(rec)

    elif method == "bottom_up":
        rows = fc_cfg.get("bottomUp", payload.get("bottomUp", {})).get("rows", [])
        if not rows:
            warnings.append("No Bottom-Up driver rows defined.")
        for i in range(horizon_months):
            y, m = ym(i)
            rec = _normalize_record({"period": f"{y}-{m:02d}", "year": y, "month": m, "dataOrigin": "forecast"}, i, "forecast")
            for row in rows:
                mg = _num(row.get("monthlyGrowthPct"))
                vm, pm = 1.0, 1.0
                cat = row.get("category", "revenue")
                target = row.get("targetLine", "productRevenue")
                if cat == "revenue":
                    vm = 1.0 + _num(ov["salesVolumeDelta"]) / 100.0
                    pm = 1.0 + _num(ov["sellingPriceDelta"]) / 100.0
                    mg += _num(ov["revenueGrowthDelta"]) / 12.0
                elif target == "salariesWages":
                    mg += _num(ov["payrollGrowthDelta"]) / 12.0
                elif cat == "opex":
                    mg += _num(ov["opexGrowthDelta"]) / 12.0
                val = max(0.0, _num(row.get("volume")) * vm * _num(row.get("unitValue")) * pm * ((1.0 + mg / 100.0) ** i))
                if target in rec and isinstance(rec[target], (int, float)):
                    rec[target] += val
            if _num(ov["cogsPercentDelta"]) != 0:
                tot_rev = rec["productRevenue"] + rec["serviceRevenue"] + rec["subscriptionRevenue"] + rec["otherRevenue"]
                rec["productionCosts"] = max(0.0, rec["productionCosts"] + tot_rev * (_num(ov["cogsPercentDelta"]) / 100.0))
            raw_fc.append(rec)

    elif method == "historical_trend":
        ht = fc_cfg.get("historicalTrend", payload.get("historicalTrend", {}))
        if len(hist_series) < 2:
            warnings.append("Historical Trend requires at least 2 historical periods. Falling back to 0% baseline growth.")
        override_g = _opt_num(ht.get("overrideGrowthRate"))
        monthly_g = 0.0
        if override_g is not None:
            monthly_g = ((1.0 + override_g / 100.0) ** (1.0 / 12.0) - 1.0) * 100.0
        elif len(hist_series) >= 2:
            basis = ht.get("basis", "avg_monthly")
            if basis == "mom":
                monthly_g = calculate_growth_rate(hist_series[-1]["totalRevenue"], hist_series[-2]["totalRevenue"]) or 0.0
            elif basis == "yoy" and len(hist_series) >= 13:
                yoy = calculate_growth_rate(hist_series[-1]["totalRevenue"], hist_series[-13]["totalRevenue"]) or 0.0
                monthly_g = ((1.0 + yoy / 100.0) ** (1.0 / 12.0) - 1.0) * 100.0
            else:
                rates = [
                    g for k in range(1, len(hist_series))
                    if (g := calculate_growth_rate(hist_series[k]["totalRevenue"], hist_series[k - 1]["totalRevenue"])) is not None
                ]
                monthly_g = sum(rates) / len(rates) if rates else 0.0
        eff_mult = (1.0 + monthly_g / 100.0) * _annual_pct_to_monthly_mult(_num(ov["revenueGrowthDelta"]))
        base_rev = last_hist["totalRevenue"] if last_hist else 0.0
        for i in range(horizon_months):
            y, m = ym(i)
            rev = max(0.0, base_rev * (eff_mult ** (i + 1)))
            rec = _normalize_record({"period": f"{y}-{m:02d}", "year": y, "month": m, "dataOrigin": "forecast", **_split_revenue(rev, last_hist), **_distribute_costs(rev, i, last_hist, eff)}, i, "forecast")
            raw_fc.append(rec)

    elif method == "driver_based":
        drivers = fc_cfg.get("driverBased", payload.get("driverBased", {})).get("drivers", [])
        if not drivers:
            warnings.append("No operational drivers configured in Driver-Based Forecasting.")
        for i in range(horizon_months):
            y, m = ym(i)
            rec = _normalize_record({"period": f"{y}-{m:02d}", "year": y, "month": m, "dataOrigin": "forecast"}, i, "forecast")
            for drv in drivers:
                dtype = drv.get("driverType")
                if dtype == "pct_of_revenue":
                    continue
                g_adj = _num(drv.get("annualGrowthPct"))
                base_mult = 1.0
                if dtype == "volume_x_price":
                    g_adj += _num(ov["revenueGrowthDelta"])
                    base_mult = (1.0 + _num(ov["salesVolumeDelta"]) / 100.0) * (1.0 + _num(ov["sellingPriceDelta"]) / 100.0)
                elif dtype == "headcount_x_salary":
                    g_adj += _num(ov["payrollGrowthDelta"])
                elif dtype == "contractual_escalation":
                    g_adj += _num(ov["inflationDelta"])
                else:
                    g_adj += _num(ov["opexGrowthDelta"])
                val = max(0.0, _num(drv.get("baseDriverValue")) * _num(drv.get("rateOrMultiplier")) * base_mult * (_annual_pct_to_monthly_mult(g_adj) ** i))
                t = drv.get("targetLine", "productRevenue")
                if t in rec and isinstance(rec[t], (int, float)):
                    rec[t] += val
            rev = rec["productRevenue"] + rec["serviceRevenue"] + rec["subscriptionRevenue"] + rec["otherRevenue"]
            for drv in drivers:
                if drv.get("driverType") != "pct_of_revenue":
                    continue
                pct = _num(drv.get("rateOrMultiplier"))
                t = drv.get("targetLine", "otherOperatingExpenses")
                if t == "marketingExpenses":
                    pct = max(0.0, pct + _num(ov["marketingGrowthDelta"]) * 0.25)
                elif t in ("directLabor", "rawMaterials", "productionCosts"):
                    pct = max(0.0, pct + _num(ov["cogsPercentDelta"]))
                val = max(0.0, rev * (pct / 100.0))
                if t in rec and isinstance(rec[t], (int, float)):
                    rec[t] += val
            raw_fc.append(rec)

    elif method == "percent_of_revenue":
        por = fc_cfg.get("percentOfRevenue", payload.get("percentOfRevenue", {}))
        ratios = por.get("ratios", {})
        base_rev = last_hist["totalRevenue"] if last_hist else _num(fc_cfg.get("topDown", {}).get("totalRevenueTarget")) / 12.0
        if base_rev <= 0:
            warnings.append("No baseline revenue found in historical data or Top-Down target.")
        mult = _annual_pct_to_monthly_mult(_num(por.get("projectedAnnualRevenueGrowth"), eff["revenueGrowthRate"]) + _num(ov["revenueGrowthDelta"]))
        for i in range(horizon_months):
            y, m = ym(i)
            rev = max(0.0, base_rev * (mult ** (i + 1)))
            cogs_ratio = max(0.0, _num(ratios.get("cogsPct"), eff["cogsPercent"]) + _num(ov["cogsPercentDelta"])) / 100.0
            opex_scale = 1.0 + _num(ov["opexGrowthDelta"]) / 100.0
            mkt_ratio = max(0.0, (_num(ratios.get("marketingPct"), 8.0) / 100.0) * (1.0 + _num(ov["marketingGrowthDelta"]) / 100.0))
            sal_ratio = max(0.0, (_num(ratios.get("salariesPct"), 22.0) / 100.0) * (1.0 + _num(ov["payrollGrowthDelta"]) / 100.0))
            tot_cogs = rev * cogs_ratio
            rec = _normalize_record(
                {
                    "period": f"{y}-{m:02d}",
                    "year": y,
                    "month": m,
                    "dataOrigin": "forecast",
                    **_split_revenue(rev, last_hist),
                    "directLabor": tot_cogs * 0.35,
                    "rawMaterials": tot_cogs * 0.40,
                    "productionCosts": tot_cogs * 0.15,
                    "otherDirectCosts": tot_cogs * 0.10,
                    "salariesWages": rev * sal_ratio,
                    "marketingExpenses": rev * mkt_ratio,
                    "rent": rev * (_num(ratios.get("rentPct"), 4.0) / 100.0),
                    "utilities": rev * (_num(ratios.get("utilitiesPct"), 1.5) / 100.0) * opex_scale,
                    "administrativeExpenses": rev * (_num(ratios.get("adminPct"), 5.0) / 100.0) * opex_scale,
                    "researchAndDevelopment": rev * (_num(ratios.get("rndPct"), 4.0) / 100.0) * opex_scale,
                    "technologyExpenses": rev * (_num(ratios.get("techPct"), 3.0) / 100.0) * opex_scale,
                    "otherOperatingExpenses": rev * (_num(ratios.get("otherOpexPct"), 2.0) / 100.0) * opex_scale,
                    "interestExpense": last_hist["interestExpense"] if last_hist else 0.0,
                },
                i,
                "forecast",
            )
            raw_fc.append(rec)

    elif method == "moving_average":
        ma = fc_cfg.get("movingAverage", payload.get("movingAverage", {}))
        win = ma.get("window", 3)
        k = max(1, round(_num(ma.get("customWindow"), 3))) if win == "custom" else max(1, int(win))
        if not hist_series:
            warnings.append("Moving Average requires historical financial data.")
        elif len(hist_series) < k:
            warnings.append(f"Historical dataset has {len(hist_series)} periods, fewer than the {k}-month window. Averaging available periods.")
        buf = [s["totalRevenue"] for s in hist_series]
        for i in range(horizon_months):
            y, m = ym(i)
            sl = buf[-k:]
            avg = sum(sl) / len(sl) if sl else 0.0
            adj = avg * (1.0 + _num(ov["revenueGrowthDelta"]) / 100.0 / 12.0)
            buf.append(adj)
            rec = _normalize_record({"period": f"{y}-{m:02d}", "year": y, "month": m, "dataOrigin": "forecast", **_split_revenue(adj, last_hist), **_distribute_costs(adj, i, last_hist, eff)}, i, "forecast")
            raw_fc.append(rec)

    elif method == "exponential_smoothing":
        es = fc_cfg.get("exponentialSmoothing", payload.get("exponentialSmoothing", {}))
        alpha = max(0.05, min(0.95, _num(es.get("alpha"), 0.3)))
        if not hist_series:
            warnings.append("Exponential Smoothing requires historical financial data.")
        level = hist_series[0]["totalRevenue"] if hist_series else 0.0
        fitted_hist = []
        sq_err = 0.0
        abs_pct_err = 0.0
        pct_count = 0
        for i, s in enumerate(hist_series):
            actual = s["totalRevenue"]
            if i > 0:
                err = actual - level
                sq_err += err * err
                if actual != 0:
                    abs_pct_err += abs(err / actual) * 100.0
                    pct_count += 1
            level = alpha * actual + (1.0 - alpha) * level
            fitted_hist.append({"period": s["period"], "actual": actual, "smoothed": level})
        n_err = max(1, len(hist_series) - 1)
        stats["smoothingStats"] = {
            "alpha": alpha,
            "mse": sq_err / n_err,
            "mape": abs_pct_err / pct_count if pct_count > 0 else 0.0,
            "fittedHistorical": fitted_hist,
        }
        for i in range(horizon_months):
            y, m = ym(i)
            rev = max(0.0, level * (_annual_pct_to_monthly_mult(_num(ov["revenueGrowthDelta"])) ** (i + 1)))
            rec = _normalize_record({"period": f"{y}-{m:02d}", "year": y, "month": m, "dataOrigin": "forecast", **_split_revenue(rev, last_hist), **_distribute_costs(rev, i, last_hist, eff)}, i, "forecast")
            raw_fc.append(rec)

    elif method == "linear_regression":
        reg = compute_linear_regression(hist_series)
        stats["regressionStats"] = reg
        if len(hist_series) < 3:
            warnings.append("Linear regression reliability is limited with fewer than 3 periods.")
        n_hist = len(hist_series)
        for i in range(horizon_months):
            y, m = ym(i)
            x = n_hist + i + 1
            raw_rev = max(0.0, reg["slope"] * x + reg["intercept"])
            rev = raw_rev * (_annual_pct_to_monthly_mult(_num(ov["revenueGrowthDelta"])) ** (i + 1))
            rec = _normalize_record({"period": f"{y}-{m:02d}", "year": y, "month": m, "dataOrigin": "forecast", **_split_revenue(rev, last_hist), **_distribute_costs(rev, i, last_hist, eff)}, i, "forecast")
            raw_fc.append(rec)

    elif method == "seasonal":
        seas_cfg = fc_cfg.get("seasonal", payload.get("seasonal", {}))
        seas = compute_seasonal_indices(hist_series)
        stats["seasonalStats"] = seas
        if len(hist_series) < 12:
            warnings.append("Seasonal Forecasting works best with at least 12 months of history. Missing months default to index 1.00.")
        indices = seas["monthlyIndices"] if seas_cfg.get("useCalculatedIndices", True) else seas_cfg.get("customMonthlyIndices", [1.0] * 12)
        avg_hist = sum(s["totalRevenue"] for s in hist_series) / len(hist_series) if hist_series else 0.0
        ann_g = _num(seas_cfg.get("baseAnnualGrowth")) + _num(ov["revenueGrowthDelta"])
        trend_mult = _annual_pct_to_monthly_mult(ann_g)
        for i in range(horizon_months):
            y, m = ym(i)
            idx = _num(indices[(m - 1) % 12], 1.0)
            rev = max(0.0, avg_hist * (trend_mult ** (i + 1)) * idx)
            rec = _normalize_record({"period": f"{y}-{m:02d}", "year": y, "month": m, "dataOrigin": "forecast", **_split_revenue(rev, last_hist), **_distribute_costs(rev, i, last_hist, eff)}, i, "forecast")
            raw_fc.append(rec)

    elif method == "run_rate":
        rr_cfg = fc_cfg.get("runRate", payload.get("runRate", {}))
        if not hist_series:
            warnings.append("Run-Rate Forecasting requires at least 1 historical or actual period.")
        monthly_rr = 0.0
        basis_label = "Latest Month"
        if hist_series:
            basis = rr_cfg.get("basis", "latest_month")
            if basis == "latest_month":
                monthly_rr = hist_series[-1]["totalRevenue"]
                basis_label = f"Latest Month ({hist_series[-1]['period']})"
            else:
                last3 = hist_series[-3:]
                monthly_rr = sum(x["totalRevenue"] for x in last3) / len(last3)
                basis_label = f"Trailing {len(last3)}-Month Average"
        adj_mult = _annual_pct_to_monthly_mult(_num(rr_cfg.get("annualizedGrowthAdjustment")) + _num(ov["revenueGrowthDelta"]))
        stats["runRateStats"] = {
            "monthlyRunRate": monthly_rr,
            "quarterlyRunRate": monthly_rr * 3.0,
            "annualizedRunRate": monthly_rr * 12.0,
            "basisLabel": basis_label,
        }
        for i in range(horizon_months):
            y, m = ym(i)
            rev = max(0.0, monthly_rr * (adj_mult ** i))
            rec = _normalize_record({"period": f"{y}-{m:02d}", "year": y, "month": m, "dataOrigin": "forecast", **_split_revenue(rev, last_hist), **_distribute_costs(rev, i, last_hist, eff)}, i, "forecast")
            raw_fc.append(rec)

    enriched = _derive_wc_capex(raw_fc, eff, wc_cfg, last_hist)
    fc_series = compute_statement_series(
        enriched, eff, last_hist["endingCashBalance"] if last_hist else _num(wc_cfg.get("beginningCashBalance"))
    )
    summary = sum_statement_series(fc_series[:12])
    aggregated = aggregate_series(fc_series, period_type, "forecast")

    out: dict[str, Any] = {
        "currency": currency,
        "method": method,
        "periodType": period_type,
        "horizonMonths": horizon_months,
        "year1Summary": summary,
        "aggregatedSeries": aggregated,
        "forecastSeries": fc_series,
        "warnings": warnings,
    }
    out.update(stats)
    return out


def compare_forecast_methods(payload: dict[str, Any], methods: list[str] | None = None) -> dict[str, Any]:
    chosen = methods or list(ALL_FORECAST_METHODS)
    rows = []
    for m in chosen:
        res = run_forecast(payload, method_override=m)
        s = res["year1Summary"]
        rows.append(
            {
                "method": m,
                "year1Revenue": s["totalRevenue"],
                "year1Cogs": s["totalCogs"],
                "year1Opex": s["totalOperatingExpenses"],
                "year1Ebitda": s["ebitda"],
                "year1NetIncome": s["netIncome"],
                "endingCash": s["endingCashBalance"],
                "warningsCount": len(res["warnings"]),
                "warnings": res["warnings"],
            }
        )
    return {"currency": payload.get("currency", "EGP"), "comparison": rows}


# ---------------------------------------------------------------------------
# 3. Budgeting Engine — All 8 Methods (parity with budgetEngine.ts)
# ---------------------------------------------------------------------------

def compute_flexible_line_amount(line: dict[str, Any], activity_level_pct: float) -> float:
    base = _num(line.get("revisedAnnualBudget", line.get("originalAnnualBudget")))
    ctype = line.get("costType", "fixed")
    if ctype == "fixed":
        return base
    if ctype == "variable":
        return base * (activity_level_pct / 100.0)
    fixed_ratio = max(0.0, min(1.0, _num(line.get("fixedComponentRatio"), 0.5)))
    return base * fixed_ratio + base * (1.0 - fixed_ratio) * (activity_level_pct / 100.0)


def analyze_budget(payload: dict[str, Any]) -> dict[str, Any]:
    currency = payload.get("currency", "EGP")
    cfg = payload.get("budgetConfig", payload)
    method = cfg.get("activeMethod", "incremental")
    depts = payload.get("departments", [])
    dept_map = {d["id"]: d["name"] for d in depts}
    actual_data = payload.get("actualData", [])
    has_actuals = len(actual_data) > 0
    assumptions = _merge_assumptions(payload.get("assumptions", {}), {})
    actual_statements = compute_statement_series(actual_data, assumptions) if has_actuals else []
    warnings: list[str] = []

    thresholds = cfg.get("spendingThresholds", {"approachingPercent": 85.0, "overPercent": 100.0})
    approaching_pct = _num(thresholds.get("approachingPercent"), 85.0)
    over_pct = _num(thresholds.get("overPercent"), 100.0)

    zbb_summary = {"totalRequested": 0.0, "totalApproved": 0.0, "totalRejected": 0.0, "totalPending": 0.0}
    for item in cfg.get("zbbItems", []):
        amt = _num(item.get("requestedAmount"))
        zbb_summary["totalRequested"] += amt
        st = item.get("status", "pending")
        if st == "approved":
            zbb_summary["totalApproved"] += amt
        elif st == "rejected":
            zbb_summary["totalRejected"] += amt
        else:
            zbb_summary["totalPending"] += amt

    abb_items = cfg.get("abbItems", [])
    abb_total = sum(_num(x.get("activityVolume")) * _num(x.get("costPerUnit")) for x in abb_items)
    abb_summary = {"totalActivityBudget": abb_total, "itemsCount": len(abb_items)}

    bu_reqs = cfg.get("departmentRequests", [])
    bu_summary = {
        "totalRequested": sum(_num(r.get("requestedAmount")) for r in bu_reqs),
        "totalApproved": sum(_num(r.get("approvedAmount")) for r in bu_reqs),
    }

    flex_pct = _num(cfg.get("flexibleActivityLevelPct"), 100.0)
    line_summaries = []
    for line in cfg.get("lines", []):
        is_rev = bool(line.get("isRevenue") or line.get("budgetCategory") == "Revenue Budget")
        orig = _num(line.get("originalAnnualBudget"))
        rev = _num(line.get("revisedAnnualBudget"), orig)
        eff_bud = orig if method == "static" else (compute_flexible_line_amount(line, flex_pct) if (method == "flexible" and not is_rev) else rev)
        monthly_raw = [_num(x) for x in line.get("monthlyAmounts", [rev / 12.0] * 12)]
        if len(monthly_raw) < 12:
            monthly_raw += [0.0] * (12 - len(monthly_raw))
        scale = eff_bud / rev if rev != 0 else 1.0
        monthly_eff = [m * scale for m in monthly_raw[:12]]
        quarterly_eff = [sum(monthly_eff[0:3]), sum(monthly_eff[3:6]), sum(monthly_eff[6:9]), sum(monthly_eff[9:12])]

        linked = line.get("linkedLineItem")
        actual_spend = None
        if has_actuals and linked:
            actual_spend = sum(_num(r.get(linked)) for r in actual_data)
        elif _opt_num(line.get("actualSpending")) is not None:
            actual_spend = _opt_num(line.get("actualSpending"))

        remaining = (eff_bud - actual_spend) if actual_spend is not None else None
        util_pct = (actual_spend / eff_bud) * 100.0 if (actual_spend is not None and eff_bud != 0) else None
        status = "no_actuals"
        if util_pct is not None:
            if not is_rev:
                status = "over" if util_pct > over_pct else ("approaching" if util_pct >= approaching_pct else "within")
            else:
                status = "within" if util_pct >= 100.0 else "approaching"

        m_sum = sum(monthly_raw[:12])
        if abs(m_sum - rev) > 1.0:
            warnings.append(f"Line '{line.get('name')}' monthly breakdown ({m_sum:.2f}) differs from annual budget ({rev:.2f}).")

        line_summaries.append(
            {
                "lineId": line.get("id", ""),
                "name": line.get("name", ""),
                "budgetCategory": line.get("budgetCategory", ""),
                "departmentId": line.get("departmentId", ""),
                "departmentName": dept_map.get(line.get("departmentId", ""), "Unassigned"),
                "isRevenue": is_rev,
                "costType": line.get("costType", "fixed"),
                "originalBudget": orig,
                "revisedBudget": rev,
                "effectiveBudget": eff_bud,
                "actualSpending": actual_spend,
                "remainingBudget": remaining,
                "utilizationPct": util_pct,
                "status": status,
                "monthlyEffective": monthly_eff,
                "quarterlyEffective": quarterly_eff,
            }
        )

    exp_lines = [l for l in line_summaries if not l["isRevenue"]]
    rev_lines = [l for l in line_summaries if l["isRevenue"]]

    total_rev_bud = sum(l["effectiveBudget"] for l in rev_lines)
    total_exp_orig = sum(l["originalBudget"] for l in exp_lines)
    total_exp_rev = sum(l["revisedBudget"] for l in exp_lines)
    total_eff_exp = sum(l["effectiveBudget"] for l in exp_lines)
    if method == "zero_based" and cfg.get("zbbItems"):
        total_eff_exp = zbb_summary["totalApproved"]
    elif method == "activity_based" and abb_items:
        total_eff_exp = abb_total
    elif method == "bottom_up" and bu_reqs:
        total_eff_exp = bu_summary["totalApproved"]

    monthly_totals = [sum(l["monthlyEffective"][m] for l in exp_lines) for m in range(12)]
    quarterly_totals = [sum(monthly_totals[0:3]), sum(monthly_totals[3:6]), sum(monthly_totals[6:9]), sum(monthly_totals[9:12])]

    dept_targets = cfg.get("departmentTargets", {})
    total_avail = _num(cfg.get("totalAvailableBudget"))
    total_alloc = sum(_num(dept_targets.get(d["id"])) for d in depts)
    unalloc_cap = total_avail - total_alloc
    if total_avail > 0 and unalloc_cap < -0.01:
        warnings.append(f"Departmental allocations exceed total available budget cap by {abs(unalloc_cap):.2f}.")

    dept_summaries = []
    for d in depts:
        t_alloc = _num(dept_targets.get(d["id"]))
        d_lines = [l for l in exp_lines if l["departmentId"] == d["id"]]
        alloc_sum = sum(l["effectiveBudget"] for l in d_lines)
        act_sum = sum(l["actualSpending"] or 0.0 for l in d_lines) if has_actuals else None
        dept_summaries.append(
            {
                "departmentId": d["id"],
                "departmentName": d["name"],
                "targetAllocation": t_alloc,
                "allocatedLineSum": alloc_sum,
                "unallocatedDelta": t_alloc - alloc_sum,
                "sharePct": (t_alloc / total_avail) * 100.0 if total_avail > 0 else 0.0,
                "actualSpending": act_sum,
                "utilizationPct": (act_sum / alloc_sum) * 100.0 if (act_sum is not None and alloc_sum > 0) else None,
            }
        )

    total_actual_exp = (
        sum(s["totalCogs"] + s["totalOperatingExpenses"] for s in actual_statements)
        if has_actuals
        else (sum(l["actualSpending"] for l in exp_lines if l["actualSpending"] is not None) if any(l["actualSpending"] is not None for l in exp_lines) else None)
    )
    overall_util = (total_actual_exp / total_eff_exp) * 100.0 if (total_actual_exp is not None and total_eff_exp > 0) else None
    overall_rem = (total_eff_exp - total_actual_exp) if total_actual_exp is not None else None
    overall_status = "no_actuals"
    if overall_util is not None:
        overall_status = "over" if overall_util > over_pct else ("approaching" if overall_util >= approaching_pct else "within")

    return {
        "currency": currency,
        "method": method,
        "totalRevenueBudget": total_rev_bud,
        "totalExpenseOriginalBudget": total_exp_orig,
        "totalExpenseRevisedBudget": total_exp_rev,
        "totalEffectiveExpenseBudget": total_eff_exp,
        "totalAllocatedToDepartments": total_alloc,
        "remainingUnallocatedCap": unalloc_cap,
        "totalActualExpenses": total_actual_exp,
        "overallUtilizationPct": overall_util,
        "overallRemainingBudget": overall_rem,
        "overallStatus": overall_status,
        "hasActualData": total_actual_exp is not None,
        "monthlyTotals": monthly_totals,
        "quarterlyTotals": quarterly_totals,
        "lineSummaries": line_summaries,
        "departmentSummaries": dept_summaries,
        "zbbSummary": zbb_summary,
        "abbSummary": abb_summary,
        "bottomUpSummary": bu_summary,
        "reconciliationWarnings": warnings,
    }


# ---------------------------------------------------------------------------
# 4. Variance Analysis Engine — 4 Modes (parity with varianceEngine.ts)
# ---------------------------------------------------------------------------

def _classify_variance(variance: float | None, rule: str) -> str:
    if variance is None:
        return "missing_data"
    if abs(variance) < 0.005:
        return "neutral"
    if rule == "higher_favorable":
        return "favorable" if variance > 0 else "unfavorable"
    return "favorable" if variance < 0 else "unfavorable"


def _build_budget_records(payload: dict[str, Any], use_original: bool) -> list[dict[str, Any]]:
    fy = int(payload.get("financialYear", 2026))
    records = [_normalize_record({"period": f"{fy}-{m:02d}", "year": fy, "month": m, "dataOrigin": "budget"}, m - 1, "budget") for m in range(1, 13)]
    for line in payload.get("budgetConfig", {}).get("lines", []):
        orig = _num(line.get("originalAnnualBudget"))
        rev = _num(line.get("revisedAnnualBudget"), orig)
        target = orig if use_original else rev
        scale = target / rev if rev != 0 else 1.0
        monthly = [_num(x) for x in line.get("monthlyAmounts", [rev / 12.0] * 12)]
        monthly += [0.0] * max(0, 12 - len(monthly))
        linked = line.get("linkedLineItem")
        is_rev = bool(line.get("isRevenue") or line.get("budgetCategory") == "Revenue Budget")
        for m in range(12):
            val = monthly[m] * scale
            if linked and linked in records[m] and isinstance(records[m][linked], (int, float)):
                records[m][linked] += val
            elif is_rev:
                records[m]["productRevenue"] += val
            else:
                records[m]["otherOperatingExpenses"] += val
    return records


def run_variance(payload: dict[str, Any], mode_override: str | None = None) -> dict[str, Any]:
    currency = payload.get("currency", "EGP")
    v_cfg = payload.get("varianceConfig", {})
    mode = mode_override or payload.get("mode") or v_cfg.get("comparisonMode", "budget_vs_actual")
    rules = dict(DEFAULT_VARIANCE_RULES)
    rules.update(v_cfg.get("interpretationRules", {}))
    assumptions = _merge_assumptions(payload.get("assumptions", {}), {})

    actual_series = compute_statement_series(payload.get("actualData", []), assumptions)
    rev_bud_series = compute_statement_series(_build_budget_records(payload, False), assumptions)
    orig_bud_series = compute_statement_series(_build_budget_records(payload, True), assumptions)
    fc_series = run_forecast(payload)["forecastSeries"][:12] if mode in ("forecast_vs_actual", "forecast_vs_budget") else []

    mode_map = {
        "budget_vs_actual": ("Actual", "Budget", actual_series, rev_bud_series),
        "forecast_vs_actual": ("Actual", "Forecast", actual_series, fc_series),
        "forecast_vs_budget": ("Forecast", "Budget", fc_series, rev_bud_series),
        "original_vs_revised": ("Revised Budget", "Original Budget", rev_bud_series, orig_bud_series),
    }
    if mode not in mode_map:
        raise ValueError(f"Unknown variance mode '{mode}'. Choose from: {', '.join(mode_map)}")

    p_label, c_label, p_series, c_series = mode_map[mode]
    needs_actuals = mode in ("budget_vs_actual", "forecast_vs_actual")
    if needs_actuals and not actual_series:
        return {
            "currency": currency,
            "mode": mode,
            "primaryLabel": p_label,
            "comparatorLabel": c_label,
            "hasSufficientData": False,
            "missingDataMessage": "No actual financial data supplied. Never fabricate zero actuals.",
            "lines": [],
            "potentialContributors": [],
        }

    comp_n = min(len(p_series), len(c_series))
    p_slice = p_series[:comp_n]
    c_slice = c_series[:comp_n]

    line_defs = [
        ("productRevenue", "Product Revenue", "Revenue"),
        ("serviceRevenue", "Service Revenue", "Revenue"),
        ("subscriptionRevenue", "Subscription Revenue", "Revenue"),
        ("otherRevenue", "Other Revenue", "Revenue"),
        ("totalRevenue", "Total Revenue", "Revenue"),
        ("totalCogs", "Cost of Goods Sold (COGS)", "COGS"),
        ("grossProfit", "Gross Profit", "Profitability"),
        ("salariesWages", "Salaries & Wages", "Operating Expense"),
        ("marketingExpenses", "Marketing Expenses", "Operating Expense"),
        ("rent", "Rent & Facilities", "Operating Expense"),
        ("utilities", "Utilities", "Operating Expense"),
        ("administrativeExpenses", "Administrative Expenses", "Operating Expense"),
        ("researchAndDevelopment", "Research & Development", "Operating Expense"),
        ("technologyExpenses", "Technology Expenses", "Operating Expense"),
        ("depreciationAndAmortization", "Depreciation & Amortization", "Operating Expense"),
        ("otherOperatingExpenses", "Other Operating Expenses", "Operating Expense"),
        ("totalOperatingExpenses", "Total Operating Expenses", "Operating Expense"),
        ("ebitda", "EBITDA", "Profitability"),
        ("netIncome", "Net Income", "Profitability"),
    ]

    lines = []
    for key, label, cat in line_defs:
        p_val = sum(_num(s.get(key)) for s in p_slice)
        c_val = sum(_num(s.get(key)) for s in c_slice)
        var = p_val - c_val
        var_pct = (var / abs(c_val)) * 100.0 if c_val != 0 else None
        rule = rules.get(key, "higher_favorable")
        lines.append(
            {
                "key": key,
                "label": label,
                "category": cat,
                "primaryValue": p_val,
                "comparatorValue": c_val,
                "variance": var,
                "variancePct": var_pct,
                "rule": rule,
                "status": _classify_variance(var, rule),
            }
        )

    agg_keys = {"totalRevenue", "grossProfit", "totalOperatingExpenses", "ebitda", "netIncome"}
    details = [l for l in lines if l["key"] not in agg_keys and abs(l["variance"]) > 0.01]
    top_contributors = sorted(details, key=lambda x: abs(x["variance"]), reverse=True)[:5]

    return {
        "currency": currency,
        "mode": mode,
        "primaryLabel": p_label,
        "comparatorLabel": c_label,
        "comparableMonths": comp_n,
        "hasSufficientData": comp_n > 0,
        "lines": lines,
        "potentialContributors": [
            {
                "label": l["label"],
                "variance": l["variance"],
                "variancePct": l["variancePct"],
                "status": l["status"],
            }
            for l in top_contributors
        ],
    }


# ---------------------------------------------------------------------------
# 5. Scenario Simulation Engine (parity with scenarioEngine.ts)
# ---------------------------------------------------------------------------

def simulate_scenarios(payload: dict[str, Any]) -> dict[str, Any]:
    currency = payload.get("currency", "EGP")
    scenarios = payload.get("scenarios") or [
        {"id": "base", "name": "Base Case", "type": "base", "overrides": {}},
        {"id": "best", "name": "Best Case", "type": "best", "overrides": {"revenueGrowthDelta": 5.0, "cogsPercentDelta": -2.0}},
        {"id": "worst", "name": "Worst Case", "type": "worst", "overrides": {"revenueGrowthDelta": -5.0, "cogsPercentDelta": 3.0, "inflationDelta": 3.0}},
    ]
    exp_cap = analyze_budget(payload)["totalEffectiveExpenseBudget"] if payload.get("budgetConfig") else 0.0

    raw = []
    for sc in scenarios:
        fc = run_forecast(payload, scenario_overrides=sc.get("overrides", {}))
        sums = sum_statement_series(fc["forecastSeries"][:12])
        proj_exp = sums["totalCogs"] + sums["totalOperatingExpenses"]
        raw.append(
            {
                "id": sc.get("id", sc.get("name", "")),
                "name": sc.get("name", ""),
                "type": sc.get("type", "custom"),
                "annualSummary": {
                    "totalRevenue": sums["totalRevenue"],
                    "totalCogs": sums["totalCogs"],
                    "grossProfit": sums["grossProfit"],
                    "grossMarginPct": sums["grossProfitMargin"],
                    "operatingExpenses": sums["totalOperatingExpenses"],
                    "ebitda": sums["ebitda"],
                    "operatingProfitEbit": sums["ebit"],
                    "netIncome": sums["netIncome"],
                    "operatingCashFlow": sums["operatingCashFlow"],
                    "endingCashBalance": sums["endingCashBalance"],
                    "projectedBudgetUtilizationPct": (proj_exp / exp_cap) * 100.0 if exp_cap > 0 else None,
                },
            }
        )

    base = next((r for r in raw if r["type"] == "base"), raw[0])
    b = base["annualSummary"]
    results = []
    for item in raw:
        a = item["annualSummary"]
        rev_diff = a["totalRevenue"] - b["totalRevenue"]
        ebitda_diff = a["ebitda"] - b["ebitda"]
        ni_diff = a["netIncome"] - b["netIncome"]
        item["deltasVsBase"] = {
            "revenueDiff": rev_diff,
            "revenueDiffPct": (rev_diff / abs(b["totalRevenue"])) * 100.0 if b["totalRevenue"] != 0 else None,
            "ebitdaDiff": ebitda_diff,
            "ebitdaDiffPct": (ebitda_diff / abs(b["ebitda"])) * 100.0 if b["ebitda"] != 0 else None,
            "netIncomeDiff": ni_diff,
            "netIncomeDiffPct": (ni_diff / abs(b["netIncome"])) * 100.0 if b["netIncome"] != 0 else None,
            "cashFlowDiff": a["operatingCashFlow"] - b["operatingCashFlow"],
        }
        results.append(item)
    return {"currency": currency, "scenarios": results}


# ---------------------------------------------------------------------------
# 6. Construction Cost Control & EVM Engine (EGP + Multi-Currency)
# ---------------------------------------------------------------------------

def run_evm(payload: dict[str, Any]) -> dict[str, Any]:
    currency = payload.get("currency", "EGP")
    name = payload.get("project_name", "Construction Project")

    orig_contract = _num(payload.get("original_contract"))
    approved_vos = _num(payload.get("approved_vos"))
    pending_vos = _num(payload.get("pending_vos"))
    pending_prob = max(0.0, min(1.0, _num(payload.get("pending_vo_probability"), 0.5)))
    contingency = _num(payload.get("contingency_reserve"))

    explicit_bac = _opt_num(payload.get("bac"))
    bac = explicit_bac if explicit_bac is not None else (orig_contract + approved_vos)
    weighted_pending = pending_vos * pending_prob
    exposure_bac_weighted = bac + weighted_pending
    exposure_bac_worst = bac + pending_vos

    pv = _num(payload.get("pv"))
    ev = _num(payload.get("ev"))
    ac = _num(payload.get("ac"))
    bottom_up_etc = _opt_num(payload.get("bottom_up_etc"))

    cv = ev - ac
    sv = ev - pv
    cv_pct = safe_divide(cv, ev, 0.0) * 100.0 if ev > 0 else None
    sv_pct = safe_divide(sv, pv, 0.0) * 100.0 if pv > 0 else None
    cpi = safe_divide(ev, ac, 0.0) if ac > 0 else None
    spi = safe_divide(ev, pv, 0.0) if pv > 0 else None

    pct_planned = safe_divide(pv, bac, 0.0) * 100.0 if bac > 0 else None
    pct_earned = safe_divide(ev, bac, 0.0) * 100.0 if bac > 0 else None
    pct_spent = safe_divide(ac, bac, 0.0) * 100.0 if bac > 0 else None

    eac_typical = safe_divide(bac, cpi, bac) if (cpi and cpi > 0) else None
    eac_atypical = ac + (bac - ev)
    eac_cpi_spi = (ac + (bac - ev) / (cpi * spi)) if (cpi and spi and (cpi * spi) > 0) else None
    eac_bottom_up = (ac + bottom_up_etc) if bottom_up_etc is not None else None

    primary_eac = eac_bottom_up if eac_bottom_up is not None else (eac_typical if eac_typical is not None else eac_atypical)
    etc_primary = primary_eac - ac
    vac_primary = bac - primary_eac

    tcpi_bac = safe_divide(bac - ev, bac - ac, 0.0) if (bac - ac) != 0 else None
    tcpi_eac = safe_divide(bac - ev, primary_eac - ac, 0.0) if (primary_eac - ac) != 0 else None

    # IPC & Cashflow tracking
    certified_net = _opt_num(payload.get("certified_ipcs_net"))
    paid_to_date = _opt_num(payload.get("paid_to_date"))
    retention_held = _num(payload.get("retention_held"))
    advance_balance = _num(payload.get("advance_balance"))
    unpaid_certified = (certified_net - paid_to_date) if (certified_net is not None and paid_to_date is not None) else None
    remaining_cash_need = (primary_eac - paid_to_date) if paid_to_date is not None else None

    monthly_actuals = [_num(x) for x in payload.get("monthly_actuals", [])]
    elapsed_months = _opt_num(payload.get("elapsed_months"))
    total_months = _opt_num(payload.get("total_months"))
    if monthly_actuals:
        trail = monthly_actuals[-3:]
        monthly_burn = sum(trail) / len(trail)
        burn_basis = f"Trailing {len(trail)}-month average"
    elif elapsed_months and elapsed_months > 0 and ac > 0:
        monthly_burn = ac / elapsed_months
        burn_basis = f"Cumulative AC / {elapsed_months:g} elapsed months"
    else:
        monthly_burn = None
        burn_basis = "Unavailable"

    months_to_exhaust_bac = safe_divide(bac - ac, monthly_burn, 0.0) if (monthly_burn and monthly_burn > 0 and bac > ac) else None
    est_total_months_spi = safe_divide(total_months, spi, 0.0) if (total_months and spi and spi > 0) else None

    # Optional S-curve cumulative check
    planned_series = [_num(x) for x in payload.get("monthly_planned", [])]
    scurve = []
    if planned_series or monthly_actuals:
        n_m = max(len(planned_series), len(monthly_actuals))
        cp, ca = 0.0, 0.0
        for i in range(n_m):
            p_m = planned_series[i] if i < len(planned_series) else None
            a_m = monthly_actuals[i] if i < len(monthly_actuals) else None
            if p_m is not None:
                cp += p_m
            if a_m is not None:
                ca += a_m
            scurve.append(
                {
                    "monthIndex": i + 1,
                    "monthlyPlanned": p_m,
                    "monthlyActual": a_m,
                    "cumPlanned": cp if p_m is not None else None,
                    "cumActual": ca if a_m is not None else None,
                }
            )

    vo_total_pct = safe_divide(approved_vos + pending_vos, orig_contract, 0.0) * 100.0 if orig_contract > 0 else None
    risk_flags: list[dict[str, str]] = []
    if cpi is not None:
        if cpi < 0.90:
            risk_flags.append({"severity": "critical", "code": "CPI_CRITICAL", "message": f"CPI is {cpi:.2f} (< 0.90): severe cost overrun trend."})
        elif cpi < 0.97:
            risk_flags.append({"severity": "warning", "code": "CPI_WATCH", "message": f"CPI is {cpi:.2f} (< 0.97): cost efficiency below baseline."})
    if spi is not None:
        if spi < 0.90:
            risk_flags.append({"severity": "critical", "code": "SPI_CRITICAL", "message": f"SPI is {spi:.2f} (< 0.90): material schedule slippage."})
        elif spi < 0.97:
            risk_flags.append({"severity": "warning", "code": "SPI_WATCH", "message": f"SPI is {spi:.2f} (< 0.97): schedule behind plan."})
    if tcpi_bac is not None and tcpi_bac > 1.10:
        risk_flags.append({"severity": "critical", "code": "TCPI_UNREALISTIC", "message": f"TCPI(BAC) is {tcpi_bac:.2f} (> 1.10): recovery within current BAC is unlikely without scope/cost intervention."})
    if vo_total_pct is not None and vo_total_pct > 10.0:
        risk_flags.append({"severity": "warning", "code": "VO_EXPOSURE_HIGH", "message": f"Combined Approved + Pending VOs equal {vo_total_pct:.1f}% of original contract (> 10%)."})
    if vac_primary < 0:
        risk_flags.append({"severity": "warning", "code": "PROJECTED_OVERRUN", "message": f"Projected VAC is {vac_primary:,.0f} {currency} (EAC exceeds BAC)."})
    if unpaid_certified is not None and unpaid_certified > 0:
        risk_flags.append({"severity": "warning", "code": "UNPAID_IPC_BACKLOG", "message": f"Certified-but-unpaid IPC backlog is {unpaid_certified:,.0f} {currency}."})

    return {
        "projectName": name,
        "currency": currency,
        "contractBaseline": {
            "originalContract": orig_contract,
            "approvedVOs": approved_vos,
            "pendingVOsGross": pending_vos,
            "pendingVOProbability": pending_prob,
            "pendingVOsWeighted": weighted_pending,
            "revisedBAC": bac,
            "exposureBACWeighted": exposure_bac_weighted,
            "exposureBACWorstCase": exposure_bac_worst,
            "contingencyReserve": contingency,
            "combinedVOPctOfOriginal": vo_total_pct,
        },
        "earnedValue": {
            "PV": pv,
            "EV": ev,
            "AC": ac,
            "CV": cv,
            "CVPct": cv_pct,
            "SV": sv,
            "SVPct": sv_pct,
            "CPI": cpi,
            "SPI": spi,
            "plannedPct": pct_planned,
            "earnedPct": pct_earned,
            "spentPct": pct_spent,
        },
        "forecastsAtCompletion": {
            "EAC_typical_cpi": eac_typical,
            "EAC_atypical_budgetRate": eac_atypical,
            "EAC_composite_cpi_spi": eac_cpi_spi,
            "EAC_bottomUp": eac_bottom_up,
            "primaryEAC": primary_eac,
            "ETC_primary": etc_primary,
            "VAC_primary": vac_primary,
            "TCPI_to_BAC": tcpi_bac,
            "TCPI_to_EAC": tcpi_eac,
            "estimatedTotalMonthsAtSPI": est_total_months_spi,
        },
        "ipcAndCashflow": {
            "certifiedIPCsNet": certified_net,
            "paidToDate": paid_to_date,
            "unpaidCertifiedExposure": unpaid_certified,
            "retentionHeld": retention_held,
            "advancePaymentBalance": advance_balance,
            "remainingCashNeedToEAC": remaining_cash_need,
            "monthlyBurnRate": monthly_burn,
            "burnRateBasis": burn_basis,
            "monthsToExhaustRemainingBAC": months_to_exhaust_bac,
        },
        "sCurve": scurve,
        "riskFlags": risk_flags,
    }


# ---------------------------------------------------------------------------
# 7. Data Validation Engine (parity with dataImportEngine.ts)
# ---------------------------------------------------------------------------

EXCEL_ERR_RE = re.compile(r"^#(REF|DIV/0|VALUE|NAME\?|N/A|NUM|NULL)!?$|^=")
CURRENCY_TOKEN_RE = re.compile(r"\b(EGP|USD|EUR|GBP|AED|SAR|CAD|AUD|JPY)\b|[$€£¥]")


def validate_tabular_file(
    file_path: str,
    sheet_name: str | None = None,
    period_col: str = "period",
    non_negative_cols: list[str] | None = None,
) -> dict[str, Any]:
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"File not found: {file_path}")

    headers: list[str] = []
    rows: list[dict[str, Any]] = []
    suffix = path.suffix.lower()

    if suffix == ".csv":
        with path.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            headers = list(reader.fieldnames or [])
            rows = list(reader)
    elif suffix == ".json":
        data = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            data = data.get("historicalData") or data.get("rows") or data.get("data") or []
        if isinstance(data, list) and data:
            headers = list(data[0].keys())
            rows = data
    elif suffix in (".xlsx", ".xlsm"):
        try:
            import openpyxl  # type: ignore
        except ImportError as exc:
            raise RuntimeError("openpyxl is required to validate .xlsx files.") from exc
        wb = openpyxl.load_workbook(path, data_only=False, read_only=True)
        ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
        it = ws.iter_rows(values_only=True)
        first = next(it, None)
        if first:
            headers = [str(h).strip() if h is not None else f"col_{i}" for i, h in enumerate(first)]
            for r in it:
                if any(c is not None and str(c).strip() != "" for c in r):
                    rows.append({headers[i]: (r[i] if i < len(r) else None) for i in range(len(headers))})
        wb.close()
    else:
        raise ValueError(f"Unsupported file type '{suffix}'. Use .csv, .xlsx, or .json.")

    issues: list[dict[str, Any]] = []
    seen_periods: dict[str, int] = {}
    parsed_ym: list[tuple[int, int]] = []
    currencies_seen: set[str] = set()
    non_neg_set = set(non_negative_cols or [])
    valid_rows = 0

    for idx, row in enumerate(rows, start=2):
        row_has_error = False
        if period_col in row:
            p_raw = str(row.get(period_col) or "").strip()
            if not p_raw:
                issues.append({"row": idx, "field": period_col, "severity": "error", "message": "Missing period value."})
                row_has_error = True
            else:
                if p_raw in seen_periods:
                    issues.append({"row": idx, "field": period_col, "severity": "error", "message": f"Duplicate record for period '{p_raw}' (first seen row {seen_periods[p_raw]})."})
                    row_has_error = True
                else:
                    seen_periods[p_raw] = idx
                m = re.match(r"^(\d{4})[-/](\d{1,2})", p_raw)
                if m:
                    parsed_ym.append((int(m.group(1)), int(m.group(2))))

        for col, val in row.items():
            if col == period_col or val is None:
                continue
            s = str(val).strip()
            if s == "":
                continue
            for cm in CURRENCY_TOKEN_RE.findall(s):
                if cm:
                    currencies_seen.add(cm)
            if EXCEL_ERR_RE.match(s):
                issues.append({"row": idx, "field": col, "severity": "error", "message": f"Unresolved formula or Excel error '{s}'."})
                row_has_error = True
                continue
            cleaned = re.sub(r"[,$€£¥\s]", "", s)
            cleaned = re.sub(r"^(EGP|USD|EUR|GBP|AED|SAR|CAD|AUD|JPY)", "", cleaned, flags=re.I)
            if col in non_neg_set or col in NUMERIC_RECORD_FIELDS:
                try:
                    num = float(cleaned)
                    if not math.isfinite(num):
                        raise ValueError("non-finite")
                    if num < 0 and (col in non_neg_set or col in ("productRevenue", "serviceRevenue", "subscriptionRevenue", "otherRevenue", "directLabor", "rawMaterials", "salariesWages")):
                        issues.append({"row": idx, "field": col, "severity": "warning", "message": f"Negative value ({num}) in non-negative field '{col}'."})
                except ValueError:
                    issues.append({"row": idx, "field": col, "severity": "error", "message": f"Invalid number '{s}' in column '{col}'."})
                    row_has_error = True

        if not row_has_error:
            valid_rows += 1

    # Detect monthly period gaps
    if len(parsed_ym) >= 2:
        ordered = sorted(set(y * 12 + (m - 1) for y, m in parsed_ym))
        for a, b in zip(ordered, ordered[1:]):
            if b - a > 1:
                missing_start = a + 1
                issues.append(
                    {
                        "row": 0,
                        "field": period_col,
                        "severity": "warning",
                        "message": f"Period gap detected: {b - a - 1} missing month(s) starting at {missing_start // 12}-{(missing_start % 12) + 1:02d}.",
                    }
                )

    if len(currencies_seen) > 1:
        issues.append(
            {
                "row": 0,
                "field": "currency",
                "severity": "warning",
                "message": f"Multiple currencies detected in file: {', '.join(sorted(currencies_seen))}.",
            }
        )

    errors = [i for i in issues if i["severity"] == "error"]
    warnings = [i for i in issues if i["severity"] == "warning"]
    return {
        "file": str(path),
        "totalRows": len(rows),
        "validRows": valid_rows,
        "errorCount": len(errors),
        "warningCount": len(warnings),
        "headers": headers,
        "issues": issues,
    }


# ---------------------------------------------------------------------------
# Markdown Formatting Helpers
# ---------------------------------------------------------------------------

def _fmt(val: float | None, decimals: int = 0) -> str:
    if val is None:
        return "N/A"
    return f"{val:,.{decimals}f}"


def _to_markdown(cmd: str, data: dict[str, Any]) -> str:
    cur = data.get("currency", "EGP")
    if cmd == "evm":
        b = data["contractBaseline"]
        e = data["earnedValue"]
        f = data["forecastsAtCompletion"]
        c = data["ipcAndCashflow"]
        lines = [
            f"### Construction EVM & Cost Control — {data['projectName']} (`{cur}`)",
            "",
            "| Metric | Value | Notes |",
            "| :--- | ---: | :--- |",
            f"| Original Contract | `{_fmt(b['originalContract'])}` | Approved VOs: `{_fmt(b['approvedVOs'])}` |",
            f"| Revised BAC | `{_fmt(b['revisedBAC'])}` | Pending VOs (Weighted / Gross): `{_fmt(b['pendingVOsWeighted'])}` / `{_fmt(b['pendingVOsGross'])}` |",
            f"| PV / EV / AC | `{_fmt(e['PV'])}` / `{_fmt(e['EV'])}` / `{_fmt(e['AC'])}` | Earned `{_fmt(e['earnedPct'], 1)}%` vs Planned `{_fmt(e['plannedPct'], 1)}%` |",
            f"| CPI / SPI | `{_fmt(e['CPI'], 2)}` / `{_fmt(e['SPI'], 2)}` | CV: `{_fmt(e['CV'])}` · SV: `{_fmt(e['SV'])}` |",
            f"| EAC (Typical `BAC/CPI`) | `{_fmt(f['EAC_typical_cpi'])}` | Atypical: `{_fmt(f['EAC_atypical_budgetRate'])}` · Composite: `{_fmt(f['EAC_composite_cpi_spi'])}` |",
            f"| ETC / VAC (Primary) | `{_fmt(f['ETC_primary'])}` / `{_fmt(f['VAC_primary'])}` | TCPI(BAC): `{_fmt(f['TCPI_to_BAC'], 2)}` · TCPI(EAC): `{_fmt(f['TCPI_to_EAC'], 2)}` |",
            f"| Unpaid Certified IPCs | `{_fmt(c['unpaidCertifiedExposure'])}` | Monthly burn: `{_fmt(c['monthlyBurnRate'])}` ({c['burnRateBasis']}) |",
        ]
        if data["riskFlags"]:
            lines.append("\n**Risk Flags**")
            for rf in data["riskFlags"]:
                lines.append(f"- `[{rf['severity'].upper()}]` {rf['message']}")
        return "\n".join(lines)

    if cmd == "forecast" and "comparison" in data:
        lines = [
            f"### Forecast Method Comparison (`{cur}` — Year 1)",
            "",
            "| Method | Revenue | COGS | OpEx | EBITDA | Net Income | Ending Cash |",
            "| :--- | ---: | ---: | ---: | ---: | ---: | ---: |",
        ]
        for r in data["comparison"]:
            lines.append(
                f"| `{r['method']}` | `{_fmt(r['year1Revenue'])}` | `{_fmt(r['year1Cogs'])}` | `{_fmt(r['year1Opex'])}` | `{_fmt(r['year1Ebitda'])}` | `{_fmt(r['year1NetIncome'])}` | `{_fmt(r['endingCash'])}` |"
            )
        return "\n".join(lines)

    return "```json\n" + json.dumps(data, indent=2, ensure_ascii=False) + "\n```"


# ---------------------------------------------------------------------------
# CLI Entrypoint
# ---------------------------------------------------------------------------

def _load_json_input(path_arg: str | None) -> dict[str, Any]:
    if path_arg:
        return json.loads(Path(path_arg).read_text(encoding="utf-8-sig"))
    raw = sys.stdin.read()
    if not raw.strip():
        raise ValueError("No JSON input provided via --input or stdin.")
    return json.loads(raw)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="CostCraft by ESH — Forecasting, Budgeting, Variance, Scenario, Validation & Construction EVM Engine.")
    sub = parser.add_subparsers(dest="command", required=True)

    for name in ("forecast", "budget", "variance", "scenarios", "evm"):
        p = sub.add_parser(name)
        p.add_argument("--input", "-i", help="Path to JSON input file (reads stdin if omitted).")
        p.add_argument("--format", choices=("json", "markdown", "both"), default="json")
        if name == "forecast":
            p.add_argument("--method", choices=ALL_FORECAST_METHODS, help="Override forecasting method.")
            p.add_argument("--compare-all", action="store_true", help="Compare all 10 forecasting methods.")
        if name == "variance":
            p.add_argument("--mode", choices=("budget_vs_actual", "forecast_vs_actual", "forecast_vs_budget", "original_vs_revised"))

    pv = sub.add_parser("validate")
    pv.add_argument("--input", "-i", required=True, help="Path to .csv, .xlsx, or .json file.")
    pv.add_argument("--sheet", help="Worksheet name for .xlsx files.")
    pv.add_argument("--period-col", default="period")
    pv.add_argument("--non-negative-cols", default="", help="Comma-separated column names that must be non-negative.")
    pv.add_argument("--format", choices=("json", "markdown", "both"), default="json")

    args = parser.parse_args(argv)

    if args.command == "validate":
        nn = [c.strip() for c in args.non_negative_cols.split(",") if c.strip()]
        res = validate_tabular_file(args.input, args.sheet, args.period_col, nn)
    else:
        payload = _load_json_input(args.input)
        if args.command == "forecast":
            res = compare_forecast_methods(payload) if args.compare_all else run_forecast(payload, method_override=args.method)
        elif args.command == "budget":
            res = analyze_budget(payload)
        elif args.command == "variance":
            res = run_variance(payload, mode_override=args.mode)
        elif args.command == "scenarios":
            res = simulate_scenarios(payload)
        elif args.command == "evm":
            res = run_evm(payload)
        else:
            raise ValueError(f"Unsupported command: {args.command}")

    if args.format in ("json", "both"):
        print(json.dumps(res, indent=2, ensure_ascii=False))
    if args.format in ("markdown", "both"):
        print(_to_markdown(args.command, res))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
