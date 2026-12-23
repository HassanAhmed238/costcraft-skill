#!/usr/bin/env python3
"""Unit tests for CostCraft by ESH (FP&A forecasting, budgeting, variance, scenarios, CSV validation, Construction EVM)."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

import costcraft_engine as eng


def make_record(**overrides):
    base = {
        "period": "2026-01",
        "year": 2026,
        "month": 1,
        "quarter": 1,
        "dataOrigin": "historical",
        "productRevenue": 100000,
        "serviceRevenue": 20000,
        "subscriptionRevenue": 30000,
        "otherRevenue": 0,
        "directLabor": 20000,
        "rawMaterials": 25000,
        "productionCosts": 5000,
        "otherDirectCosts": 0,
        "salariesWages": 30000,
        "marketingExpenses": 10000,
        "rent": 5000,
        "utilities": 1000,
        "administrativeExpenses": 4000,
        "researchAndDevelopment": 5000,
        "technologyExpenses": 2000,
        "depreciationAndAmortization": 3000,
        "otherOperatingExpenses": 0,
        "interestExpense": 1000,
        "investingCashFlow": -5000,
        "financingCashFlow": -1000,
        "beginningCashBalance": 100000,
        "capex": 5000,
        "accountsReceivable": 50000,
        "accountsPayable": 20000,
        "inventory": 30000,
    }
    base.update(overrides)
    return base


class TestFpaAndCostControlEngine(unittest.TestCase):
    def test_statement_math_parity(self):
        res = eng.compute_period_statement(
            make_record(), {"taxRate": 20, "dsoDays": 30, "dpoDays": 30, "dioDays": 30}
        )
        self.assertEqual(res["totalRevenue"], 150000)
        self.assertEqual(res["totalCogs"], 50000)
        self.assertEqual(res["grossProfit"], 100000)
        self.assertAlmostEqual(res["grossProfitMargin"], 66.6667, places=3)
        self.assertEqual(res["operatingExpensesExclDA"], 57000)
        self.assertEqual(res["totalOperatingExpenses"], 60000)
        self.assertEqual(res["ebit"], 40000)
        self.assertEqual(res["ebitda"], 43000)
        self.assertEqual(res["profitBeforeTax"], 39000)
        self.assertEqual(res["computedTax"], 7800)
        self.assertEqual(res["netIncome"], 31200)
        self.assertEqual(res["operatingCashFlowComputed"], 34200)
        self.assertEqual(res["netChangeInCash"], 28200)
        self.assertEqual(res["endingCashBalance"], 128200)
        self.assertEqual(res["workingCapital"], 188200)

    def test_zero_denominators_and_loss_tax(self):
        res = eng.compute_period_statement(
            make_record(productRevenue=0, serviceRevenue=0, subscriptionRevenue=0, otherRevenue=0),
            {"taxRate": 25, "dsoDays": 30, "dpoDays": 30, "dioDays": 30},
        )
        self.assertEqual(res["totalRevenue"], 0)
        self.assertEqual(res["grossProfitMargin"], 0)
        self.assertEqual(res["computedTax"], 0)
        self.assertEqual(res["netIncome"], -111000)
        self.assertIsNone(eng.calculate_growth_rate(100, 0))
        self.assertEqual(eng.safe_divide(10, 0, -1), -1)

    def test_ols_linear_regression(self):
        series = eng.compute_statement_series(
            [make_record(period=f"2025-0{m}", month=m, productRevenue=100 + 10 * m, serviceRevenue=0, subscriptionRevenue=0) for m in range(1, 6)],
            {"taxRate": 20, "dsoDays": 30, "dpoDays": 30, "dioDays": 30},
        )
        reg = eng.compute_linear_regression(series)
        self.assertAlmostEqual(reg["slope"], 10.0, places=6)
        self.assertAlmostEqual(reg["intercept"], 100.0, places=6)
        self.assertAlmostEqual(reg["rSquared"], 1.0, places=6)
        self.assertIn("causation", reg["caveat"].lower())

    def test_all_10_forecast_methods_in_egp(self):
        payload = {
            "currency": "EGP",
            "financialYear": 2026,
            "assumptions": {"taxRate": 22.5, "cogsPercent": 60, "dsoDays": 45, "dpoDays": 45, "dioDays": 30},
            "historicalData": [
                make_record(period=f"2025-{m:02d}", year=2025, month=m, productRevenue=1000000 + m * 50000)
                for m in range(1, 13)
            ],
            "forecastConfig": {
                "periodType": "rolling",
                "rollingHorizonMonths": 24,
                "topDown": {"totalRevenueTarget": 2950000, "expectedAnnualGrowth": 14, "distributionMode": "equal"},
                "bottomUp": {"rows": [{"category": "revenue", "targetLine": "productRevenue", "volume": 100, "unitValue": 5000, "monthlyGrowthPct": 1.0}]},
                "driverBased": {"drivers": [{"driverType": "volume_x_price", "targetLine": "productRevenue", "baseDriverValue": 100, "rateOrMultiplier": 6000, "annualGrowthPct": 10}]},
                "movingAverage": {"window": 3},
                "exponentialSmoothing": {"alpha": 0.4},
                "seasonal": {"baseAnnualGrowth": 8, "useCalculatedIndices": True},
                "runRate": {"basis": "latest_quarter", "annualizedGrowthAdjustment": 5},
                "workingCapitalAndCapex": {"beginningCashBalance": 5000000},
            },
        }
        cmp = eng.compare_forecast_methods(payload)
        self.assertEqual(cmp["currency"], "EGP")
        self.assertEqual(len(cmp["comparison"]), 10)
        for row in cmp["comparison"]:
            self.assertGreater(row["year1Revenue"], 0)
        td = eng.run_forecast(payload, method_override="top_down")
        self.assertEqual(len(td["forecastSeries"]), 24)
        self.assertAlmostEqual(td["year1Summary"]["totalRevenue"], 2950000 * 1.14, places=1)

    def test_budget_variance_and_scenarios(self):
        payload = {
            "currency": "EGP",
            "financialYear": 2026,
            "departments": [{"id": "d1", "name": "Site Ops"}],
            "historicalData": [make_record(period="2025-12", year=2025, month=12)],
            "actualData": [make_record(period="2026-01", year=2026, month=1, salariesWages=45000)],
            "budgetConfig": {
                "activeMethod": "flexible",
                "totalAvailableBudget": 500000,
                "flexibleActivityLevelPct": 120,
                "departmentTargets": {"d1": 400000},
                "lines": [
                    {
                        "id": "l1",
                        "name": "Direct Materials",
                        "budgetCategory": "Production Budget",
                        "departmentId": "d1",
                        "costType": "variable",
                        "fixedComponentRatio": 0.0,
                        "originalAnnualBudget": 100000,
                        "revisedAnnualBudget": 120000,
                        "monthlyAmounts": [10000] * 12,
                        "linkedLineItem": "rawMaterials",
                    }
                ],
                "zbbItems": [
                    {"name": "Item A", "requestedAmount": 42000, "status": "approved"},
                    {"name": "Item B", "requestedAmount": 65000, "status": "approved"},
                    {"name": "Item C", "requestedAmount": 24000, "status": "rejected"},
                ],
                "abbItems": [
                    {"activityName": "Pour", "activityVolume": 72, "costPerUnit": 1450},
                    {"activityName": "Fitout", "activityVolume": 7400, "costPerUnit": 98},
                    {"activityName": "Test", "activityVolume": 35, "costPerUnit": 1800},
                ],
            },
        }
        b = eng.analyze_budget(payload)
        self.assertAlmostEqual(b["lineSummaries"][0]["effectiveBudget"], 144000.0, places=2)
        self.assertEqual(b["zbbSummary"]["totalApproved"], 107000.0)
        self.assertEqual(b["abbSummary"]["totalActivityBudget"], 892600.0)

        v = eng.run_variance(payload, mode_override="budget_vs_actual")
        self.assertTrue(v["hasSufficientData"])
        self.assertGreater(len(v["potentialContributors"]), 0)

        # Missing actuals must never fabricate zeros
        no_act = dict(payload, actualData=[])
        v_empty = eng.run_variance(no_act, mode_override="budget_vs_actual")
        self.assertFalse(v_empty["hasSufficientData"])

        # Scenarios
        sc = eng.simulate_scenarios(payload)["scenarios"]
        base = next(x for x in sc if x["type"] == "base")
        best = next(x for x in sc if x["type"] == "best")
        worst = next(x for x in sc if x["type"] == "worst")
        self.assertGreater(best["annualSummary"]["totalRevenue"], base["annualSummary"]["totalRevenue"])
        self.assertLess(worst["annualSummary"]["totalRevenue"], base["annualSummary"]["totalRevenue"])
        self.assertEqual(base["deltasVsBase"]["revenueDiff"], 0)

    def test_construction_evm_and_vo_ipc(self):
        evm = eng.run_evm(
            {
                "project_name": "Mixed-Use Tower — Package A",
                "currency": "EGP",
                "original_contract": 500_000_000,
                "approved_vos": 35_000_000,
                "pending_vos": 28_000_000,
                "pending_vo_probability": 0.6,
                "pv": 320_000_000,
                "ev": 280_000_000,
                "ac": 320_000_000,
                "elapsed_months": 14,
                "total_months": 24,
                "certified_ipcs_net": 300_000_000,
                "paid_to_date": 265_000_000,
                "monthly_planned": [20_000_000, 22_000_000, 25_000_000],
                "monthly_actuals": [18_000_000, 21_000_000, 24_000_000],
            }
        )
        self.assertEqual(evm["contractBaseline"]["revisedBAC"], 535_000_000)
        self.assertAlmostEqual(evm["earnedValue"]["CPI"], 0.875, places=4)
        self.assertAlmostEqual(evm["earnedValue"]["SPI"], 0.875, places=4)
        self.assertAlmostEqual(evm["forecastsAtCompletion"]["EAC_typical_cpi"], 535_000_000 / 0.875, places=1)
        self.assertEqual(evm["ipcAndCashflow"]["unpaidCertifiedExposure"], 35_000_000)
        self.assertEqual(evm["ipcAndCashflow"]["monthlyBurnRate"], 21_000_000)
        codes = {f["code"] for f in evm["riskFlags"]}
        self.assertIn("CPI_CRITICAL", codes)
        self.assertIn("SPI_CRITICAL", codes)
        self.assertIn("VO_EXPOSURE_HIGH", codes)
        self.assertIn("UNPAID_IPC_BACKLOG", codes)

    def test_csv_validation_errors(self):
        csv_text = "\n".join(
            [
                "period,productRevenue,salariesWages",
                "2026-01,100000,40000",
                "2026-01,105000,40000",
                "2026-02,-500,abc",
                "2026-04,=SUM(A1:A2),35000",
            ]
        )
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "sample.csv"
            p.write_text(csv_text, encoding="utf-8")
            rep = eng.validate_tabular_file(str(p))
            self.assertEqual(rep["validRows"], 1)
            msgs = " ".join(i["message"] for i in rep["issues"])
            self.assertIn("Duplicate record", msgs)
            self.assertIn("Invalid number", msgs)
            self.assertIn("Negative value", msgs)
            self.assertIn("Unresolved formula", msgs)
            self.assertIn("Period gap", msgs)


if __name__ == "__main__":
    unittest.main()
