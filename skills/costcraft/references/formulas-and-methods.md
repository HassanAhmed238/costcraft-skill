# CostCraft by ESH — Formulas, Methods & JSON Schemas Reference

## Supported Currencies
`EGP` (default), `USD`, `EUR`, `GBP`, `AED`, `SAR`, `CAD`, `AUD`, `JPY`.

---

## 1. Statement Math
- `Total Revenue` = `productRevenue + serviceRevenue + subscriptionRevenue + otherRevenue`
- `Total COGS` = `directLabor + rawMaterials + productionCosts + otherDirectCosts`
- `Gross Profit` = `Total Revenue - Total COGS`; `Gross Margin %` = `safeDivide(Gross Profit, Total Revenue) * 100`
- `Total OpEx` = `salariesWages + marketingExpenses + rent + utilities + administrativeExpenses + researchAndDevelopment + technologyExpenses + otherOperatingExpenses + depreciationAndAmortization`
- `EBIT` = `Gross Profit - Total OpEx`
- `EBITDA` = `EBIT + D&A`
- `PBT` = `EBIT - interestExpense`
- `Tax` = `PBT * (taxRate / 100)` if `PBT > 0` else `0` (unless explicit `taxExpense` provided)
- `Net Income` = `PBT - Tax`
- `Non-Cash Working Capital` = `AR + Inventory - AP`
- `Operating Cash Flow (OCF)` = `Net Income + D&A - Δ(Non-Cash WC)`
- `Investing Cash Flow (ICF)` = `-CAPEX` (unless explicit override)
- `Ending Cash` = `Beginning Cash + OCF + ICF + Financing Cash Flow`
- `Total Working Capital` = `Ending Cash + AR + Inventory - AP`
- Working capital forecast balances: `AR = Rev * 12 * DSO / 365`, `AP = COGS * 12 * DPO / 365`, `Inv = COGS * 12 * DIO / 365`.

---

## 2. The 10 Forecasting Models (`forecast`)
| Method ID | How It Projects | Best Used For | Key Diagnostics |
| :--- | :--- | :--- | :--- |
| `top_down` | Annual target × `(1 + growth)` distributed by equal, quarterly, or seasonal weights | Executive revenue/cash targets allocated down to projects/departments | Allocation share check |
| `bottom_up` | Sum of granular `volume × unitValue × (1 + monthlyGrowth)^t` rows | Detailed BOQ/package/unit sales builds | Driver row completeness |
| `historical_trend` | Compounds baseline by `mom`, `yoy`, `avg_monthly`, or explicit override rate | Mature recurring series | Minimum `2` periods (`13` for YoY) |
| `driver_based` | Two-pass: operational drivers (`volume_x_price`, `headcount_x_salary`, `contractual_escalation`) then `% of revenue` drivers | Operational planning tied to crew/units/price | Explicit driver sensitivity |
| `percent_of_revenue` | Projects revenue growth, scales COGS & OpEx lines as fixed `%` of revenue | Quick proportional P&L modeling | Margin stability check |
| `moving_average` | Rolling mean of trailing `k` (`3`, `6`, `12`, or custom) periods | Noisy monthly spend/burn-rate smoothing | Warns if history `< k` |
| `exponential_smoothing` | Single exponential smoothing `L_t = α·Y_t + (1 - α)·L_{t-1}` (`0.05 <= α <= 0.95`) | Short-term adaptive level projection | Reports `α`, `MSE`, `MAPE` |
| `linear_regression` | Ordinary Least Squares `y = slope·x + intercept` over period index `1..n` | Identifying linear trend slope | Reports `slope`, `intercept`, `R²`, causation caveat |
| `seasonal` | Normalized 12-month seasonal indices (`sum = 12.0`) × deseasonalized growth trend | Recurring seasonal construction/sales cycles | Recommends `>= 12` months history |
| `run_rate` | Latest month or trailing 3-month / quarter average annualized with optional growth adjustment | Rapid burn-rate / cash outflow run-rate | Reports monthly, quarterly, annualized run-rate |

---

## 3. The 8 Budgeting Methods (`budget`)
- `incremental`: Prior baseline adjusted by `%` and/or fixed delta.
- `zero_based` (`ZBB`): Authoritative budget = sum of `approved` ZBB request items (tracks `requested`, `approved`, `rejected`, `pending`).
- `activity_based` (`ABB`): Authoritative budget = `Σ (activityVolume × costPerUnit)`.
- `flexible`: Scales lines by `flexibleActivityLevelPct`:
  - `fixed`: `revisedBudget`
  - `variable`: `revisedBudget × (activityPct / 100)`
  - `semi_variable`: `revisedBudget × fixedRatio + revisedBudget × (1 - fixedRatio) × (activityPct / 100)`
- `static`: Locks effective budget to `originalAnnualBudget`.
- `rolling`: Extends budget horizon dynamically across rolling months.
- `top_down`: Reconciles departmental allocations against `totalAvailableBudget` cap (warns on overrun).
- `bottom_up`: Consolidates submitted vs approved departmental requests.

**Spending status thresholds (expenses):** `within` (`< approachingPercent`, default `85%`), `approaching` (`85%..100%`), `over` (`> overPercent`, default `100%`), `no_actuals` (when actuals absent).

---

## 4. The 4 Variance Modes (`variance`)
- `budget_vs_actual` (`Actual - Revised Budget`)
- `forecast_vs_actual` (`Actual - Forecast`)
- `forecast_vs_budget` (`Forecast - Revised Budget`)
- `original_vs_revised` (`Revised Budget - Original Budget`)

**Classification rules:**
- `higher_favorable`: Revenue, Gross Profit, EBITDA, Net Income, Earned Value (`variance > 0` → `favorable`).
- `lower_favorable`: COGS, all OpEx/cost lines (`variance < 0` → `favorable`).
- `|variance| < 0.005` → `neutral`. Missing actuals → `hasSufficientData: false`.

---

## 5. Construction Cost Control & EVM (`evm`)
- `Revised BAC` = `original_contract + approved_vos`
- `Exposure BAC (incl. Pending VOs)` = `Revised BAC + pending_vos_weighted` (and worst-case `+ pending_vos_gross`)
- `CV` = `EV - AC` (`CV < 0` = over budget); `CV%` = `CV / EV × 100`
- `SV` = `EV - PV` (`SV < 0` = behind schedule); `SV%` = `SV / PV × 100`
- `CPI` = `EV / AC` (`< 1.0` = cost overrun); `SPI` = `EV / PV` (`< 1.0` = schedule delay)
- **4 PMI / FIDIC EAC formulas:**
  1. `EAC (Typical / CPI)` = `BAC / CPI`
  2. `EAC (Atypical / Budgeted Rate)` = `AC + (BAC - EV)`
  3. `EAC (CPI × SPI Composite)` = `AC + (BAC - EV) / (CPI × SPI)`
  4. `EAC (Bottom-Up)` = `AC + bottom_up_etc` (when provided)
- `ETC` = `EAC - AC`; `VAC` = `BAC - EAC` (`VAC < 0` = projected overrun)
- `TCPI (to BAC)` = `(BAC - EV) / (BAC - AC)`
- `TCPI (to EAC)` = `(BAC - EV) / (EAC - AC)`
- **IPC Cash Control:**
  - `Unpaid Certified Exposure` = `certified_ipcs_net - paid_to_date`
  - `Remaining Contract Cash Need` = `EAC - paid_to_date`
  - `Monthly Burn Rate` = average of trailing `3` monthly IPCs/actuals (or `AC / elapsed_months`)
  - `Months to Exhaust Remaining BAC` = `(BAC - AC) / Monthly Burn Rate`

**Automatic Risk Thresholds:**
- `CPI < 0.90` → Critical cost overrun; `0.90 <= CPI < 0.97` → Cost watch
- `SPI < 0.90` → Critical schedule slippage; `0.90 <= SPI < 0.97` → Schedule watch
- `TCPI_bac > 1.10` → Recovery to BAC unrealistic without scope/budget revision
- `(approved_vos + pending_vos) / original_contract > 0.10` → High variation exposure (`> 10%`)
- `Unpaid Certified Exposure > 0` → Liquidity / contractor cashflow bottleneck warning

---

## 6. Minimal JSON Payload Examples

### `evm` payload
```json
{
  "project_name": "Mixed-Use Tower — Package A",
  "currency": "EGP",
  "original_contract": 500000000,
  "approved_vos": 35000000,
  "pending_vos": 28000000,
  "pending_vo_probability": 0.6,
  "pv": 320000000,
  "ev": 285000000,
  "ac": 310000000,
  "elapsed_months": 14,
  "total_months": 24,
  "certified_ipcs_net": 295000000,
  "paid_to_date": 260000000,
  "retention_held": 15000000,
  "advance_balance": 20000000,
  "monthly_actuals": [18000000, 21000000, 24000000]
}
```

### `forecast` payload
```json
{
  "currency": "EGP",
  "method": "linear_regression",
  "horizon_months": 12,
  "period_type": "monthly",
  "assumptions": { "taxRate": 22.5, "dsoDays": 45, "dpoDays": 45, "dioDays": 30, "cogsPercent": 65, "opexGrowthRate": 8, "inflationRate": 12, "salaryGrowthRate": 10, "marketingGrowthRate": 5, "depreciationRate": 10 },
  "historicalData": [
    { "period": "2026-01", "productRevenue": 12000000, "rawMaterials": 5000000, "directLabor": 2500000, "salariesWages": 1200000 },
    { "period": "2026-02", "productRevenue": 13200000, "rawMaterials": 5400000, "directLabor": 2700000, "salariesWages": 1200000 }
  ]
}
```
