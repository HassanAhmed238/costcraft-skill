# CostCraft by ESH — Forecasting, Budgeting & Construction Cost Control Rule

Activate the `costcraft` skill (`skills/costcraft/SKILL.md`) and run its deterministic Python calculation engine (`skills/costcraft/scripts/costcraft_engine.py`) whenever a task involves **cost control, budgeting, financial or cashflow forecasting, variance analysis, scenario modeling, EVM (`CPI`/`SPI`/`EAC`/`ETC`/`VAC`/`TCPI`), S-curves, VO/IPC financial impact, or cost/schedule planning**.

## Mandatory Execution Discipline
1. **Compute, never eyeball:** Run `costcraft_engine.py` (or verifiable Python math) for all forecasts, regressions (`R²`), smoothing (`MSE`/`MAPE`), budget utilizations, variances, scenarios, and EVM indices (`CPI`, `SPI`, `EAC`, `ETC`, `VAC`, `TCPI`). Never estimate financial totals or ratios mentally.
2. **Never fabricate missing actuals:** If actual spending, IPCs, or historical periods are missing, report `no_actuals` / `insufficient_data` explicitly—never substitute `0` as actual spend to force a variance calculation.
3. **Validate tabular inputs first:** Before building forecasts or budgets from `.xlsx` or `.csv` files, run `costcraft_engine.py validate` to catch duplicate periods/IDs, unresolved Excel formula errors (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`), invalid numbers, period gaps, and mixed currencies.
4. **Match method to domain:**
   - **Construction & Real Estate Projects:** Use `evm` (BAC + Approved/Pending VOs, CPI/SPI, all 4 PMI/FIDIC EAC formulas, TCPI, IPC burn-rate/unpaid exposure, S-curve) alongside `variance` (`Original vs Revised Budget`, `Budget vs Actual`) and `forecast` (`Run-Rate`, `Seasonal`, `Linear Regression`, `Driver-Based`).
   - **Corporate & Departmental FP&A:** Use `forecast` (`10` models, `--compare-all`), `budget` (`8` methods: Incremental, ZBB, ABB, Flexible, Static, Rolling, Top-Down, Bottom-Up), `variance` (`4` modes with favorable/unfavorable rules), and `scenarios` (`Base / Best / Worst / Custom`).
5. **State statistical & modeling caveats explicitly:** Note that high `R²` or trend fit does not imply causation, flag low sample sizes (`< 3` periods for regression, `< 12` months for seasonality), and separate **Approved VOs** from **Pending/Unapproved VOs** in every cost exposure table.
6. **Preserve data fidelity:** Keep all reported figures, currencies (`EGP`, `USD`, `EUR`, `GBP`, `SAR`, `AED`, `CAD`, `AUD`, `JPY`), units, and dates verbatim.
