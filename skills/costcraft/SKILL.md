---
name: costcraft
description: >-
  CostCraft by ESH: deterministic financial forecasting (10 models), budgeting (8 methods), variance
  analysis (4 modes), scenario simulation, spreadsheet data validation, and construction Cost Control
  / EVM (BAC, PV, EV, AC, CPI, SPI, 4 EAC formulas, ETC, VAC, TCPI, VO/IPC cashflow exposure, S-curves)
  with EGP and multi-currency support. Use on any task involving cost control, budgets, cashflow
  forecasts, variance reports, scenario comparisons, BOQ/VO/IPC financial tracking, or project planning.
license: MIT
metadata:
  author: ESH
  version: "1.0.0"
---

# CostCraft by ESH — Forecasting, Budgeting & Cost Control

Deterministic Python calculation engine (Python 3.9+ stdlib; optional `openpyxl` for `.xlsx` validation) covering corporate FP&A and Construction Cost Control / Earned Value Management (`EVM`), authored by **ESH**.

## Bundled Files

- Engine CLI: [scripts/costcraft_engine.py](./scripts/costcraft_engine.py)
- Formula & schema reference: [references/formulas-and-methods.md](./references/formulas-and-methods.md)
- Unit tests: [scripts/test_costcraft_engine.py](./scripts/test_costcraft_engine.py)

Resolve the script path relative to this skill directory (or from the global Antigravity plugin path):

```bash
python "$HOME/.gemini/config/plugins/costcraft-skill/skills/costcraft/scripts/costcraft_engine.py" <subcommand> [options]
```

## Subcommands

| Subcommand | Purpose | Key Input |
| :--- | :--- | :--- |
| `validate` | Audit `.csv`, `.xlsx`, or `.json` cost/financial tables for duplicates, formula errors, invalid numbers, period gaps, and currency mixing | `--input <file>` (optional `--sheet`, `--period-col`, `--non-negative-cols`) |
| `forecast` | Run any of the `10` FP&A forecasting models or `--compare-all` across monthly/quarterly/annual/rolling (`12`/`18`/`24`m) horizons | JSON payload via `--input <file>` or stdin |
| `budget` | Run `8` budgeting methods (`incremental`, `zero_based`, `activity_based`, `flexible`, `static`, `rolling`, `top_down`, `bottom_up`) with utilization alerts and cap checks | JSON payload via `--input <file>` or stdin |
| `variance` | Run `4` variance modes (`budget_vs_actual`, `forecast_vs_actual`, `forecast_vs_budget`, `original_vs_revised`) with favorable/unfavorable rules and ranked top drivers | JSON payload via `--input <file>` or stdin |
| `scenarios` | Simulate `base`, `best`, `worst`, and `custom` scenarios with isolated driver overrides and deltas vs Base | JSON payload via `--input <file>` or stdin |
| `evm` | Construction Cost Control & Earned Value (`BAC`, Approved/Pending `VO`, `PV/EV/AC`, `CPI/SPI`, 4 `EAC` formulas, `ETC`, `VAC`, `TCPI`, `IPC` burn-rate/unpaid exposure, `S-Curve`, risk flags) | JSON payload via `--input <file>` or stdin |

Pass `--format json|markdown|both` (default `json`) to emit structured JSON, Markdown executive tables, or both.

## Standard Workflow

1. **Validate inputs first** when working from Excel/CSV exports:
   ```bash
   python "$HOME/.gemini/config/plugins/costcraft-skill/skills/costcraft/scripts/costcraft_engine.py" validate --input data.xlsx --period-col period
   ```
   Surface every `error` before running forecasts or variances; never ignore `#REF!`, `#DIV/0!`, or duplicate periods.

2. **Choose the right module(s):**
   - **Construction project / contractor cost control (`BOQ`, `VO`, `IPC`, `EVM`, `S-Curve`):** Run `evm` first, then `variance` (`original_vs_revised` / `budget_vs_actual`) and `forecast` (`run_rate` / `linear_regression` / `seasonal`) for monthly cash outflow projections.
   - **Corporate / department budget & FP&A:** Run `forecast --compare-all` to benchmark candidate models, `budget` for cap/utilization checks, `variance` for top drivers, and `scenarios` for `Base / Best / Worst` sensitivity.

3. **Respect hard analytical guardrails:**
   - **Zero fabrication of actuals:** Never treat missing actual months as `0`. Report `no_actuals` / `hasSufficientData: false`.
   - **Safe denominators & tax:** Never divide by zero; compute zero income tax when `profitBeforeTax <= 0`.
   - **Separate VO buckets:** Always distinguish `Approved VOs` (inside Revised Contract/BAC) from `Pending / Under-Review VOs` (risk-weighted exposure).
   - **Statistical honesty:** Report `R²`, `MSE`/`MAPE`, sample count, and explicitly state that trend fit or high `R²` does not imply causation.
   - **Exclude totals from driver ranking:** Rank only granular cost/revenue lines so aggregate rows (`Total Revenue`, `EBITDA`, `Net Income`) never double-count variance contributors.

4. **Consult [references/formulas-and-methods.md](./references/formulas-and-methods.md)** when selecting between the `10` forecasting models, `8` budgeting methods, or `4` EAC formulas, or when verifying JSON input schemas.
