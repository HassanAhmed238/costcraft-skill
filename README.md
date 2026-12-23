# CostCraft by ESH (`costcraft-skill`)

An open-source AI agent skill and deterministic Python calculation engine for **Financial Forecasting**, **Budgeting**, **Variance Analysis**, **Scenario Simulation**, **Spreadsheet Validation**, and **Construction Cost Control / Earned Value Management (`EVM`)**.

Built by **ESH** · Python 3.9+ stdlib only (no external packages required for core calculations; optional `openpyxl` for `.xlsx` validation) · MIT License.

## Why CostCraft?

LLMs routinely make arithmetic errors, invent missing actuals as zeros, or overlook Excel formula errors (`#REF!`, `#DIV/0!`). CostCraft pairs an always-on discipline rule (`rules/AGENTS.md`) with a zero-dependency CLI engine (`costcraft_engine.py`) so agents run verifiable math instead of estimating totals mentally.

## Capabilities

| Module | What It Computes |
| :--- | :--- |
| **`forecast`** | `10` forecasting models (`top_down`, `bottom_up`, `historical_trend`, `driver_based`, `percent_of_revenue`, `moving_average`, `exponential_smoothing`, `linear_regression`, `seasonal`, `run_rate`), `--compare-all`, monthly/quarterly/annual/rolling (`12`/`18`/`24`m) horizons, OLS `R²`, `MSE`/`MAPE`, seasonal indices, and full P&L + Cash Flow + Working Capital. |
| **`budget`** | `8` budgeting methods (`incremental`, `zero_based`, `activity_based`, `flexible`, `static`, `rolling`, `top_down`, `bottom_up`), flexible `fixed`/`variable`/`semi_variable` cost scaling, departmental cap checks, and spending threshold alerts (`within`, `approaching`, `over`, `no_actuals`). |
| **`variance`** | `4` comparison modes (`budget_vs_actual`, `forecast_vs_actual`, `forecast_vs_budget`, `original_vs_revised`) with `favorable`/`unfavorable` rules, top-5 granular driver ranking, and strict refusal to fabricate zero actuals. |
| **`scenarios`** | Isolated `base`, `best`, `worst`, and `custom` scenario simulation with full deltas vs Base across Revenue, EBITDA, Net Income, Cash Flow, and projected budget utilization. |
| **`evm`** | Construction Cost Control & Earned Value: Original Contract, Approved vs Pending `VO`s (weighted & worst-case), `BAC`, `PV/EV/AC`, `CV/SV`, `CPI/SPI`, all `4` PMI/FIDIC `EAC` formulas, `ETC`, `VAC`, `TCPI`, `IPC` unpaid backlog & burn rate, `S-Curve`, and automatic executive risk flags. |
| **`validate`** | Audits `.csv`, `.xlsx`, and `.json` sheets for duplicate periods, unresolved Excel formulas/errors (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`), invalid numbers, negative values on non-negative columns, monthly period gaps, and mixed currencies. |

Supported currencies: `EGP`, `USD`, `EUR`, `GBP`, `AED`, `SAR`, `CAD`, `AUD`, `JPY`.

## Installation

### 1. Antigravity (Global Plugin with Skill + Always-On Rule)
Clone this repository into `~/.gemini/config/plugins/costcraft-skill`:

```bash
git clone https://github.com/HassanAhmed238/costcraft-skill.git ~/.gemini/config/plugins/costcraft-skill
```

### 2. Universal Skills CLI (`npx skills`)
```bash
npx skills add HassanAhmed238/costcraft-skill -g
```

### 3. Claude Code / Codex / Gemini CLI
Copy `skills/costcraft` into your global skills directory (`~/.claude/skills/costcraft`, `$CODEX_HOME/skills/costcraft`, or `~/.gemini/skills/costcraft`).

## CLI Quickstart

```bash
# Construction EVM & VO/IPC Cashflow Control (Markdown report)
echo '{"project_name":"Mixed-Use Tower — Package A","currency":"EGP","original_contract":500000000,"approved_vos":35000000,"pending_vos":28000000,"pending_vo_probability":0.6,"pv":320000000,"ev":280000000,"ac":320000000,"certified_ipcs_net":300000000,"paid_to_date":265000000,"monthly_actuals":[18000000,21000000,24000000]}' \
  | python skills/costcraft/scripts/costcraft_engine.py evm --format markdown

# Validate a spreadsheet or CSV before modeling
python skills/costcraft/scripts/costcraft_engine.py validate --input financials.csv --period-col period

# Compare all 10 forecasting models side by side
python skills/costcraft/scripts/costcraft_engine.py forecast --input model.json --compare-all --format markdown
```

## Run Tests

```bash
python -B -m unittest discover -s skills/costcraft/scripts -p "test_*.py" -v
```

## Structure

```text
costcraft-skill/
├── assets/logo.svg
├── plugin.json                              # Antigravity plugin manifest
├── .claude-plugin/plugin.json               # Claude Code plugin manifest
├── .codex-plugin/plugin.json                # Codex plugin manifest
├── rules/AGENTS.md                          # Always-on analytical discipline rule
└── skills/costcraft/
    ├── SKILL.md                             # Agent skill instructions
    ├── references/formulas-and-methods.md   # Complete formulas & JSON schemas
    └── scripts/
        ├── costcraft_engine.py              # Zero-dep Python calculation engine
        └── test_costcraft_engine.py         # Unit test suite
```

## License

MIT — Copyright (c) 2026 **ESH**. See [LICENSE](./LICENSE).
