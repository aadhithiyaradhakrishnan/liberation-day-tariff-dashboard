# Liberation Day Tariff Impact — Project Overview

**Paper:** Ignatenko, Macedoni, Lashkaripour & Simonovska (2025)
**Event:** April 2, 2025 — US "Liberation Day" tariff announcements
**Scope:** 194 countries, multiple tariff scenarios, 3 sector deep-dives, AI-powered dashboard with a live MCP server

---

## What This Project Does

This project replicates a cutting-edge 2025 economics paper and extends it into a
full-stack interactive analysis platform. It models how the April 2025 US tariff
announcements ripple through the global economy — measuring welfare, prices,
employment, and trade for every country on earth — then wraps that analysis in an
interactive dashboard and exposes it to AI agents via the Model Context Protocol.

---

## Architecture

```
Paper (2025)
    ↓
Raw Data (CEPII, USITC, OECD, BEA, BLS, Cavallo)
    ↓
GE Model Solver (194 countries, multiple scenarios)
    ↓
Sector Analyses (Pharma, Retail, Manufacturing)
    ↓
Output Files (.npz, .csv, .tex, .png)
    ↓
┌──────────────────┬─────────────────────┐
│   Dashboard      │    MCP Server       │
│   (Streamlit)    │    (FastMCP)        │
│   6 tabs         │    8 tools          │
│   + AI chat      │    stdio protocol   │
└──────────────────┴─────────────────────┘
         ↓                   ↓
   Human analyst      External AI agents
```

---

## Layer 1 — The Academic Foundation

The paper quantifies the global economic impact of Liberation Day tariffs using a
state-of-the-art multi-country, multi-sector General Equilibrium model.

The project replicates it in three languages:

| Language | Entry point         | Purpose                        |
|----------|---------------------|--------------------------------|
| MATLAB   | `run_all_matlab.m`  | Original model solver          |
| Stata    | `run_all_stata.do`  | Econometric tables             |
| Python   | `run_all_python.py` | Full Python replication (primary path) |

---

## Layer 2 — The Economic Model

A **194-country General Equilibrium model** (Caliendo-Parro framework):

- Inputs: bilateral trade flows (CEPII/ITPD-E), USTR tariff schedule, OECD ICIO input-output tables, HTS-8 product-level tariffs (13,100 lines)
- Solves for equilibrium prices and quantities under each tariff scenario
- Outputs welfare, CPI, employment, and trade changes for every country

**Metrics computed per country per scenario:**

| Index | Metric             |
|-------|--------------------|
| 0     | Welfare (%)        |
| 1     | Trade deficit (%)  |
| 2     | Exports / GDP (%)  |
| 3     | Imports / GDP (%)  |
| 4     | Employment (%)     |
| 5     | CPI (%)            |
| 6     | Revenue / GDP (%)  |

**Scenarios modeled** (single-sector baseline + multi-sector IO-adjusted version):

| Scenario | Description |
|----------|-------------|
| USTR + No Retaliation | Liberation Day tariffs, no foreign response (baseline) |
| USTR + Lump-Sum Rebate | Tariff revenue recycled via lump-sum transfers |
| Optimal Tariff | US maximises own welfare |
| USTR + Reciprocal Retaliation | Trading partners match US tariffs |
| USTR + Optimal Retaliation | Trading partners respond optimally |
| Regional trade-war variants | Bloc-level retaliation scenarios |
| Deficit-framework variants | Dekle et al. fixed-deficit vs. Ossa zero-deficit |
| Flat 15% (Custom) | Uniform 15% tariff on all US imports — re-run GE solver live from the dashboard |

**Headline replicated result:** USTR Liberation Day tariffs, no retaliation → US welfare **+0.60%**, US CPI **+7.09%**, imports/GDP **-22.6%** (matches paper's Table 4).

**Key model files:**
```
code_python/
├── utils/solver_utils.py           ← GE solver core
├── utils/data_utils.py             ← shared data loading (ICIO, pharma, Cavallo, HTS8)
├── analysis/main_baseline.py       ← baseline scenario (Tables 1-3, 9)
├── analysis/main_deficit.py        ← deficit framework (Table 10)
├── analysis/main_regional.py       ← regional breakdown (Table 8)
├── analysis/sub_multisector_baseline.py  ← multi-sector K=4
├── analysis/sub_multisector_io.py  ← multi-sector IO model (Table 4)
├── analysis/generate_table_4.py    ← Table 4 generator
└── analysis/generate_table_11.py   ← Table 11 generator
```

**Replication accuracy vs. the original MATLAB paper:** exact match on Tables 1–3, 4, 8, 9; Table 10 exact for Dekle-style cases, documented numerical limitation for the Ossa zero-deficit cases (SciPy's solvers don't converge as well as MATLAB's `trust-region-dogleg` there); Table 11 within 0.2pp.

---

## Layer 3 — Sector Analyses

### Pharma Supply Chain
**Data source:** USITC DataWeb (`data/Pharma1.xlsx`) — HTS codes 3002, 3003, 3004. This is the authoritative pharma source for this project; a separate `pharma_bilateral_trade.xlsx` (UN Comtrade) file exists in the repo but is **not** used.

**2024 US pharma imports:** $210.8B
**Trade-weighted Liberation Day tariff:** 21.28%

Key findings:
- Ireland is the top single supplier (26% of 2024 imports) with a 20% tariff
- Supply base is not highly concentrated (HHI ≈ 1,047), but the top five countries supply 56.5% of imports
- Modeled drug-price pressure: +2.47% (production-cost pass-through route) to +10.34% (import-dependence pass-through route)
- Implied import volume response ≈ -40% at elasticity 2.3
- Burden is highly regressive: the poorest income quintile bears ~7× the cost (as % of income) of the richest

**Outputs:**
```
python_output/
├── pharma1_objective1_dependence_2025.csv       ← top suppliers by share
├── pharma1_objective2_sourcing_shifts_2025.csv  ← pre/post tariff shifts
├── pharma1_objective3_consumer_burden_2025.csv  ← quintile incidence
├── pharma1_country_exposure_2024.csv            ← country-level exposure
├── pharma1_supply_chain_risk_2024.csv           ← risk tiers
└── pharma1_hts_exposure_2024.csv                ← product-level exposure
```

### Retail & Consumer Prices
**Data sources:** Illustrative retail prices (999 SKUs, 5 categories), Cavallo et al. daily price indices (US/Canada/Mexico/China), and official BLS CPI through May 2026 for a "did the model's prediction actually happen?" reality check.

Key findings:
- Tariff burden is regressive: Q1 bears 8.40% of budget vs Q5 at 5.94% (ratio: 1.41×)
- GE dampening factor ≈ 0.52× — actual modeled impact is roughly half the naïve first-order pass-through estimate
- Cavallo price index shows US prices rising faster than Canada/Mexico post-Liberation Day

### Manufacturing Exposure
**Data sources:** BEA gross output by NAICS (417 NAICS4 sectors, 2016–2021), BLS PPI (10 NAICS4 sectors), OECD ICIO input-output coefficients, HTS8 tariff shocks.

Key findings:
- Total manufacturing gross output: $6.32T (2021)
- Manufacturing tariff exposure (trade-weighted) jumps sharply post-Liberation Day
- Manufacturing CPI contribution is the dominant share of the total CPI effect (~96%, ≈+6.8–7.1pp of the ~+7.1% total)
- IO multiplier effects amplify intermediate-import tariffs through supply chains
- Tab was later rebuilt to lead with **measured** post-tariff data rather than only model predictions

---

## Layer 4 — Data Sources

```
data/
├── base_data/                              ← 194×194 bilateral trade matrix, USTR tariff schedule, country labels
├── ITPDS/                                  ← International Trade & Production Database (194 countries × 4 sectors)
├── OECD_ICIO_SML_2016_2022/                ← OECD inter-country input-output tables
├── processed/icio_2022/                    ← pre-processed IO coefficient matrices
├── processed/shocks/                       ← HTS8-derived tariff shocks
├── Pharma1.xlsx                            ← USITC pharma imports 2018–2025 (authoritative pharma source)
├── daily_price_indices_cavallo_etal.csv    ← US, Canada, Mexico, China price indices
├── retail_prices_illustrative.csv          ← retail price before/after tariff
├── us_tariff_schedule_2025_hts8.csv        ← 13,100 HTS-8 product lines
└── code_and_release_data/
    └── 301 model/
        ├── D_GO_by_NAICS.xlsx              ← BEA gross output by NAICS
        └── D_price_indices.xlsx            ← BLS PPI by NAICS subsector
```

`data/` is ~9GB total; large files (sectoral tariffs 5.2GB, BACI trade data 348MB) aren't checked into git — they're regenerated or auto-downloaded from Hugging Face Hub at runtime (`download_data.py`). See `DATA_README.md`.

---

## Layer 5 — The Dashboard

**Tech stack:** Streamlit + Plotly (dark theme)
**Entry point:** `dashboard/app.py` (~2,500 lines)

### 6 Tabs

| Tab | Content |
|-----|---------|
| Macro Overview | World welfare choropleth map, country winners/losers, scenario comparison KPIs, bilateral-trade-matrix analysis |
| Pharma Supply Chain | Import trends (2018–2025), supplier dependence & HHI, sourcing-shift simulation, quintile burden, supply-chain amplification analysis |
| Retail & Consumer Prices | Cavallo price indices, official BLS CPI through May 2026, category price increases, quintile burden |
| Manufacturing Exposure | NAICS gross output, tariff shocks by sector, PPI trends, measured-data-first "reality check" vs. model prediction |
| MCP Analyst | Claude chat — every tool call goes over the live MCP protocol (subprocess, stdio), not a direct Python import |
| Build Your Scenario | Full GE simulation engine — user sets custom tariff rates and the app re-solves the model live (`ge_scenario_runner.py`) |

An earlier "AI Analyst" tab (direct in-process Python tool calls, no MCP) and a "Country Explorer" sidebar existed in prior iterations but have since been **removed** — MCP Analyst is now the only AI chat surface, and every AI tool call goes through the real MCP protocol.

### Design System
- Background: `#0f1117`
- Accent blue: `#2563eb`
- Positive: `#22d3a0`
- Negative: `#f87171`
- Warning: `#fbbf24`
- Font: Inter

---

## Layer 6 — MCP Server

**File:** `mcp_server/server.py` (~880 lines)
**Framework:** FastMCP
**Transport:** stdio (spawned as subprocess by the dashboard, or connectable from any MCP client — e.g. Claude Desktop)

### How it works

```
Client connects (dashboard or external AI)
        ↓
initialize() — MCP handshake
        ↓
list_tools() — server returns tool definitions dynamically
        ↓
tools/call — client sends tool name + arguments
        ↓
Server executes Python function, reads data files
        ↓
Returns {data: {...}, chart_spec: {...}} as JSON
        ↓
Client renders result (text + Plotly chart)
```

### 8 Tools

| Tool | Description |
|------|-------------|
| `get_welfare_results` | GE welfare/CPI/trade results by country and scenario |
| `get_scenario_comparison` | Pivot welfare across multiple countries × scenarios |
| `get_pharma_supplier_risk` | Supplier HHI concentration and risk tiers |
| `get_quintile_burden` | Regressive tariff incidence by income quintile |
| `get_manufacturing_shock` | Sector tariff shocks and gross output by NAICS |
| `get_manufacturing_reality` | Measured post-tariff manufacturing data vs. model prediction |
| `get_retail_price_reality` | Measured BLS CPI series vs. model-predicted retail price impact |
| `run_tariff_scenario` | Custom tariff partial-equilibrium welfare approximation |

Every tool returns `{data: {...}, chart_spec: {...}}` — a ready-to-render Plotly figure dict, so both the dashboard and any external MCP client get a chart, not just numbers.

### Running the MCP server standalone
```bash
python -m mcp_server.server
```
Any MCP-compatible client (Claude Desktop, Cursor) can then connect to it.

---

## Tech Stack

| Component | Technology |
|-----------|------------|
| Economic model | Python (NumPy, SciPy — Levenberg-Marquardt solver replicating MATLAB `fsolve`) |
| Data handling | pandas, openpyxl (Excel), NPZ (compressed NumPy) for cached model outputs |
| Dashboard | Streamlit + Plotly |
| AI layer | Anthropic API (Claude), via the `anthropic` Python SDK |
| Tool protocol | MCP via FastMCP, stdio transport |
| Original replication targets | MATLAB (`run_all_matlab.m`), Stata (`run_all_stata.do`) — kept for cross-validation |
| Large-file hosting | Hugging Face Hub auto-download (repo data exceeds what fits in git) |
| Deployment | Streamlit Cloud (has its own `requirements.txt`) |
| Report | LaTeX capstone report (`capstone_report/capstone_report.tex`) |

---

## Project Structure

```
liberation-day-tariff-dashboard/
├── code_python/                  ← Python replication of GE model + sector analyses
│   ├── analysis/                 ← scenario runners + sector analyses
│   └── utils/                    ← solver + data-loading utilities
├── code/                         ← MATLAB/R visualisation code
├── data/                         ← all raw data inputs
├── python_output/                ← all computed outputs (tables, figures, npz caches)
├── dashboard/
│   ├── app.py                    ← 6-tab Streamlit dashboard
│   └── compute_15pct_scenario.py ← runs GE solver for custom flat-tariff scenario
├── mcp_server/
│   └── server.py                 ← FastMCP server with 8 tools
├── .streamlit/
│   ├── secrets.toml              ← Anthropic API key (gitignored)
│   └── config.toml               ← headless mode
├── output/                       ← original paper outputs
├── capstone_report/              ← academic report
├── run_all_python.py             ← master runner
├── run_all_matlab.m
├── run_all_stata.do
├── requirements.txt
├── requirements_mcp.txt
├── README.md
└── PROJECT_DOCUMENTATION.md      ← full narrative writeup
```

---

## Key Results (USTR No-Retaliation Baseline)

| Metric | US Value |
|--------|----------|
| Welfare change | +0.60% |
| CPI increase | +7.09pp |
| Imports/GDP | -22.6% |
| Pharma tariff (trade-weighted) | 21.28% |
| Drug price pressure | +2.47% to +10.34% |
| Q1 retail burden | 8.40% of budget |
| Q5 retail burden | 5.94% of budget |
| Regressivity ratio | 1.41× |

---

## Known Limitations

- Table 10 (Ossa zero-deficit framework) doesn't fully replicate in SciPy for 2 of 4 cases — a solver-precision issue, not a modeling error.
- `.streamlit/secrets.toml` (holds the Anthropic API key) is gitignored — anyone running this fresh needs to supply their own key.
- Several loose root-level files (presentation-build scripts, `tmp/`, `node_modules/`) are working artifacts from building presentation materials, not part of the core pipeline.

---

*Built on top of Ignatenko, Macedoni, Lashkaripour & Simonovska (2025)*
