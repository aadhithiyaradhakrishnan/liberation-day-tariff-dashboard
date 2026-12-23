# Liberation Day Tariffs: Replication, Sector Analysis & Interactive Dashboard

**Python replication and extension of "Making America Great Again? The Economic Impacts of Liberation Day Tariffs"**

By Ignatenko, Macedoni, Lashkaripour, and Simonovska (2025)

---

## Overview

This repository provides three layers, built on top of each other:

1. **Phase 1 — GE Model Replication**: A complete Python translation of the MATLAB general equilibrium trade model from Ignatenko et al. (2025). 194 countries, K=4 sectors, solved via Levenberg-Marquardt. Exact match on Tables 1–3, 4, 8, 9; Table 10 exact for Dekle-style cases (documented solver limitation for Ossa zero-deficit cases); Table 11 within 0.2pp.

2. **Phase 2 — Sector-Specific Extension**: Three original analysis modules (pharmaceuticals, retail/consumer prices, manufacturing) that decompose the aggregate GE result into sector- and household-level impacts, using additional real-world datasets the original paper didn't use.

3. **Phase 3 — Interactive Dashboard & MCP Server**: A Streamlit dashboard (6 tabs) with an AI chat tab backed by a custom MCP (Model Context Protocol) server, so both humans and AI agents can query the results.

```
Academic paper (MATLAB/Stata, 2025)
        │
        ▼
Python replication of the GE model  ──────────────►  Sector deep-dive analyses
        │                                              (pharma, retail, manufacturing)
        ▼                                                       │
Output tables/figures/npz  ◄─────────────────────────────────────┘
        │
        ▼
┌─────────────────────────────┬──────────────────────────────┐
│   Streamlit Dashboard        │      MCP Server              │
│   (dashboard/app.py)         │      (mcp_server/server.py)  │
│   6 tabs, Plotly charts      │      8 tools, stdio protocol │
└─────────────────────────────┴──────────────────────────────┘
```

---

## Key Results

### GE Model (Phase 1) — matches Ignatenko et al. Table 4

| Scenario | US Welfare | US CPI | Imports/GDP |
|---|---|---|---|
| USTR Liberation Day, no retaliation | +0.60% | +7.09% | -22.6% |
| Full reciprocal retaliation | -1.02% | +4.38% | -30.1% |

### Sector Decomposition (Phase 2) — original contribution

**Manufacturing (~96% of CPI impact)**
- Manufacturing gross output: $6.32T (2021)
- Manufacturing CPI contribution: ≈+6.8–7.1pp of the ~+7.1% total
- IO multiplier effects amplify intermediate-import tariffs through supply chains
- 417 NAICS4 sectors covered (BEA gross output + BLS PPI)

**Pharmaceuticals (supply chain analysis)**
- **Data source: `data/Pharma1.xlsx`** — USITC DataWeb import data, HTS codes 3002/3003/3004 (the authoritative pharma source for this project)
- 2024 US pharma imports: $210.8B; trade-weighted Liberation Day tariff: 21.28%
- Ireland is the top single supplier (26% of 2024 imports, 20% tariff); supply base is not highly concentrated (HHI ≈ 1,047), but the top five countries supply 56.5% of imports
- Modeled drug-price pressure: +2.47% to +10.34% depending on pass-through route
- Implied import volume response ≈ -40% at elasticity 2.3
- Burden is regressive — poorest income quintile bears ~7× the cost (as % of income) of the richest

**Retail / Consumer Goods (distributional incidence)**
- Tariff burden is regressive: Q1 (poorest) = 8.40% of budget, Q5 (richest) = 5.94%
- Regressivity ratio: 1.41x (poorest pay 41% more as share of budget)
- GE dampening factor ≈ 0.52x (actual modeled impact is roughly half the naive first-order pass-through estimate)
- Cavallo daily price data shows US prices rising faster than Canada/Mexico post-Liberation Day
- Cross-checked against official BLS CPI data through May 2026 ("did the model's prediction actually happen?")

---

## The Dashboard (`dashboard/app.py`)

Streamlit + Plotly, dark theme, **6 tabs**:

| Tab | Content |
|---|---|
| Macro Overview | World welfare choropleth, country winners/losers, scenario comparison KPIs, bilateral-trade-matrix analysis |
| Pharma Supply Chain | Import trends 2018–2025, supplier dependence & HHI, sourcing-shift simulation, quintile burden |
| Retail & Consumer Prices | Cavallo price indices, official BLS CPI through May 2026, category price increases, quintile burden |
| Manufacturing Exposure | NAICS gross output, tariff shocks by sector, PPI trends, measured-data-first "reality check" vs. model prediction |
| MCP Analyst | Claude chat where every tool call goes over the live MCP protocol (subprocess, stdio) |
| Build Your Scenario | Full GE simulation engine — set custom tariff rates and re-solve the model live |

Design system: background `#0f1117`, accent blue `#2563eb`, positive `#22d3a0`, negative `#f87171`, warning `#fbbf24`, font Inter.

## Excel Workbook (`excel/`)

[`Liberation_Day_Tariff_Workbook.xlsx`](excel/Liberation_Day_Tariff_Workbook.xlsx) puts the model results and the measured data in one 14-tab workbook, built with Power Query, PivotTables, XLOOKUP and live formulas.

| Summary | Scenario Explorer |
|---|---|
| ![Workbook summary tab](excel/screenshots/summary.png) | ![Scenario Explorer tab](excel/screenshots/scenario_explorer.png) |
| **Tariff What-If** | **Predicted vs Actual** |
| ![Tariff What-If tab](excel/screenshots/tariff_what_if.png) | ![Predicted vs Actual tab](excel/screenshots/predicted_vs_actual.png) |

`excel/build_workbook.py` rebuilds the workbook from the project data (Windows with Excel 365 and `pywin32`).

## Power BI Dashboard (`powerbi/`)

A 4-page Power BI report covering seven tariff scenarios. Values are model estimates in percent unless labeled otherwise. The country page leaves out results flagged as unreliable (welfare change above 20% in any scenario of that model).

| Overview | Country Impact |
|---|---|
| ![Overview page](powerbi/screenshots/overview.png) | ![Country impact page](powerbi/screenshots/country_impact.png) |
| **Pharma Supply Chain** | **Retail & Manufacturing** |
| ![Pharma page](powerbi/screenshots/pharma.png) | ![Retail and manufacturing page](powerbi/screenshots/retail_manufacturing.png) |

To open it:

1. Open `powerbi/LiberationDayTariffDashboard.pbip` in Power BI Desktop.
2. Go to **Transform data > Edit parameters** and set `DataFolder` to the full path of `powerbi/data` on your computer.
3. Click **Refresh**.

## The MCP Server (`mcp_server/server.py`)

FastMCP server, stdio transport, spawned as a subprocess by the dashboard (or connectable from any MCP client, e.g. Claude Desktop). Exposes **8 tools**:

| Tool | Purpose |
|---|---|
| `get_welfare_results` | GE welfare/CPI/trade results by country + scenario |
| `get_scenario_comparison` | Pivot welfare across multiple countries × scenarios |
| `get_pharma_supplier_risk` | Pharma supplier HHI concentration and risk tiers |
| `get_quintile_burden` | Regressive tariff incidence by income quintile |
| `get_manufacturing_shock` | Sector tariff shocks and gross output by NAICS |
| `get_manufacturing_reality` | Measured post-tariff manufacturing data vs. model prediction |
| `get_retail_price_reality` | Measured BLS CPI series vs. model-predicted retail price impact |
| `run_tariff_scenario` | Live partial-equilibrium welfare approximation for custom tariff rates |

Every tool returns `{data: {...}, chart_spec: {...}}` so both the dashboard and any external MCP client render a chart, not just numbers. Run standalone:

```bash
python -m mcp_server.server
```

---

## Quick Start

### Prerequisites

```
Python 3.10+
numpy, scipy, pandas, plotly, streamlit, openpyxl, anthropic, fastmcp, mcp, huggingface_hub
```

### Installation

```bash
git clone https://github.com/aadhithiyaradhakrishnan/liberation-day-tariff-dashboard.git
cd liberation-day-tariff-dashboard
pip install -r requirements.txt
```

### Running

```bash
# Run the full Phase 1 + Phase 2 pipeline (GE model + sector analyses)
python run_all_python.py

# Launch the dashboard
streamlit run dashboard/app.py

# Run the MCP server standalone (e.g. to connect from Claude Desktop)
python -m mcp_server.server
```

`.streamlit/secrets.toml` needs `ANTHROPIC_API_KEY = "sk-ant-..."` for the MCP Analyst chat tab to work.

Phase 2 requires these prerequisite files in `python_output/` (generated by Phase 1):
- `baseline_results.npz` — single-sector GE (194 countries, 9 scenarios)
- `multisector_io_results.npz` — multi-sector IO-adjusted GE (181 countries, 2 scenarios)

### Running Individual Components

```bash
# Phase 1 -- GE model
python code_python/analysis/main_baseline.py             # Tables 1-3, 9
python code_python/analysis/sub_multisector_baseline.py   # Multi-sector baseline
python code_python/analysis/sub_multisector_io.py         # Multi-sector IO (Table 4)
python code_python/analysis/main_regional.py              # Table 8
python code_python/analysis/main_deficit.py               # Table 10
python code_python/analysis/generate_table_4.py           # Table 4 comparison
python code_python/analysis/generate_table_11.py          # Table 11

# Phase 2 -- sector analyses
python code_python/analysis/sector_manufacturing.py
python code_python/analysis/sector_pharma.py
python code_python/analysis/sector_retail.py
```

---

## Output Files

All results are generated in `python_output/`:

### Phase 1: GE Model Tables
| File | Description |
|---|---|
| `Table_1.tex` | Baseline scenarios (USTR, lump-sum, optimal) |
| `Table_2.tex` | Retaliation scenarios |
| `Table_3.tex` | Tariff revenue analysis |
| `Table_4.tex` | Single-sector vs multi-sector comparison |
| `Table_8.tex` | Regional trade war scenarios |
| `Table_9.tex` | Alternative specifications (Eaton-Kortum, elasticity) |
| `Table_10.tex` | Deficit framework (Dekle vs Ossa) |
| `Table_11.tex` | Global trade-to-GDP and employment changes |

### Phase 2: Sector Analysis Tables and Figures
| File | Description |
|---|---|
| `Table_S1_manufacturing.tex` | Top manufacturing partners by tariff exposure |
| `Table_S1b_manufacturing_naics.tex` | Top 12 NAICS sub-sectors by gross output |
| `Table_S2_manufacturing_optimal.tex` | Alternative tariff scenario comparison |
| `Table_S3_pharma_price.tex` | Pharma price and import volume impacts |
| `Table_S4_pharma_suppliers.tex` | Supplier shares and HHI (from Pharma1.xlsx) |
| `Table_S5_retail_passthrough.tex` | Sector CPI pass-through decomposition |
| `Table_S6_retail_incidence.tex` | Income quintile distributional incidence |
| `fig_manufacturing_*.png` | Tariff exposure, scenarios, HTS8 comparison, NAICS breakdown |
| `fig_pharma_*.png` | Supplier shift, price comparison |
| `fig_retail_*.png` | CPI decomposition, welfare gap, quintile incidence, Cavallo prices |

### Data Files
| File | Description |
|---|---|
| `baseline_results.npz` | Single-sector GE results (194 countries, 7 metrics, 9 scenarios) |
| `multisector_baseline_results.npz` | Multi-sector GE without IO linkages |
| `multisector_io_results.npz` | Multi-sector GE with IO linkages (paper's primary result) |
| `sector_manufacturing_results.npz` | Manufacturing sector computed values |
| `sector_pharma_results.npz` | Pharma sector computed values |
| `sector_retail_results.npz` | Retail sector computed values |

---

## Replication Accuracy (Phase 1)

| Table | Description | Status |
|-------|-------------|--------|
| Table 1 | Baseline policy scenarios | Exact match |
| Table 2 | Retaliation scenarios | Exact match |
| Table 3 | Tariff revenue analysis | Exact match |
| Table 4 | Multi-sector comparison (US welfare: 0.60%) | Exact match |
| Table 7 | Trade elasticity estimation | N/A (Stata-based) |
| Table 8 | Regional trade war scenarios | Exact match |
| Table 9 | Alternative specifications (Eaton-Kortum) | Exact match |
| Table 10 | Deficit framework | Cases 1 & 3 exact; Cases 2 & 4 documented limitation |
| Table 11 | Global trade-to-GDP changes | Close match (0.2pp tolerance) |

**Table 10 limitation**: The Ossa (2014) zero-deficit framework has equilibrium equations spanning 25 orders of magnitude. MATLAB's trust-region-dogleg solver handles this internally; SciPy's solvers cannot converge. Cases 1 and 3 (Dekle et al. fixed-deficit, the paper's baseline framework) match exactly.

---

## Data Sources

### Included in repository (`data/`)
- **ITPD-E**: International Trade and Production Database (194 countries x 4 sectors)
- **Base data**: Country labels, tariff rates, trade flows

### Team-sourced data (`data/`)
- **OECD ICIO 2022**: Inter-country IO tables (81 countries x 50 sectors, pre-processed to `io_coeff_matrix.npy`)
- **US HTS8 Tariff Schedule 2025**: 13,100 product lines (`us_tariff_schedule_2025_hts8.csv`)
- **Pharma imports (USITC DataWeb)**: HTS 3002/3003/3004, 2018–2025 (`Pharma1.xlsx`) — this is the authoritative pharma source for this project. A separate `pharma_bilateral_trade.xlsx` (UN Comtrade) file exists in the repo but is **not** used.
- **Cavallo daily price indices**: US/Canada/Mexico/China (`daily_price_indices_cavallo_etal.csv`)
- **Retail product prices**: 999 products, 5 categories (`retail_prices_illustrative.csv`)
- **BEA Gross Output by NAICS**: 417 NAICS4 sectors, 2016-2021 (`D_GO_by_NAICS.xlsx`)
- **BLS PPI/MPI**: 10 NAICS4 sectors, 2012-2018 (`D_price_indices.xlsx`)
- **Official BLS CPI**: through May 2026, used as a "did the model's prediction happen?" reality check

### Large files (not in repo — see `DATA_README.md`)
`data/` is ~9GB total. Large files (sectoral tariffs 5.2GB, BACI trade data 348MB) aren't checked into git; they're either regenerated or auto-downloaded from Hugging Face Hub at runtime (`download_data.py`).

---

## Repository Structure

```
liberation-day-tariff-dashboard/
|-- README.md
|-- PROJECT_DOCUMENTATION.md           # Full narrative writeup of the project
|-- run_all_python.py                  # Single entry point: Phase 1 + Phase 2
|-- run_all_matlab.m                   # Original MATLAB replication target
|-- run_all_stata.do                   # Original Stata replication target
|
|-- code_python/
|   |-- analysis/
|   |   |-- main_baseline.py           # Single-sector GE (Tables 1-3, 9)
|   |   |-- main_regional.py           # Regional trade wars (Table 8)
|   |   |-- main_deficit.py            # Deficit framework (Table 10)
|   |   |-- sub_multisector_baseline.py # Multi-sector K=4
|   |   |-- sub_multisector_io.py       # Multi-sector IO (Table 4)
|   |   |-- generate_table_4.py        # Table 4 generator
|   |   |-- generate_table_11.py       # Table 11 generator
|   |   |-- sector_manufacturing.py    # Manufacturing + NAICS analysis
|   |   |-- sector_pharma.py           # Pharmaceutical supply chain
|   |   |-- sector_retail.py           # Retail distributional incidence
|   |   `-- retail_consumer_deep_analysis.py
|   |-- utils/
|   |   |-- data_utils.py              # Shared data loading (ICIO, pharma, Cavallo, HTS8)
|   |   `-- solver_utils.py            # GE solver core
|   `-- requirements.txt
|
|-- dashboard/
|   |-- app.py                        # 6-tab Streamlit dashboard
|   `-- compute_15pct_scenario.py     # Live GE re-solve for custom scenario tab
|
|-- mcp_server/
|   `-- server.py                     # FastMCP server, 8 tools, stdio transport
|
|-- capstone_report/
|   `-- capstone_report.tex           # Full LaTeX capstone report
|
|-- data/
|   |-- base_data/                    # Tariffs, country labels
|   |-- ITPDS/                        # Trade and production database
|   |-- OECD_ICIO_SML_2016_2022/      # OECD ICIO annual tables
|   |-- processed/icio_2022/          # Pre-processed IO matrices
|   |-- processed/shocks/             # HTS8-derived tariff shocks
|   |-- code_and_release_data/301 model/  # BEA NAICS + BLS PPI data
|   |-- Pharma1.xlsx                  # Authoritative pharma source (USITC)
|   |-- daily_price_indices_cavallo_etal.csv
|   |-- retail_prices_illustrative.csv
|   `-- us_tariff_schedule_2025_hts8.csv
|
`-- python_output/                    # All generated outputs (tables, figures, npz caches)
```

---

## Technical Notes

### MATLAB-to-Python Conversion
1. **Array ordering**: All critical `reshape()` calls use `order='F'` to match MATLAB column-major layout
2. **Index conventions**: US index is 185 in MATLAB (1-indexed), 184 in Python (0-indexed); multi-sector model filters 13 zero-trade countries, placing US at index 171
3. **Phi values**: Baseline uses `Phi = 1 + phi_tilde`; IO model uses `Phi = 0.5 + phi_tilde`
4. **Solver**: SciPy Levenberg-Marquardt matches MATLAB `fsolve` for all tables except Table 10 Cases 2 & 4

### Phase 2 Methodology
- **IO multipliers**: `M_k = 1 / (1 - (1 - 0.49) * import_share_k)` from OECD ICIO 2022 coefficient matrix
- **Pharma gravity reallocation**: `post_share_j ~ share_j * (1 + tariff_j)^(-2.3)` (Broda & Weinstein 2006)
- **Distributional incidence**: `burden_q = goods_share_q * GE_CPI / avg_goods_share` using BLS CEX 2023
- **GE envelope**: Sector modules use the IO-adjusted multi-sector GE result (matching Table 4 of the paper)

---

## Known Limitations

- Table 10 (Ossa zero-deficit framework) doesn't fully replicate in SciPy for 2 of 4 cases — a solver-precision issue, not a modeling error.
- `.streamlit/secrets.toml` (holds the Anthropic API key) is gitignored — anyone running this fresh needs to supply their own key.
- Several loose root-level files (presentation-build scripts, `tmp/`, `node_modules/`) are working artifacts from building presentation materials, not part of the core pipeline.

---

## References

1. Ignatenko, A., Macedoni, L., Lashkaripour, A., & Simonovska, I. (2025). *Making America Great Again? The Economic Impacts of Liberation Day Tariffs.* Working paper.
2. Dekle, R., Eaton, J., & Kortum, S. (2008). Global rebalancing with gravity. *IMF Staff Papers*, 55(3), 511-540.
3. Ossa, R. (2014). Trade wars and trade talks with data. *AER*, 104(12), 4104-46.
4. Caliendo, L., & Parro, F. (2015). Estimates of the trade and welfare effects of NAFTA. *REStud*, 82(1), 1-44.
5. Broda, C., & Weinstein, D. (2006). Globalization and the gains from variety. *QJE*, 121(2), 541-585.
6. Cavallo, A., et al. (2025). Tariff pass-through estimates. Working paper.

---

**Capstone Project -- Aadhithiya Radhakrishnan | April 2026**
