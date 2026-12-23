# Liberation Day Tariff Impact — Project Documentation

**Base paper:** Ignatenko, Macedoni, Lashkaripour & Simonovska (2025), *Making America Great Again? The Economic Impacts of Liberation Day Tariffs*
**Event modeled:** April 2, 2025 US "Liberation Day" tariff announcements
**Scope:** 194 countries, multiple tariff scenarios, 3 sector deep-dives, AI-powered dashboard with a live MCP server

---

## 1. What this project is

This is a capstone project that does three things, layered on top of each other:

1. **Replicates** a 2025 academic general-equilibrium (GE) trade paper in Python (the paper's own code was MATLAB/Stata).
2. **Extends** the paper's aggregate results into sector-level analyses (pharmaceuticals, retail/consumer prices, manufacturing) using additional real-world datasets the original paper didn't use.
3. **Productizes** the analysis into an interactive Streamlit dashboard, with an AI chat tab backed by a custom MCP (Model Context Protocol) server exposing the underlying data as callable tools — so both humans and AI agents can query the results.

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

## 2. Tech stack

| Layer | Technology |
|---|---|
| Economic model | Python 3.10+, NumPy, SciPy (Levenberg-Marquardt solver replicating MATLAB `fsolve`) |
| Data handling | pandas, openpyxl (Excel), NPZ (compressed NumPy) for cached model outputs |
| Dashboard | Streamlit + Plotly (dark theme, custom design system) |
| AI chat | Anthropic API (Claude), called via the `anthropic` Python SDK |
| Tool protocol | **MCP (Model Context Protocol)** via `FastMCP`, transport = stdio (server spawned as a subprocess) |
| Original replication targets | MATLAB (`run_all_matlab.m`), Stata (`run_all_stata.do`) — kept for cross-validation, Python is now the primary path |
| Large-file hosting | Hugging Face Hub auto-download (repo data exceeds what fits in git) |
| Deployment | Streamlit Cloud (has its own `requirements.txt`) |
| Report | LaTeX capstone report (`capstone_report/capstone_report.tex`) |

Python package list (`requirements.txt`): `streamlit`, `pandas`, `numpy`, `plotly`, `scipy`, `openpyxl`, `anthropic`, `httpx`, `fastmcp`, `mcp`, `huggingface_hub`.

---

## 3. The economic model (Phase 1 — replication)

A 194-country General Equilibrium model in the Caliendo–Parro tradition:

- **Inputs:** bilateral trade flows (CEPII / ITPD-E), USTR tariff schedule, OECD ICIO input-output tables, HTS-8 product-level tariffs (13,100 lines).
- **Solves for:** equilibrium prices and quantities under each tariff scenario.
- **Outputs per country per scenario:** welfare (%), trade deficit (%), exports/GDP (%), imports/GDP (%), employment (%), CPI (%), tariff revenue/GDP (%).

**Scenarios modeled** (single-sector baseline + multi-sector IO-adjusted version):
- USTR tariffs, no retaliation (baseline)
- USTR tariffs + lump-sum rebate
- Optimal US tariff
- USTR + reciprocal retaliation
- USTR + optimal retaliation
- Regional trade-war variants
- Deficit-framework variants (Dekle et al. fixed-deficit vs. Ossa zero-deficit)
- Custom flat-15% scenario (re-solved live via `dashboard/compute_15pct_scenario.py` / `ge_scenario_runner.py`)

**Replication accuracy vs. the original MATLAB paper:** exact match on Tables 1–3, 4, 8, 9; Table 10 exact for Dekle-style cases, documented numerical limitation for the Ossa zero-deficit cases (SciPy's solvers don't converge as well as MATLAB's `trust-region-dogleg` there); Table 11 within 0.2pp.

**Key model code** (`code_python/`):
- `utils/solver_utils.py` — GE solver core
- `utils/data_utils.py` — shared data loading (ICIO, pharma, Cavallo, HTS8)
- `analysis/main_baseline.py`, `sub_multisector_baseline.py`, `sub_multisector_io.py` — single- and multi-sector GE runs
- `analysis/main_regional.py`, `main_deficit.py` — regional and deficit-framework variants
- `analysis/generate_table_4.py`, `generate_table_11.py` — paper-table generators

Headline replicated result: USTR Liberation Day tariffs, no retaliation → US welfare **+0.60%**, US CPI **+7.09%**, imports/GDP **-22.6%** (matches paper's Table 4).

---

## 4. Sector deep-dives (Phase 2 — original extension)

These are analyses the original paper does *not* do — decomposing the aggregate GE result down to sector and household level using additional datasets.

### Pharmaceuticals (`sector_pharma.py`, `pharma1_*` scripts)
- **Data source:** USITC DataWeb import data (`data/Pharma1.xlsx`, HTS codes 3002/3003/3004) — this is the authoritative pharma source for this project (a separate `pharma_bilateral_trade.xlsx` UN Comtrade file exists but is **not** used, per prior project decision).
- 2024 US pharma imports: $210.8B; trade-weighted Liberation Day tariff: 21.28%.
- Findings: Ireland is the top single supplier (26% of 2024 imports, 20% tariff); supply base is not highly concentrated (HHI ≈ 1,047), but the top five countries supply 56.5% of imports; modeled drug-price pressure ranges +2.47% to +10.34% depending on route (production cost pass-through vs. import-dependence pass-through); implied import volume response ≈ -40% at elasticity 2.3; burden is regressive — the poorest income quintile bears ~7× the cost (as % of income) of the richest.

### Retail & consumer prices (`sector_retail.py`, `retail_consumer_deep_analysis.py`)
- **Data sources:** illustrative retail product prices (999 SKUs, 5 categories), Cavallo et al. daily price indices (US/Canada/Mexico/China), and — added later — official BLS CPI series through May 2026 for a "did the model's prediction actually happen?" reality check.
- Findings: burden is regressive (Q1 pays 8.40% of budget vs. Q5 at 5.94%, a 1.41× ratio); GE dampening factor ≈ 0.52× (actual modeled impact is roughly half the naive first-order pass-through estimate); Cavallo data shows US prices rising faster than Canada/Mexico post-Liberation Day.

### Manufacturing (`sector_manufacturing.py`, `manufacturing_deep_analysis.py`)
- **Data sources:** BEA gross output by NAICS (417 NAICS4 sectors, 2016–2021), BLS PPI (10 NAICS4 sectors), OECD ICIO input-output coefficients, HTS8 tariff shocks.
- Findings: total manufacturing gross output $6.32T (2021); manufacturing tariff exposure (trade-weighted) jumps sharply post-Liberation Day; manufacturing CPI contribution is the dominant share of the total CPI effect (~96%, ≈+6.8–7.1pp of the ~+7.1% total); IO multiplier effects amplify intermediate-import tariffs through supply chains. The tab was later rebuilt to lead with **measured** post-tariff data rather than only model predictions, after a "model vs. reality" comparison was added.

All Phase 2 output artifacts (LaTeX tables `Table_S1`–`Table_S6`, ~25 PNG/SVG figures, `.npz` result caches) live in `python_output/`.

---

## 5. Data sources

```
data/
├── base_data/                         194×194 bilateral trade matrix, USTR tariff schedule, country labels
├── ITPDS/                             International Trade & Production Database (194 countries × 4 sectors)
├── OECD_ICIO_SML_2016_2022/           OECD inter-country input-output tables
├── processed/icio_2022/               pre-processed IO coefficient matrices
├── processed/shocks/                  HTS8-derived tariff shocks
├── Pharma1.xlsx                       USITC pharma imports 2018–2025 (authoritative pharma source)
├── daily_price_indices_cavallo_etal.csv
├── retail_prices_illustrative.csv
├── us_tariff_schedule_2025_hts8.csv   13,100 HTS-8 product lines
└── code_and_release_data/301 model/   BEA gross output + BLS PPI by NAICS
```

`data/` is ~9 GB total — large files (sectoral tariffs 5.2GB, BACI trade data 348MB) aren't checked into git; they're either regenerated or auto-downloaded from Hugging Face Hub at runtime (`download_data.py`). See `DATA_README.md` for details.

---

## 6. The dashboard (`dashboard/app.py`, ~2,500 lines)

Streamlit + Plotly, dark theme, currently **6 tabs**:

| Tab | Content |
|---|---|
| Macro Overview | World welfare choropleth, country winners/losers, scenario comparison KPIs, deeper bilateral-trade-matrix analysis |
| Pharma Supply Chain | Import trends 2018–2025, supplier dependence & HHI, sourcing-shift simulation, quintile burden, supply-chain amplification analysis |
| Retail & Consumer Prices | Cavallo price indices, official BLS CPI through May 2026, category price increases, quintile burden |
| Manufacturing Exposure | NAICS gross output, tariff shocks by sector, PPI trends, measured-data-first "reality check" vs. model prediction |
| MCP Analyst | Claude chat where tool calls go over the live MCP protocol (subprocess, stdio) rather than direct Python import |
| Build Your Scenario | Full GE simulation engine — user sets custom tariff rates and the app re-solves the model live (`ge_scenario_runner.py`) |

Design system: background `#0f1117`, accent blue `#2563eb`, positive `#22d3a0`, negative `#f87171`, warning `#fbbf24`, font Inter.

Note: an earlier "AI Analyst" tab (direct in-process Python tool calls, no MCP) and a "Country Explorer" sidebar existed in earlier iterations but were removed — the dashboard was consolidated so **MCP Analyst** is now the only AI chat surface, and every AI tool call goes through the real MCP protocol.

---

## 7. MCP server (`mcp_server/server.py`, ~880 lines)

FastMCP server, stdio transport, spawned as a subprocess by the dashboard (or connectable from any MCP client, e.g. Claude Desktop).

**8 tools** currently exposed:

| Tool | Purpose |
|---|---|
| `get_welfare_results` | GE welfare/CPI/trade results by country + scenario |
| `get_scenario_comparison` | Pivot welfare across multiple countries × scenarios |
| `get_pharma_supplier_risk` | Pharma supplier HHI concentration and risk tiers |
| `get_quintile_burden` | Regressive tariff incidence by income quintile |
| `get_manufacturing_shock` | Sector tariff shocks and gross output by NAICS |
| `get_manufacturing_reality` | Measured (post-tariff, real-world) manufacturing data vs. model prediction |
| `get_retail_price_reality` | Measured BLS CPI series vs. model-predicted retail price impact |
| `run_tariff_scenario` | Live partial-equilibrium welfare approximation for custom tariff rates |

Every tool returns `{data: {...}, chart_spec: {...}}` — `chart_spec` is a ready-to-render Plotly figure dict, so both the dashboard and any external MCP client get a chart, not just numbers.

Run standalone: `python -m mcp_server.server`.

---

## 8. Progress / history

Chronological summary from git history (19 commits so far):

1. **Initial build** — dashboard + MCP server + AI analyst, 18 MCP tools, all tabs working.
2. **Manufacturing rebuild** — real manufacturing analysis, then a "model prediction vs. measured post-tariff data" reality-check pass; later simplified to lead with measured data and drop stale 2021-vintage sections.
3. **Macro tab deepened** — added bilateral trade matrix and scenario-scalar analysis.
4. **New tab: Build Your Own Scenario** — full live GE policy-simulation engine, later upgraded to "stakeholder-grade."
5. **Dashboard overhaul** — added Country Explorer + dynamic tab spotlights, removed a trade-negotiation tab (later Country Explorer itself was also removed).
6. **Retail tab rebuild** — switched to official BLS CPI data through May 2026 as the primary evidence, alongside new datasets.
7. **Sector tabs final redo** — top-5 "Liberation-Day-only" analyses per sector, verdicts, hero-section upgrades.
8. **Tab 4 supply-chain amplification analysis** — added a stakeholder-specific objective (yearly imports chart).
9. **Polish pass** — added the two "measured-data" MCP tools (`get_manufacturing_reality`, `get_retail_price_reality`).
10. **Cleanup (latest)** — untracked `secrets.toml` from git (security fix), removed the Country Explorer sidebar and the standalone AI Analyst tab, consolidating AI chat into the MCP-protocol-only "MCP Analyst" tab, and relabeled Tab 1 Chapter 2 to a question-framed "Did it work?" scorecard.

**Current state:** dashboard has 6 tabs, MCP server exposes 8 tools, the AI chat path is fully MCP-protocol-based (no more direct-import shortcut), and the retail/manufacturing tabs now foreground real measured post-tariff data next to the model's original prediction — i.e., the project has moved from "replicate + predict" toward "replicate, predict, and then check the prediction against what actually happened."

**Known limitations (documented, not hidden):**
- Table 10 (Ossa zero-deficit framework) doesn't fully replicate in SciPy for 2 of 4 cases — a solver-precision issue, not a modeling error.
- `secrets.toml` (holds the Anthropic API key) was previously tracked in git and has since been removed and gitignored — anyone running this fresh needs to supply their own key.
- Several loose root-level files (`build_docx_ooxml.ps1`, `presentation_plan_source.html`, `stuck_document.docx`, `tmp/`, `node_modules/`) are working artifacts from building presentation materials, not part of the core pipeline.

---

## 9. Running it

```bash
# Install
pip install -r requirements.txt

# Run the full Phase 1 + Phase 2 pipeline (GE model + sector analyses)
python run_all_python.py

# Launch the dashboard
streamlit run dashboard/app.py

# Run the MCP server standalone (e.g. to connect from Claude Desktop)
python -m mcp_server.server
```

`.streamlit/secrets.toml` needs `ANTHROPIC_API_KEY = "sk-ant-..."` for the MCP Analyst chat tab to work.

---

*Capstone project, built on top of Ignatenko, Macedoni, Lashkaripour & Simonovska (2025).*
