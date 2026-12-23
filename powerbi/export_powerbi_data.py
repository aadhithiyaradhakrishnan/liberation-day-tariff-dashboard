"""
Exports tidy CSVs for the Power BI dashboard from the project's computed
results (.npz caches + existing sector CSVs). Run once after regenerating
python_output/ via run_all_python.py.

Output: powerbi/data/*.csv
"""
import os
import numpy as np
import pandas as pd

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_NPZ = os.path.join(ROOT, "python_output")
OUT_CSV = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
os.makedirs(OUT_CSV, exist_ok=True)

METRICS = [
    "welfare_pct", "trade_deficit_pct", "exports_gdp_pct",
    "imports_gdp_pct", "employment_pct", "cpi_pct", "revenue_gdp_pct",
]

# Saved as fractions by the model; everything named *_pct is exported in percent.
FRACTION_METRICS = {"revenue_gdp_pct"}
UNRELIABLE_WELFARE_PCT = 20  # flag a country if welfare moves more than this in any scenario of a model


def metric_value(results, i, m_idx, scen_idx):
    value = float(results[i, m_idx, scen_idx])
    return value * 100 if METRICS[m_idx] in FRACTION_METRICS else value


BASELINE_SCENARIOS = {
    "USTR + No Retaliation": 0,
    "USTR + Lump-Sum Rebate": 7,
    "Optimal Tariff": 3,
    "USTR + Reciprocal Retaliation": 5,
    "USTR + Optimal Retaliation": 4,
}

IO_SCENARIOS = {
    "USTR + No Retaliation (IO-adjusted)": 0,
    "USTR + Reciprocal Retaliation (IO-adjusted)": 1,
}


def load_country_labels():
    cl = pd.read_csv(os.path.join(ROOT, "data", "base_data", "country_labels.csv"))
    return cl[["iso3", "CountryName"]].rename(columns={"CountryName": "country_name"})


def io_country_positions(n_total):
    """Positions (in country_labels.csv) of the countries kept by the IO model.

    sub_multisector_io.py drops countries that have an empty sector, so its rows
    must be labelled with the same filter, not with the first N names.
    """
    path = os.path.join(ROOT, "data", "ITPDS", "trade_ITPD.csv")
    trade = pd.read_csv(path, header=None).iloc[:, 3].values.reshape((n_total, n_total, 4), order="F")
    empty_sectors = np.sum(np.all(trade == 0, axis=0), axis=1)
    return np.where(empty_sectors != 1)[0]


def export_welfare_results():
    cl = load_country_labels()

    b = np.load(os.path.join(OUT_NPZ, "baseline_results.npz"), allow_pickle=True)
    results = b["results"]  # (194, 7, 9)
    n_countries = results.shape[0]
    cl_b = cl.iloc[:n_countries].reset_index(drop=True)

    rows = []
    for scen_name, scen_idx in BASELINE_SCENARIOS.items():
        for i in range(n_countries):
            row = {
                "iso3": cl_b.loc[i, "iso3"],
                "country_name": cl_b.loc[i, "country_name"],
                "scenario": scen_name,
                "model": "Single-Sector Baseline",
            }
            for m_idx, m_name in enumerate(METRICS):
                row[m_name] = metric_value(results, i, m_idx, scen_idx)
            rows.append(row)

    io = np.load(os.path.join(OUT_NPZ, "multisector_io_results.npz"), allow_pickle=True)
    results_io = io["results_multi"]  # (181, 7, 2)
    n_countries_io = results_io.shape[0]
    cl_io = cl.iloc[io_country_positions(len(cl))].reset_index(drop=True)
    assert len(cl_io) == n_countries_io, "IO country filter does not match the saved results"
    assert cl_io.loc[int(io["id_US"]), "iso3"] == "USA", "US is not where the IO results say it is"

    for scen_name, scen_idx in IO_SCENARIOS.items():
        for i in range(n_countries_io):
            row = {
                "iso3": cl_io.loc[i, "iso3"],
                "country_name": cl_io.loc[i, "country_name"],
                "scenario": scen_name,
                "model": "Multi-Sector IO-Adjusted",
            }
            for m_idx, m_name in enumerate(METRICS):
                row[m_name] = metric_value(results_io, i, m_idx, scen_idx)
            rows.append(row)

    df = pd.DataFrame(rows)
    worst = df["welfare_pct"].abs().groupby([df["iso3"], df["model"]]).transform("max")
    df["reliability"] = np.where(worst > UNRELIABLE_WELFARE_PCT, "Unreliable", "OK")
    out_path = os.path.join(OUT_CSV, "welfare_results.csv")
    df.to_csv(out_path, index=False)
    print(f"welfare_results.csv: {len(df)} rows -> {out_path}")


def export_scenario_summary():
    """One row per scenario: headline US welfare/CPI/imports figures."""
    cl = load_country_labels()
    b = np.load(os.path.join(OUT_NPZ, "baseline_results.npz"), allow_pickle=True)
    results = b["results"]
    id_us = int(b["id_US"])

    rows = []
    for scen_name, scen_idx in BASELINE_SCENARIOS.items():
        rows.append({
            "scenario": scen_name,
            "model": "Single-Sector Baseline",
            "us_welfare_pct": float(results[id_us, 0, scen_idx]),
            "us_cpi_pct": float(results[id_us, 5, scen_idx]),
            "us_imports_gdp_pct": float(results[id_us, 3, scen_idx]),
            "us_employment_pct": float(results[id_us, 4, scen_idx]),
            "us_revenue_gdp_pct": metric_value(results, id_us, 6, scen_idx),
        })

    io = np.load(os.path.join(OUT_NPZ, "multisector_io_results.npz"), allow_pickle=True)
    results_io = io["results_multi"]
    id_us_io = int(io["id_US"])
    for scen_name, scen_idx in IO_SCENARIOS.items():
        rows.append({
            "scenario": scen_name,
            "model": "Multi-Sector IO-Adjusted",
            "us_welfare_pct": float(results_io[id_us_io, 0, scen_idx]),
            "us_cpi_pct": float(results_io[id_us_io, 5, scen_idx]),
            "us_imports_gdp_pct": float(results_io[id_us_io, 3, scen_idx]),
            "us_employment_pct": float(results_io[id_us_io, 4, scen_idx]),
            "us_revenue_gdp_pct": metric_value(results_io, id_us_io, 6, scen_idx),
        })

    df = pd.DataFrame(rows)
    out_path = os.path.join(OUT_CSV, "scenario_summary.csv")
    df.to_csv(out_path, index=False)
    print(f"scenario_summary.csv: {len(df)} rows -> {out_path}")


def pharma_kpis(io_multiplier):
    """Pharma KPIs from the USITC data (Pharma1.xlsx, HTS 3002-3004, 2024).

    sector_pharma_results.npz is built from the older pharma_bilateral_trade
    file, which this project does not use, so only its IO multiplier is taken.
    """
    df = pd.read_csv(os.path.join(OUT_NPZ, "pharma1_country_exposure_2024.csv"))
    value = df["import_value_usd"]
    matched = df["tariff_pct"].notna()
    tariff = (value * df["tariff_pct"])[matched].sum() / value[matched].sum()
    pass_through, elasticity = 0.88, 2.3  # same as pharma1_analysis.js
    input_share, import_dependence = 0.1236, 0.5174
    kpis = {
        "Trade-weighted effective tariff (%)": tariff,
        "IO multiplier": io_multiplier,
        "Price pressure, input-cost route (%)": tariff * input_share * pass_through * io_multiplier,
        "Price pressure, import route (%)": tariff * import_dependence * pass_through * io_multiplier,
        "Import volume change, no retal (%)": -elasticity * tariff / (1 + tariff / 100),
        "HHI pre-tariff": ((value / value.sum() * 100) ** 2).sum(),
        "HHI post-tariff": (df["post_tariff_share_pct"] ** 2).sum(),
        "Number of suppliers": float((value > 0).sum()),
    }
    return [{"sector": "Pharma", "metric": k, "value": v} for k, v in kpis.items()]


def export_sector_summary():
    """Single-row-per-sector KPI table (manufacturing / pharma / retail scalars)."""
    mfg = np.load(os.path.join(OUT_NPZ, "sector_manufacturing_results.npz"), allow_pickle=True)
    mfg_naics = np.load(os.path.join(OUT_NPZ, "sector_manufacturing_naics.npz"), allow_pickle=True)
    pharma = np.load(os.path.join(OUT_NPZ, "sector_pharma_results.npz"), allow_pickle=True)
    retail = np.load(os.path.join(OUT_NPZ, "sector_retail_results.npz"), allow_pickle=True)

    def s(npz, key, scale=1):
        try:
            return float(npz[key]) * scale
        except Exception:
            return None

    rows = [
        {"sector": "Manufacturing", "metric": "Trade-weighted avg tariff (%)", "value": s(mfg, "tau_mfg_avg", 100)},
        {"sector": "Manufacturing", "metric": "Import penetration (%)", "value": s(mfg, "import_penetration_mfg", 100)},
        {"sector": "Manufacturing", "metric": "CPI contribution (pp)", "value": s(mfg, "cpi_mfg_contribution")},
        {"sector": "Manufacturing", "metric": "IO multiplier", "value": s(mfg, "io_mult_mfg")},
        {"sector": "Manufacturing", "metric": "Total gross output ($T)", "value": s(mfg_naics, "total_mfg_go", 1e-6)},
        {"sector": "Manufacturing", "metric": "NAICS sectors covered", "value": s(mfg_naics, "n_naics_sectors")},

        *pharma_kpis(s(pharma, "io_multiplier")),

        {"sector": "Retail", "metric": "GE CPI, no retaliation (%)", "value": s(retail, "ge_cpi_noretal")},
        {"sector": "Retail", "metric": "GE CPI, with retaliation (%)", "value": s(retail, "ge_cpi_retal")},
        {"sector": "Retail", "metric": "First-order (naive) CPI (%)", "value": s(retail, "first_order_cpi")},
        {"sector": "Retail", "metric": "GE dampening factor", "value": s(retail, "ge_amplification")},
        {"sector": "Retail", "metric": "Regressivity ratio (Q1/Q5)", "value": s(retail, "regress_ratio")},
        {"sector": "Retail", "metric": "Cavallo US price chg, 90d (%)", "value": s(retail, "cavallo_usa_90d", 100)},
        {"sector": "Retail", "metric": "Cavallo China price chg, 90d (%)", "value": s(retail, "cavallo_china_90d", 100)},
    ]

    df = pd.DataFrame(rows).dropna(subset=["value"])
    out_path = os.path.join(OUT_CSV, "sector_summary.csv")
    df.to_csv(out_path, index=False)
    print(f"sector_summary.csv: {len(df)} rows -> {out_path}")


def export_retail_quintiles():
    retail = np.load(os.path.join(OUT_NPZ, "sector_retail_results.npz"), allow_pickle=True)
    q_noretal = retail["quintile_incidence_noretal"]
    q_retal = retail["quintile_incidence_retal"]
    labels = ["Q1 (Lowest 20%)", "Q2", "Q3 (Middle)", "Q4", "Q5 (Highest 20%)"]

    rows = []
    for i, label in enumerate(labels):
        rows.append({
            "quintile": label,
            "burden_pct_budget_noretal": float(q_noretal[i]) if i < len(q_noretal) else None,
            "burden_pct_budget_retal": float(q_retal[i]) if i < len(q_retal) else None,
        })
    df = pd.DataFrame(rows)
    out_path = os.path.join(OUT_CSV, "retail_quintile_burden.csv")
    df.to_csv(out_path, index=False)
    print(f"retail_quintile_burden.csv: {len(df)} rows -> {out_path}")


def copy_pharma_csvs():
    import shutil
    for fname in [
        "pharma1_country_exposure_2024.csv",
        "pharma1_objective1_dependence_2025.csv",
        "pharma1_objective3_consumer_burden_2025.csv",
        "pharma1_supply_chain_risk_2024.csv",
    ]:
        src = os.path.join(OUT_NPZ, fname)
        if os.path.exists(src):
            dst = os.path.join(OUT_CSV, fname)
            shutil.copy(src, dst)
            print(f"copied {fname}")


if __name__ == "__main__":
    export_welfare_results()
    export_scenario_summary()
    export_sector_summary()
    export_retail_quintiles()
    copy_pharma_csvs()
    print("\nDone. CSVs written to", OUT_CSV)
