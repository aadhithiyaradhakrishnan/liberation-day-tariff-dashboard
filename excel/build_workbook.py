"""
Builds excel/Liberation_Day_Tariff_Workbook.xlsx from the project's saved results.

Needs Windows + desktop Excel 365 (it creates a real Power Query, PivotTables,
XLOOKUPs and charts through Excel itself), plus pandas, numpy, openpyxl, pywin32.
Run:  python excel/build_workbook.py [output.xlsx]
"""
import json
import os
import sys
import warnings

import numpy as np
import pandas as pd
import pythoncom
import win32com.client

warnings.filterwarnings("ignore", message="Workbook contains no default style")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else os.path.join(
    ROOT, "excel", "Liberation_Day_Tariff_Workbook.xlsx")
P = lambda *a: os.path.join(ROOT, *a)
MISSING = pythoncom.Missing
MONTHS = ["January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December"]

# ---------------------------------------------------------------- source data
labels = pd.read_csv(P("data", "base_data", "country_labels.csv"))
N, US = len(labels), int(np.where(labels.iso3 == "USA")[0][0])
announced = pd.read_csv(P("data", "base_data", "tariffs.csv")).applied_tariff.values
trade = pd.read_csv(P("data", "base_data", "trade_cepii.csv")).apply(
    pd.to_numeric, errors="coerce").fillna(0).values
us_imports = trade[:, US].copy()
us_imports[US] = 0  # thousand USD

base = np.load(P("python_output", "baseline_results.npz"))
io = np.load(P("python_output", "multisector_io_results.npz"))
assert int(base["id_US"]) == US

# The IO model drops countries with an empty sector (see sub_multisector_io.py),
# so its rows must be labelled with the SAME filter, not the first 181 names.
itpd = pd.read_csv(P("data", "ITPDS", "trade_ITPD.csv"), header=None)[3].values.reshape((N, N, 4), order="F")
io_idx = np.where((itpd == 0).all(axis=0).sum(axis=1) != 1)[0]
assert len(io_idx) == io["results_multi"].shape[0]
assert int(np.where(io_idx == US)[0][0]) == int(io["id_US"])

SINGLE, MULTI = "Single-sector", "Multi-sector IO"
SCEN = [("USTR tariffs, no retaliation", SINGLE, 0), ("USTR tariffs + rebate", SINGLE, 7),
        ("Optimal US tariff", SINGLE, 3), ("USTR + reciprocal retaliation", SINGLE, 5),
        ("USTR + optimal retaliation", SINGLE, 4),
        ("USTR tariffs, no retaliation (IO)", MULTI, 0),
        ("USTR + reciprocal retaliation (IO)", MULTI, 1)]
METRICS = ["Welfare", "CPI", "Imports/GDP", "Exports/GDP", "Trade deficit", "Employment", "Tariff revenue/GDP"]
MCOL = [0, 5, 3, 2, 1, 4, 6]  # column of each metric in the saved arrays
results = []
for name, model, k in SCEN:
    arr, idx = (base["results"], range(N)) if model == SINGLE else (io["results_multi"], io_idx)
    for row, c in enumerate(idx):
        vals = [float(arr[row, m, k]) / (1 if m == 6 else 100) for m in MCOL]  # store as fractions
        results.append([None, name, model, labels.iso3[c], labels.CountryName[c], *vals, None, None, None])

NAMES = {39: "Plastics", 72: "Iron & steel", 73: "Steel articles", 84: "Machinery",
         85: "Electronics", 87: "Vehicles", 94: "Furniture", 95: "Toys & sports"}


def usitc(sheet):
    d = pd.read_excel(P("data", "USITC_Mfg_Imports_Monthly_2022_2025.xlsx"), sheet_name=sheet, header=2)
    d = d[pd.to_numeric(d["HTS Number"], errors="coerce").notna()]
    return [[int(r["HTS Number"]), NAMES[int(r["HTS Number"])], int(r["Year"]), *[float(r[m]) for m in MONTHS]]
            for _, r in d.iterrows()]


CPI = [("CUSR0000SA0", "All items", "Headline"), ("CUSR0000SAA", "Apparel", "Tariff-exposed goods"),
       ("CUSR0000SAH3", "Household furnishings", "Tariff-exposed goods"),
       ("CUSR0000SEEE01", "Computers & peripherals", "Tariff-exposed goods"),
       ("CUSR0000SAF11", "Food at home", "Tariff-exposed goods"),
       ("CUSR0000SETA01", "New vehicles", "Tariff-exposed goods"),
       ("CUSR0000SETA02", "Used cars & trucks", "Tariff-exposed goods"),
       ("CUSR0000SAM2", "Medical care services", "Services (comparison)"),
       ("CUSR0000SAS4", "Transportation services", "Services (comparison)"),
       ("CUSR0000SERA02", "Cable & streaming TV", "Services (comparison)")]
with open(P("data", "BLS_Retail_CPI_Monthly_2022_2026.json"), encoding="utf-8") as f:
    raw = {s["seriesID"]: s["data"] for s in json.load(f)["Results"]["series"]}
cpi = pd.DataFrame({n: {pd.Timestamp(int(p["year"]), int(p["period"][1:]), 1):
                        (float(p["value"]) if p["value"] != "-" else np.nan) for p in raw[s]}
                    for s, n, _ in CPI}).sort_index()
serial = lambda d: (d - pd.Timestamp(1899, 12, 30)).days
cpi_rows = [[serial(d), *[None if pd.isna(v) else float(v) for v in r]] for d, r in zip(cpi.index, cpi.values)]

pharma = pd.read_csv(P("python_output", "pharma1_country_exposure_2024.csv"))
pharma_rows = [[r.iso3 if isinstance(r.iso3, str) else None, r.country, float(r.import_value_usd), None, None]
               for r in pharma.itertuples()]
retail = np.load(P("python_output", "sector_retail_results.npz"))

# ---------------------------------------------------------------- excel helpers
rgb = lambda h: int(h[4:6] + h[2:4] + h[0:2], 16)
NAVY, BLUE, TEAL, AMBER, RED, GREY = (rgb(x) for x in ("1F3A5F", "2F6DB5", "2A9D8F", "E9A23B", "C8553D", "6B7280"))
LIGHT, INPUT, WHITE = rgb("EAF0F7"), rgb("FFF7CC"), rgb("FFFFFF")
PCT, PCT2, BN, IDX = '0.0%;-0.0%;0.0%', '0.00%;-0.00%;0.00%', '#,##0.0', '0.0'

xl = win32com.client.DispatchEx("Excel.Application")
xl.Visible, xl.DisplayAlerts = False, False
try:
    wb = xl.Workbooks.Add()
    xl.Calculation, xl.ScreenUpdating = -4135, False  # manual while building
    wb.Styles("Normal").Font.Name, wb.Styles("Normal").Font.Size = "Arial", 10
    TABS = ["Summary", "Scenario Explorer", "Tariff What-If", "Predicted vs Actual", "Sector View",
            "Household Burden", "Pivots", "Model_Results", "Tariffs_Trade", "Imports_Tidy", "USITC_Raw",
            "BLS_CPI", "Pharma_Data", "Notes & Checks"]
    while wb.Worksheets.Count < len(TABS):
        wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    S = {}
    for i, t in enumerate(TABS, 1):
        S[t] = ws = wb.Worksheets(i)
        ws.Name = t
        ws.Tab.Color = NAVY if i <= 7 else (GREY if i < len(TABS) else TEAL)
        ws.Activate()
        xl.ActiveWindow.DisplayGridlines = False

    def put(ws, a, v, fmt=None, bold=None, color=None, fill=None, size=None, wrap=None, italic=None, align=None):
        r = ws.Range(a)
        if isinstance(v, str) and v.startswith("="):
            r.Formula2 = v
        elif v is not None:
            r.Value = v
        if fmt: r.NumberFormat = fmt
        if bold is not None: r.Font.Bold = bold
        if color is not None: r.Font.Color = color
        if fill is not None: r.Interior.Color = fill
        if size: r.Font.Size = size
        if wrap: r.WrapText, r.VerticalAlignment = True, -4160
        if italic: r.Font.Italic = True
        if align: r.HorizontalAlignment = {"r": -4152, "c": -4108, "l": -4131}[align]
        return r

    def title(ws, text, sub, widths):
        for c, w in widths.items():
            ws.Columns(c).ColumnWidth = w
        put(ws, "B2", text, bold=True, size=16, color=NAVY)
        put(ws, "B3", sub, color=GREY)

    def header(ws, a, vals, height=30):
        r = ws.Range(a)
        r.Value = (tuple(vals),)
        r.Font.Bold, r.Font.Color, r.Interior.Color = True, WHITE, NAVY
        r.WrapText, r.VerticalAlignment, r.RowHeight = True, -4108, height
        r.HorizontalAlignment = -4108
        r.Cells(1, 1).HorizontalAlignment = -4131

    def rule(ws, a):
        for edge in (9, 12):
            b = ws.Range(a).Borders(edge)
            b.LineStyle, b.Color = 1, rgb("D5DCE5")

    def section(ws, a, text):
        put(ws, a, text, bold=True, size=12, color=NAVY)

    def note(ws, a, text, h):
        r = ws.Range(a)
        r.Merge()
        r.Cells(1, 1).Value = text
        r.WrapText, r.VerticalAlignment, r.Font.Color, r.RowHeight = True, -4160, GREY, h

    def table(ws, top, cols, rows, name, fmts, widths):
        n = len(cols)
        rng = ws.Range(ws.Cells(top, 1), ws.Cells(top + len(rows), n))
        rng.Value = tuple(tuple(r) for r in [cols, *rows])
        lo = ws.ListObjects.Add(1, rng, MISSING, 1)
        lo.Name, lo.TableStyle = name, "TableStyleLight9"
        for c, fm in fmts.items():
            lo.ListColumns(c).DataBodyRange.NumberFormat = fm
        for i, w in enumerate(widths, 1):
            ws.Columns(i).ColumnWidth = w
        lo.HeaderRowRange.WrapText = True
        return lo

    def data_title(ws, text, sub):
        put(ws, "A1", text, bold=True, size=14, color=NAVY)
        put(ws, "A2", sub, color=GREY)

    def freeze(ws, cell):
        ws.Activate()
        ws.Range(cell).Select()
        xl.ActiveWindow.FreezePanes = True

    def dropdown(ws, a, src):
        r = put(ws, a, None, fill=INPUT, color=rgb("0000FF"), bold=True)
        r.Validation.Delete()
        r.Validation.Add(3, 1, 1, src)

    def chart(ws, kind, a, ttl, cats, series, fmt="0%", labels_fmt=None, reverse=False, legend=None):
        box = ws.Range(a)
        ch = ws.Shapes.AddChart2(-1, kind, box.Left, box.Top, box.Width, box.Height).Chart
        while ch.SeriesCollection().Count:
            ch.SeriesCollection(1).Delete()
        for nm, vals, col in series:
            s = ch.SeriesCollection().NewSeries()
            s.Name, s.Values, s.XValues = nm, ws.Range(vals), ws.Range(cats)
            s.Format.Fill.ForeColor.RGB = col
            if labels_fmt:
                s.HasDataLabels = True
                s.DataLabels().NumberFormat = labels_fmt
                s.DataLabels().Font.Size = 9
        ch.HasTitle = True
        ch.ChartTitle.Text = ttl
        ch.ChartTitle.Font.Size, ch.ChartTitle.Font.Bold = 12, True
        ch.HasLegend = len(series) > 1 if legend is None else legend
        if ch.HasLegend: ch.Legend.Position = -4107
        ch.ChartGroups(1).GapWidth = 60
        ch.Axes(2).TickLabels.NumberFormat = fmt
        ch.Axes(2).MajorGridlines.Format.Line.ForeColor.RGB = rgb("E5E7EB")
        ch.Axes(1).TickLabelPosition = -4134  # low: keep names clear of negative bars
        if reverse: ch.Axes(1).ReversePlotOrder = True
        return ch

    # ------------------------------------------------------------ data tabs
    ws = S["Tariffs_Trade"]
    data_title(ws, "US tariff rates and imports by partner",
               "Announced rates: project tariffs.csv. Imports: CEPII bilateral trade file (goods). The model applies a 10% minimum to every partner.")
    table(ws, 4, ["ISO3", "Country", "Announced tariff", "Model tariff", "US imports ($bn)", "Import share"],
          [[labels.iso3[i], labels.CountryName[i], float(announced[i]), None, float(us_imports[i]) / 1e6, None] for i in range(N)],
          "tblTariff", {3: "0%", 4: "0%", 5: "#,##0.00", 6: PCT2}, [9, 30, 13, 13, 14, 13])
    lo = ws.ListObjects("tblTariff")
    lo.ListColumns(4).DataBodyRange.Formula2 = '=IF([@ISO3]="USA",0,MAX(10%,[@[Announced tariff]]))'
    lo.ListColumns(6).DataBodyRange.Formula2 = "=[@[US imports ($bn)]]/SUM([US imports ($bn)])"
    freeze(ws, "C5")

    ws = S["Model_Results"]
    data_title(ws, "Model results by country and scenario",
               "Solved in Python (194-country trade model); % changes from the pre-tariff baseline. The IO model covers 181 countries.")
    lo = table(ws, 4, ["Key", "Scenario", "Model", "ISO3", "Country", *METRICS, "US tariff on country", "Tariff band", "Reliability"],
               results, "tblResults", {**{c: PCT2 for c in range(6, 13)}, 13: "0%"},
               [16, 34, 16, 8, 28, 11, 11, 13, 13, 13, 13, 13, 12, 14, 13])
    lo.ListColumns(1).DataBodyRange.Formula2 = '=[@Scenario]&"|"&[@Country]'
    lo.ListColumns(13).DataBodyRange.Formula2 = "=XLOOKUP([@ISO3],tblTariff[ISO3],tblTariff[Model tariff])"
    lo.ListColumns(14).DataBodyRange.Formula2 = (
        '=IF([@ISO3]="USA","United States",IF([@[US tariff on country]]<=10%,"10%",'
        'IF([@[US tariff on country]]<=20%,"11-20%",IF([@[US tariff on country]]<=30%,"21-30%","Over 30%"))))')
    # A country is flagged for a whole model if its welfare moves more than 20% in any scenario
    lo.ListColumns(15).DataBodyRange.Formula2 = (
        '=IF(MAX(MAXIFS([Welfare],[ISO3],[@ISO3],[Model],[@Model]),-MINIFS([Welfare],[ISO3],[@ISO3],[Model],[@Model]))>20%,"Unreliable","OK")')
    freeze(ws, "F5")

    ws = S["USITC_Raw"]
    data_title(ws, "US imports and duties by HTS chapter (raw, US$)",
               "USITC DataWeb, imports for consumption, 8 manufacturing chapters, downloaded July 2026. Power Query reshapes both tables into Imports_Tidy.")
    for top, nm, sh in ((4, "tblImportsRaw", "Customs Value"), (39, "tblDutiesRaw", "Calculated Duties")):
        table(ws, top, ["Chapter", "Product", "Year", *MONTHS], usitc(sh), nm,
              {c: "#,##0" for c in range(4, 16)}, [9, 16, 8, *[16] * 12])
    freeze(ws, "D4")

    ws = S["BLS_CPI"]
    data_title(ws, "Consumer price indexes (BLS, seasonally adjusted)",
               "October 2025 is blank because BLS did not publish it (lapse in appropriations).")
    table(ws, 4, ["Month", *[n for _, n, _ in CPI]], cpi_rows, "tblCPI",
          {1: "mmm yyyy", **{c: "0.000" for c in range(2, 12)}}, [12, *[15] * 10])
    freeze(ws, "B5")

    ws = S["Pharma_Data"]
    data_title(ws, "US pharmaceutical imports by supplier, 2024",
               "USITC DataWeb, HTS 3002-3004, via pharma1_country_exposure_2024.csv. Tariff joined by ISO3 with XLOOKUP.")
    lo = table(ws, 4, ["ISO3", "Country", "Imports ($)", "Model tariff", "Import share"], pharma_rows, "tblPharma",
               {3: "#,##0", 4: "0%", 5: PCT2}, [9, 30, 18, 13, 13])
    lo.ListColumns(4).DataBodyRange.Formula2 = '=XLOOKUP([@ISO3],tblTariff[ISO3],tblTariff[Model tariff],"No match")'
    lo.ListColumns(5).DataBodyRange.Formula2 = "=[@[Imports ($)]]/SUM([Imports ($)])"
    freeze(ws, "C5")

    # Power Query: unpivot both raw tables and merge them (source is this workbook, so no file paths)
    mlist = ", ".join(f'"{m}"' for m in MONTHS)
    M = f'''let
    MonthNames = {{{mlist}}},
    Unpivot = (tableName as text, valueName as text) as table =>
        let
            Source = Excel.CurrentWorkbook(){{[Name = tableName]}}[Content],
            Long = Table.UnpivotOtherColumns(Source, {{"Chapter", "Product", "Year"}}, "Month", valueName)
        in
            Long,
    Imports = Unpivot("tblImportsRaw", "Imports ($)"),
    Duties = Unpivot("tblDutiesRaw", "Duties ($)"),
    Merged = Table.NestedJoin(Imports, {{"Chapter", "Year", "Month"}}, Duties, {{"Chapter", "Year", "Month"}}, "D", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "D", {{"Duties ($)"}}),
    AddDate = Table.AddColumn(Expanded, "Date", each #date(Number.From([Year]), List.PositionOf(MonthNames, [Month]) + 1, 1), type date),
    Typed = Table.TransformColumnTypes(AddDate, {{{{"Chapter", Int64.Type}}, {{"Year", Int64.Type}}, {{"Product", type text}}, {{"Imports ($)", type number}}, {{"Duties ($)", type number}}}}),
    Ordered = Table.SelectColumns(Typed, {{"Date", "Year", "Chapter", "Product", "Imports ($)", "Duties ($)"}}),
    Sorted = Table.Sort(Ordered, {{{{"Chapter", Order.Ascending}}, {{"Date", Order.Ascending}}}})
in
    Sorted'''
    wb.Queries.Add("Imports_Tidy", M, "Unpivots monthly USITC imports and duties, then merges them")
    ws = S["Imports_Tidy"]
    data_title(ws, "Monthly imports and duties (Power Query output)",
               "Do not type here. To update: change USITC_Raw, then Data > Refresh All. Steps: Data > Queries & Connections.")
    lo = ws.ListObjects.Add(0, 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Imports_Tidy;Extended Properties=""',
                            False, 0, ws.Range("A4"))
    lo.QueryTable.CommandType, lo.QueryTable.CommandText = 2, "SELECT * FROM [Imports_Tidy]"
    lo.QueryTable.AdjustColumnWidth = False
    lo.QueryTable.Refresh(False)
    lo.Name, lo.TableStyle = "tblImports", "TableStyleLight9"
    assert lo.ListRows.Count == 8 * 48, lo.ListRows.Count
    for c, fm in ((1, "mmm yyyy"), (5, "#,##0"), (6, "#,##0")):
        lo.ListColumns(c).DataBodyRange.NumberFormat = fm
    for c, w in zip("ABCDEF", (12, 8, 10, 18, 18, 18)):
        ws.Columns(c).ColumnWidth = w
    freeze(ws, "A5")

    # ------------------------------------------------------------ summary table (feeds the scenario list)
    ws = S["Summary"]
    title(ws, "Liberation Day tariffs: what the model predicted and what happened",
          "MS capstone workbook. Predictions come from a 194-country trade model solved in Python; actuals come from USITC and BLS.",
          {"A": 2, "B": 36, "C": 17, "D": 15, "E": 15, "F": 15, "G": 15, "H": 15, "I": 2})
    section(ws, "B11", "United States: results by scenario")
    header(ws, "B12:H12", ["Scenario", "Model", "Welfare", "Consumer prices", "Imports/GDP", "Employment", "Tariff revenue/GDP"])
    for i, (n, m, _) in enumerate(SCEN):
        r = 13 + i
        put(ws, f"B{r}", n), put(ws, f"C{r}", m)
        for c, met in zip("DEFGH", ["Welfare", "CPI", "Imports/GDP", "Employment", "Tariff revenue/GDP"]):
            put(ws, f"{c}{r}", f'=XLOOKUP($B{r}&"|United States",tblResults[Key],tblResults[{met}])', fmt=PCT2 if c in "DG" else PCT)
    rule(ws, "B13:H19")
    wb.Names.Add("ScenarioList", "=Summary!$B$13:$B$19")
    wb.Names.Add("CountryList", "=tblTariff[Country]")

    # ------------------------------------------------------------ scenario explorer
    ws = S["Scenario Explorer"]
    title(ws, "Scenario Explorer", "Pick a country and two scenarios in the yellow cells. Everything below updates.",
          {"A": 2, "B": 26, "C": 34, "D": 34, "E": 16, "F": 3, "G": 26, "H": 12, "I": 3, "J": 26, "K": 12})
    for r, l, v, src in ((5, "Country", "United States", "=CountryList"), (6, "Scenario A", SCEN[5][0], "=ScenarioList"),
                         (7, "Scenario B", SCEN[6][0], "=ScenarioList")):
        put(ws, f"B{r}", l, bold=True)
        dropdown(ws, f"C{r}", src)
        ws.Range(f"C{r}").Value = v
    put(ws, "D5", '=IF(C5="United States","",  "US tariff on this country: "&TEXT(XLOOKUP(C5,tblTariff[Country],tblTariff[Model tariff]),"0%"))', color=GREY)
    put(ws, "D6", '=IF(COUNTIFS(tblResults[Country],C5,tblResults[Scenario],C6,tblResults[Reliability],"Unreliable")+COUNTIFS(tblResults[Country],C5,tblResults[Scenario],C7,tblResults[Reliability],"Unreliable")>0,"Unreliable result for this country: see Notes","")', color=RED, bold=True)
    header(ws, "B9:E9", ["% change from baseline", "Scenario A", "Scenario B", "B minus A (pp)"])
    for i, met in enumerate(METRICS):
        r = 10 + i
        put(ws, f"B{r}", met if met != "CPI" else "Consumer prices (CPI)")
        for c, s in (("C", "$C$6"), ("D", "$C$7")):
            put(ws, f"{c}{r}", f'=XLOOKUP({s}&"|"&$C$5,tblResults[Key],tblResults[{met}],"Not in this model")', fmt=PCT2, align="r")
        put(ws, f"E{r}", f'=IFERROR((D{r}-C{r})*100,"n/a")', fmt='+0.00;-0.00;0.00', align="r")
    rule(ws, "B10:E16")
    note(ws, "B17:E19", "Tariff revenue/GDP is a level (share of GDP), not a change. The IO scenarios leave out 13 economies with missing sector data. "
         "Rankings skip results flagged Unreliable in Model_Results.", 13)
    for c1, c2, lab, order in (("G", "H", "10 biggest gains, scenario A", 14), ("J", "K", "10 biggest losses, scenario A", 15)):
        header(ws, f"{c1}9:{c2}9", [lab, "Welfare"])
        for r in range(10, 20):
            put(ws, f"{c2}{r}", f'=AGGREGATE({order},6,tblResults[Welfare]/((tblResults[Scenario]=$C$6)*(tblResults[Reliability]="OK")),{r - 9})')
            put(ws, f"{c1}{r}", f"=XLOOKUP(1,(tblResults[Scenario]=$C$6)*(tblResults[Welfare]={c2}{r}),tblResults[Country])")
        ws.Range(f"{c2}10:{c2}19").NumberFormat = PCT2
        rule(ws, f"{c1}10:{c2}19")
    chart(ws, 57, "B21:E40", "Selected country: scenario A vs scenario B", "B10:B15",
          [("Scenario A", "C10:C15", BLUE), ("Scenario B", "D10:D15", AMBER)], labels_fmt="0.0%", reverse=True)
    chart(ws, 57, "G21:K40", "Biggest welfare losses, scenario A", "J10:J19", [("Welfare", "K10:K19", RED)], labels_fmt="0.0%", reverse=True)

    # ------------------------------------------------------------ what-if
    ws = S["Tariff What-If"]
    title(ws, "Tariff What-If", "Type a new tariff in the yellow column (for example 30%). Leave it blank to keep the announced rate.",
          {"A": 2, "B": 26, "C": 15, "D": 13, "E": 14, "F": 15, "G": 13, "H": 16, "I": 16})
    header(ws, "B5:E5", ["Result", "Announced", "Your scenario", "Change"])
    put(ws, "B9", "Share of tariff passed to import buyers", bold=True)
    put(ws, "D9", 1, fmt="0%", fill=INPUT, color=rgb("0000FF"), bold=True)
    put(ws, "E9", "Assumption: 100% means import buyers pay the whole tariff.", color=GREY)
    header(ws, "B11:I11", ["Partner (top 20 by US imports)", "US imports ($bn)", "Import share", "Announced tariff", "Your tariff", "Rate used",
                           "Announced duty ($bn)", "Your duty ($bn)"])
    order = np.argsort(-us_imports)[:20]
    for i, c in enumerate(order):
        r = 12 + i
        put(ws, f"B{r}", labels.CountryName[c])
        put(ws, f"C{r}", f"=XLOOKUP(B{r},tblTariff[Country],tblTariff[US imports ($bn)])", fmt=BN)
        put(ws, f"E{r}", f"=XLOOKUP(B{r},tblTariff[Country],tblTariff[Model tariff])", fmt=PCT)
    put(ws, "B32", "All other partners")
    put(ws, "C32", "=SUM(tblTariff[US imports ($bn)])-SUM(C12:C31)", fmt=BN)
    put(ws, "E32", "=(SUMPRODUCT(tblTariff[US imports ($bn)],tblTariff[Model tariff])-SUMPRODUCT(C12:C31,E12:E31))/C32", fmt=PCT)
    for r in range(12, 33):
        put(ws, f"D{r}", f"=C{r}/$C$33", fmt=PCT)
        put(ws, f"F{r}", None, fmt=PCT, fill=INPUT, color=rgb("0000FF"))
        put(ws, f"G{r}", f"=IF(ISNUMBER(F{r}),F{r},E{r})", fmt=PCT)
        put(ws, f"H{r}", f"=C{r}*E{r}", fmt=BN), put(ws, f"I{r}", f"=C{r}*G{r}", fmt=BN)
    v = ws.Range("F12:F32").Validation
    v.Delete()
    v.Add(2, 1, 1, "0", "5")
    v.ErrorMessage = "Enter a tariff as a percentage, for example 30%."
    put(ws, "B33", "Total")
    for c in "CHI":
        put(ws, f"{c}33", f"=SUM({c}12:{c}32)", fmt=BN)
    put(ws, "D33", "=SUM(D12:D32)", fmt=PCT)
    ws.Range("B33:I33").Font.Bold, ws.Range("B33:I33").Interior.Color = True, LIGHT
    rule(ws, "B12:I32")
    put(ws, "B6", "Average tariff on imports")
    put(ws, "C6", "=H33/C33", fmt=PCT), put(ws, "D6", "=I33/C33", fmt=PCT)
    put(ws, "E6", "=(D6-C6)*100", fmt='+0.0" pp";-0.0" pp";0.0" pp"')
    put(ws, "B7", "Rise in import costs")
    put(ws, "C7", "=C6*$D$9", fmt=PCT), put(ws, "D7", "=D6*$D$9", fmt=PCT)
    put(ws, "E7", "=(D7-C7)*100", fmt='+0.0" pp";-0.0" pp";0.0" pp"')
    rule(ws, "B6:E7")
    note(ws, "B35:I35", "This is simple arithmetic, not the full trade model: it holds import volumes fixed, so it overstates duties when tariffs are high and "
         "buyers switch suppliers. Use Scenario Explorer for full-model results, or the Python app to re-solve the model with new rates.", 42)

    # ------------------------------------------------------------ predicted vs actual
    ws = S["Predicted vs Actual"]
    title(ws, "Predicted vs Actual", "Did the model's predictions show up in the data? Dates in yellow can be changed.",
          {"A": 2, "B": 30, "C": 22, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 14})
    d = lambda y, m: serial(pd.Timestamp(y, m, 1))
    for r, l, val in ((5, "Last month before tariffs", d(2025, 3)), (6, "Latest price month", "=MAX(tblCPI[Month])"),
                      (7, "Pre-tariff trend starts", d(2023, 1))):
        put(ws, f"B{r}", l, bold=True)
        put(ws, f"C{r}", val, fmt="mmm yyyy", align="l", **({} if r == 6 else dict(fill=INPUT, color=rgb("0000FF"), bold=True)))
    put(ws, "D6", "=DATEDIF(C5,C6,\"m\")&\" months after\"", color=GREY)
    section(ws, "B9", "Headline comparison (USTR tariffs, no retaliation, IO model)")
    header(ws, "B10:E10", ["Measure", "Model prediction", "Actual", "Gap (pp)"])
    put(ws, "B11", "Consumer prices above trend"), put(ws, "C11", "=Summary!E18", fmt=PCT)
    put(ws, "D11", "=(1+F19)/(1+G19)^(DATEDIF(C5,C6,\"m\")/12)-1", fmt=PCT)
    put(ws, "B12", "Average tariff rate"), put(ws, "C12", "='Tariff What-If'!C6", fmt=PCT)
    put(ws, "D12", "='Sector View'!H18", fmt=PCT)
    put(ws, "B13", "Imports"), put(ws, "C13", "=Summary!F18", fmt=PCT), put(ws, "D13", "='Sector View'!E18", fmt=PCT)
    for r in (11, 12, 13):
        put(ws, f"E{r}", f"=(D{r}-C{r})*100", fmt='+0.0;-0.0;0.0')
    rule(ws, "B11:E13")
    r = ws.Range("F10:I13")
    r.Merge()
    r.Cells(1, 1).Value = ("How to read this: the rows are not like for like. The model assumes the 2 April 2025 rates stay in force and shows the long-run "
                           "result. Actual duties and imports cover 8 manufacturing chapters in dollars; predicted imports are relative to GDP.")
    r.WrapText, r.VerticalAlignment, r.Font.Color, r.IndentLevel = True, -4160, GREY, 1
    ws.Range("11:13").RowHeight = 24
    ws.Range("B11:E13").VerticalAlignment = -4108
    section(ws, "B16", "Prices by category (BLS CPI)")
    header(ws, "B18:I18", ["Category", "Type", "Index before tariffs", "Latest index", "Change since tariffs", "Trend before (per year)",
                           "Pace since (per year)", "Speed-up (pp)"], 42)
    for i, (_, n, g) in enumerate(CPI):
        r = 19 + i
        put(ws, f"B{r}", n), put(ws, f"C{r}", g)
        look = lambda cell: f"XLOOKUP({cell},tblCPI[Month],XLOOKUP($B{r},tblCPI[#Headers],tblCPI))"
        put(ws, f"D{r}", f"={look('$C$5')}", fmt=IDX), put(ws, f"E{r}", f"={look('$C$6')}", fmt=IDX)
        put(ws, f"F{r}", f"=E{r}/D{r}-1", fmt=PCT)
        put(ws, f"G{r}", f'=(D{r}/{look("$C$7")})^(12/DATEDIF($C$7,$C$5,"m"))-1', fmt=PCT)
        put(ws, f"H{r}", f'=(E{r}/D{r})^(12/DATEDIF($C$5,$C$6,"m"))-1', fmt=PCT)
        put(ws, f"I{r}", f"=(H{r}-G{r})*100", fmt='+0.0;-0.0;0.0')
    rule(ws, "B19:I28")
    ws.Range("B19:I19").Font.Bold = True
    chart(ws, 57, "B31:I50", "Price growth per year: before vs since the tariffs", "B19:B28",
          [("Before", "G19:G28", rgb("A9B8CC")), ("Since", "H19:H28", BLUE)], labels_fmt="0.0%", reverse=True)

    # ------------------------------------------------------------ sector view
    ws = S["Sector View"]
    title(ws, "Sector View", "What importers actually paid, and which drug suppliers were most exposed.",
          {"A": 2, "B": 26, "C": 15, "D": 15, "E": 13, "F": 15, "G": 15, "H": 15, "I": 14})
    section(ws, "B5", "Manufacturing: imports and duties, before vs after")
    put(ws, "B6", "After-period (from / to)", bold=True)
    for c, v in (("C", d(2025, 4)), ("D", d(2025, 12))):
        put(ws, f"{c}6", v, fmt="mmm yyyy", fill=INPUT, color=rgb("0000FF"), bold=True, align="c")
    put(ws, "E6", "compared with the same months one year earlier", color=GREY)
    header(ws, "B9:I9", ["Product", "Imports before ($bn)", "Imports after ($bn)", "Change", "Duties after ($bn)", "Duty rate before", "Duty rate after", "Rise (pp)"])
    for i, n in enumerate(NAMES.values()):
        r = 10 + i
        put(ws, f"B{r}", n)
        sm = lambda col, off: (f'SUMIFS(tblImports[{col}],tblImports[Product],$B{r},tblImports[Date],">="&EDATE($C$6,{off}),'
                               f'tblImports[Date],"<="&EDATE($D$6,{off}))/10^9')
        put(ws, f"C{r}", "=" + sm("Imports ($)", -12), fmt=BN), put(ws, f"D{r}", "=" + sm("Imports ($)", 0), fmt=BN)
        put(ws, f"F{r}", "=" + sm("Duties ($)", 0), fmt=BN)
        put(ws, f"G{r}", f"=IFERROR({sm('Duties ($)', -12)}/C{r},0)", fmt=PCT)
    put(ws, "B18", "All 8 products")
    for c in "CDF":
        put(ws, f"{c}18", f"=SUM({c}10:{c}17)", fmt=BN)
    put(ws, "G18", "=IFERROR(SUMPRODUCT(C10:C17,G10:G17)/C18,0)", fmt=PCT)
    for r in range(10, 19):
        put(ws, f"E{r}", f"=IFERROR(D{r}/C{r}-1,0)", fmt=PCT), put(ws, f"H{r}", f"=IFERROR(F{r}/D{r},0)", fmt=PCT)
        put(ws, f"I{r}", f"=(H{r}-G{r})*100", fmt='+0.0;-0.0;0.0')
    ws.Range("B18:I18").Font.Bold, ws.Range("B18:I18").Interior.Color = True, LIGHT
    rule(ws, "B10:I17")
    chart(ws, 57, "B20:E38", "Change in imports", "B10:B18", [("Change", "E10:E18", BLUE)], labels_fmt="0%", reverse=True)
    chart(ws, 57, "F20:I38", "Duty rate paid", "B10:B18", [("Before", "G10:G18", rgb("A9B8CC")), ("After", "H10:H18", AMBER)], labels_fmt="0%", reverse=True)
    section(ws, "B41", "Pharmaceuticals: top 10 suppliers, 2024")
    header(ws, "B42:F42", ["Supplier", "Imports ($bn)", "Import share", "Announced tariff", "Share of average tariff"])
    for r in range(43, 53):
        put(ws, f"C{r}", f"=LARGE(tblPharma[Imports ($)],{r - 42})/10^9", fmt=BN)
        put(ws, f"B{r}", f"=XLOOKUP(LARGE(tblPharma[Imports ($)],{r - 42}),tblPharma[Imports ($)],tblPharma[Country])")
        put(ws, f"D{r}", f"=XLOOKUP(B{r},tblPharma[Country],tblPharma[Import share])", fmt=PCT)
        put(ws, f"E{r}", f"=XLOOKUP(B{r},tblPharma[Country],tblPharma[Model tariff])", fmt="0%")
        put(ws, f"F{r}", f"=D{r}*E{r}/SUMPRODUCT(tblPharma[Import share],IF(ISNUMBER(tblPharma[Model tariff]),tblPharma[Model tariff],0))", fmt=PCT)
    put(ws, "B53", "Top 10 total")
    for c, fm in (("C", BN), ("D", PCT), ("F", PCT)):
        put(ws, f"{c}53", f"=SUM({c}43:{c}52)", fmt=fm)
    ws.Range("B53:F53").Font.Bold, ws.Range("B53:F53").Interior.Color = True, LIGHT
    rule(ws, "B43:F52")
    r = ws.Range("G42:I53")
    r.Merge()
    r.Cells(1, 1).Value = ("Hypothetical exposure. Drugs were exempted from the April 2025 country tariffs, so this shows what suppliers would face if the "
                           "announced country rates applied to them. It is not duty actually paid.")
    r.WrapText, r.VerticalAlignment, r.Font.Color, r.IndentLevel, r.HorizontalAlignment = True, -4160, GREY, 1, -4131

    # ------------------------------------------------------------ household burden
    ws = S["Household Burden"]
    title(ws, "Household Burden", "Lower-income households spend more of their budget on goods, so tariffs cost them a larger share.",
          {"A": 2, "B": 26, "C": 22, "D": 22, "E": 22, "F": 20})
    header(ws, "B5:E5", ["Income group", "Goods share of budget", "Cost: no retaliation", "Cost: with retaliation"])
    for i, (q, sh) in enumerate((("Lowest 20%", .41), ("Second 20%", .37), ("Middle 20%", .35), ("Fourth 20%", .31), ("Highest 20%", .29))):
        r = 6 + i
        put(ws, f"B{r}", q), put(ws, f"C{r}", sh, fmt="0%", fill=INPUT, color=rgb("0000FF"))
        put(ws, f"D{r}", f"=$C{r}*D$14", fmt=PCT), put(ws, f"E{r}", f"=$C{r}*E$14", fmt=PCT)
    rule(ws, "B6:E10")
    put(ws, "B11", "Lowest vs highest", bold=True)
    for c in "CDE":
        put(ws, f"{c}11", f"={c}6/{c}10", fmt='0.00"x"', bold=True)
    ws.Range("B11:E11").Interior.Color = LIGHT
    put(ws, "B13", "Model consumer price rise"), put(ws, "D13", "=Summary!E18", fmt=PCT2), put(ws, "E13", "=Summary!E19", fmt=PCT2)
    put(ws, "B14", "Implied rise in goods prices")
    put(ws, "D14", "=D13/AVERAGE($C$6:$C$10)", fmt=PCT2), put(ws, "E14", "=E13/AVERAGE($C$6:$C$10)", fmt=PCT2)
    rule(ws, "B13:E14")
    note(ws, "B16:E16", "Cost = extra spending as a share of the household budget. Rise in goods prices = consumer price rise / average goods share. Goods shares come from the project code, which cites BLS Consumer Expenditure "
         "Survey 2023, Table 1101. The method puts the whole price rise on goods and none on services, and assumes households don't switch products.", 56)
    chart(ws, 51, "B18:E37", "Tariff cost as a share of household budget", "B6:B10",
          [("No retaliation", "D6:D10", BLUE), ("With retaliation", "E6:E10", AMBER)], labels_fmt="0.0%")

    # ------------------------------------------------------------ pivots
    xl.CalculateFull()  # pivots need the calculated tariff bands
    ws = S["Pivots"]
    title(ws, "Pivots", "Live PivotTables. Drag fields to explore; use Data > Refresh All after changing any data.",
          {"A": 2, "B": 36, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 14, "J": 14})
    section(ws, "B5", "Average welfare change by US tariff band (simple average of countries)")
    pc = wb.PivotCaches().Create(1, "tblResults")
    pt = pc.CreatePivotTable(ws.Range("B9"), "pvtWelfare")
    pt.PivotFields("Scenario").Orientation = 1
    pt.PivotFields("Tariff band").Orientation = 2
    pt.PivotFields("Reliability").Orientation = 3
    pt.PivotFields("Reliability").CurrentPage = "OK"
    f = pt.AddDataField(pt.PivotFields("Welfare"), "Average welfare", -4106)
    f.NumberFormat = PCT2
    pt.ColumnGrand = pt.RowGrand = False
    section(ws, "B20", "Imports by product and year ($bn)")
    pc2 = wb.PivotCaches().Create(1, "tblImports")
    p2 = pc2.CreatePivotTable(ws.Range("B22"), "pvtImports")
    p2.PivotFields("Product").Orientation = 1
    p2.PivotFields("Year").Orientation = 2
    p2.AddDataField(p2.PivotFields("Imports ($)"), "Imports", -4157).NumberFormat = '#,##0.0,,,'
    p2.RowGrand = False
    section(ws, "B36", "Duties by product and year ($bn)")
    p3 = pc2.CreatePivotTable(ws.Range("B38"), "pvtDuties")
    p3.PivotFields("Product").Orientation = 1
    p3.PivotFields("Year").Orientation = 2
    p3.AddDataField(p3.PivotFields("Duties ($)"), "Duties", -4157).NumberFormat = '#,##0.0,,,'
    p3.RowGrand = False
    for p in (pt, p2, p3):
        p.TableStyle2, p.HasAutoFormat = "PivotStyleMedium2", False
        p.RowAxisLayout(1)
    for c, w in zip("BCDEFGHIJ", (36, *[14] * 8)):
        ws.Columns(c).ColumnWidth = w

    # ------------------------------------------------------------ notes & checks
    ws = S["Notes & Checks"]
    title(ws, "Notes & Checks", "Automatic checks first, then sources and limits.", {"A": 2, "B": 58, "C": 18, "D": 18, "E": 12})
    header(ws, "B5:E5", ["Check", "Workbook", "Reference", "Result"])
    checks = [
        ("US welfare, IO model, no retaliation (paper Table 4: 0.60%)", "=Summary!D18", 0.0060, PCT2, 0.00005),
        ("US welfare, IO model, with retaliation (paper Table 4: -1.02%)", "=Summary!D19", -0.0102, PCT2, 0.00005),
        ("Rows in model results (5 x 194 + 2 x 181)", "=ROWS(tblResults[Key])", "=5*194+2*181", "#,##0", 0),
        ("Every country and scenario appears once", "=SUMPRODUCT(--(COUNTIF(tblResults[Key],tblResults[Key])=1))", "=ROWS(tblResults[Key])", "#,##0", 0),
        ("Power Query kept all imports ($bn)", "=SUM(tblImports[Imports ($)])/10^9", "=SUM(tblImportsRaw[[January]:[December]])/10^9", BN, 1e-6),
        ("Power Query kept all duties ($bn)", "=SUM(tblImports[Duties ($)])/10^9", "=SUM(tblDutiesRaw[[January]:[December]])/10^9", BN, 1e-6),
        ("What-If total imports match the data ($bn)", "='Tariff What-If'!C33", "=SUM(tblTariff[US imports ($bn)])", BN, 1e-6),
        ("Countries flagged Unreliable in the IO model", '=COUNTIFS(tblResults[Scenario],Summary!B18,tblResults[Reliability],"Unreliable")', 3, "0", 0),
        ("Lowest-income cost matches the Python result", "='Household Burden'!D6", float(retail["quintile_incidence_noretal"][0]) / 100, PCT2, 1e-9),
        ("Highest-income cost matches the Python result", "='Household Burden'!D10", float(retail["quintile_incidence_noretal"][4]) / 100, PCT2, 1e-9),
    ]
    for i, (l, a, b, fm, tol) in enumerate(checks):
        r = 6 + i
        put(ws, f"B{r}", l), put(ws, f"C{r}", a, fmt=fm), put(ws, f"D{r}", b, fmt=fm)
        put(ws, f"E{r}", f'=IF(ABS(C{r}-D{r})<={tol},"PASS","CHECK")', bold=True, align="c")
    last = 5 + len(checks)
    rule(ws, f"B6:E{last}")
    fc = ws.Range(f"E6:E{last}").FormatConditions
    x = fc.Add(1, 3, '="PASS"'); x.Font.Color = rgb("1B7F4B")
    x = fc.Add(1, 3, '="CHECK"'); x.Font.Color = rgb("C00000")
    r = last + 2
    for head, lines in (
        ("Colours", ["Yellow cells with blue text are inputs you can change. Everything else is a formula or source data."]),
        ("Sources", [
            "Model: Python replication of Ignatenko, Macedoni, Lashkaripour & Simonovska (2025), Making America Great Again? The Economic Impacts of Liberation Day Tariffs. Files: baseline_results.npz and multisector_io_results.npz.",
            "Imports and duties: USITC DataWeb, HTS chapters 39, 72, 73, 84, 85, 87, 94 and 95, monthly 2022-2025.",
            "Prices: BLS Consumer Price Index, seasonally adjusted, January 2022 to May 2026.",
            "Trade by partner: CEPII bilateral file in the project. Pharmaceuticals: USITC DataWeb, HTS 3002-3004, 2024."]),
        ("Limits", [
            "Model results are solved in Python and stored here. Changing a tariff in this workbook does not re-solve the model.",
            "The gap between prediction and outcome is not a clean test. Actual prices reflect everything happening in the economy, and rates changed after 2 April 2025.",
            "Unreliable flag: any country whose welfare moves more than 20% (a cutoff chosen for this workbook) in any scenario of a model. It catches Iraq (-1,129%), Angola (-140%) and Bermuda (-24%) in the IO model. A fall beyond 100% is impossible, so these look like a numerical problem in the model output, not a finding.",
            "Price growth above trend is a simple comparison with January 2023 to March 2025, not a causal estimate.",
            "Average duty rate = calculated duties divided by customs value for 8 manufacturing chapters, not all US imports.",
            "IO country names use the same 181-country filter as the model code. powerbi/data/welfare_results.csv now uses it too; its copy in data/backup has the old, wrong IO names."])):
        section(ws, f"B{r}", head)
        r += 1
        for t in lines:
            note(ws, f"B{r}:E{r}", t, 15 * (1 + len(t) // 125))
            ws.Range(f"B{r}").Font.Color = rgb("222222")
            r += 1
        r += 1

    # ------------------------------------------------------------ summary: cards, findings, chart
    ws = S["Summary"]
    cards = [("B", "B", "Predicted consumer price rise", "=E18", PCT), ("C", "D", "Actual rise above trend", "='Predicted vs Actual'!D11", PCT),
             ("E", "F", "Tariff rate the model assumed", "='Predicted vs Actual'!C12", PCT), ("G", "H", "Duty rate actually paid*", "='Predicted vs Actual'!D12", PCT)]
    for a, b, l, fml, fm in cards:
        for row in (5, 6):
            if a != b: ws.Range(f"{a}{row}:{b}{row}").Merge()
            ws.Range(f"{a}{row}:{b}{row}").Interior.Color = LIGHT
        put(ws, f"{a}5", l, color=GREY, align="c"), put(ws, f"{a}6", fml, fmt=fm, bold=True, size=20, color=NAVY, align="c")
    ws.Rows(6).RowHeight = 34
    put(ws, "B7", '="* "&TEXT(\'Sector View\'!C6,"mmm yyyy")&" to "&TEXT(\'Sector View\'!D6,"mmm yyyy")&", 8 manufacturing chapters. Prices: "&TEXT(\'Predicted vs Actual\'!C5,"mmm yyyy")&" to "&TEXT(\'Predicted vs Actual\'!C6,"mmm yyyy")&"."', color=GREY, size=9)
    put(ws, "B9", '="Prices rose "&TEXT(C6,"0.0%")&" above trend, against a predicted "&TEXT(B6,"0.0%")&". Average duty paid was "&TEXT(G6,"0.0%")&"*, not the "&TEXT(E6,"0.0%")&" the model assumed."', bold=True, size=11)
    section(ws, "B21", "Key findings")
    q = "'Predicted vs Actual'!"
    finds = [
        '="Retaliation turns a US welfare gain of "&TEXT(D18,"0.00%")&" into a loss of "&TEXT(-D19,"0.00%")&" in the IO model."',
        '="The lowest-income fifth pays "&TEXT(\'Household Burden\'!D6,"0.0%")&" of its budget in predicted tariff costs, "&TEXT(\'Household Burden\'!D11,"0.0")&"x the share paid by the highest."',
        '="Imports of steel articles changed "&TEXT(\'Sector View\'!E12,"+0%;-0%")&" and vehicles "&TEXT(\'Sector View\'!E15,"+0%;-0%")&", while machinery changed "&TEXT(\'Sector View\'!E13,"+0%;-0%")&"."',
        f'="Apparel prices sped up by "&TEXT({q}I20,"0.0")&" points a year and household furnishings by "&TEXT({q}I21,"0.0")&"; new vehicles changed "&TEXT({q}I24,"+0.0;-0.0")&"."']
    for i, t in enumerate(finds):
        put(ws, f"B{22 + i}", t)
    chart(ws, 51, "B27:H45", "US welfare and consumer prices by scenario", "B13:B19",
          [("Welfare", "D13:D19", TEAL), ("Consumer prices", "E13:E19", BLUE)], labels_fmt="0.0%")
    section(ws, "B47", "Where to go next")
    for i, (t, dsc) in enumerate((("Scenario Explorer", "Compare any country across two scenarios"), ("Tariff What-If", "Set your own tariff on any top-20 partner"),
                                  ("Predicted vs Actual", "Model predictions against BLS and USITC data"), ("Sector View", "Manufacturing duties and drug suppliers"),
                                  ("Household Burden", "Cost by income group"), ("Pivots", "PivotTables on results and imports"), ("Notes & Checks", "Checks, sources and limits"))):
        ws.Hyperlinks.Add(ws.Range(f"B{48 + i}"), "", f"'{t}'!A1", "", t)
        put(ws, f"C{48 + i}", dsc, color=GREY)

    # ------------------------------------------------------------ finish
    for t, ws in S.items():
        ps = ws.PageSetup
        ps.Orientation, ps.Zoom, ps.FitToPagesWide, ps.FitToPagesTall = 2, False, 1, (1 if t in TABS[:7] or t == TABS[-1] else False)
        ws.Activate()
        ws.Range("A1").Select()
        xl.ActiveWindow.ScrollRow = 1
    S["Summary"].Activate()
    xl.Calculation = -4105
    xl.CalculateFull()
    wb.SaveAs(OUT, 51)
    wb.Close(False)
    print("saved", OUT)
finally:
    xl.Quit()
