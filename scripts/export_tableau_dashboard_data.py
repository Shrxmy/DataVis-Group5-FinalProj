"""
Export Tableau-ready workbook mirroring the exact SAS Viya CAS tables
defined in workflows/Group5_SAS_Viya_Dashboard_Tables.sas so Tableau Public
and SAS Visual Analytics dashboards are 100% identical.
"""

import os
import numpy as np
import pandas as pd

SRC = "data/processed/Cleaned_Dataviz_Dataset_Enriched_Analysis.csv"
OUT_DIR = "data/processed"
OUT_XLSX = os.path.join(OUT_DIR, "Group5_Tableau_Dashboard_Data.xlsx")

IG_COL = "World Bank Income Group (Historical)"
X_COL = "Real GDP Growth (%)"
Y_COL = "Unemployment Change (pp)"
GDPPC_COL = "Real GDP per Capita (2015 USD)"
DECILE_COL = "GDP per Capita Decile"

IG_MAP = {
    "Low income": "1. Low income",
    "Lower-middle income": "2. Lower-middle",
    "Upper-middle income": "3. Upper-middle",
    "High income": "4. High income",
}
IG_ORDER = list(IG_MAP.values())
SECTORS = [
    ("Agriculture", "Agriculture Employment (%)"),
    ("Industry", "Industry Employment (%)"),
    ("Services", "Services Employment (%)"),
]
BANDS = ["0-20%", "20-40%", "40-60%", "60-80%", "80-100%"]


def main():
    df = pd.read_csv(SRC, encoding="utf-8-sig")
    df["IG"] = df[IG_COL].map(IG_MAP)
    g = pd.to_numeric(df[X_COL], errors="coerce")
    du = pd.to_numeric(df[Y_COL], errors="coerce")
    df["Growth"] = g
    df["dU"] = du
    df["Resp"] = np.where((g >= 1) & du.notna(), -du / g.where(g >= 1), np.nan)
    df["Decoupled"] = np.where((g > 0) & du.notna(), np.where(du >= 0, 100.0, 0.0), np.nan)

    # 1. DASH_KPI (Page 1: At a Glance)
    kpi_rows = []
    for label, grp in [("0. All economies", df)] + [
        (ig, df[df["IG"] == ig]) for ig in IG_ORDER
    ]:
        kpi_rows.append({
            "Income_group": label,
            "Median_Responsiveness": round(float(grp["Resp"].median()), 4),
            "Pct_Growth_Years_Decoupled": round(float(grp["Decoupled"].mean()), 2),
            "N_Resp": int(grp["Resp"].count()),
            "N_Growth_Years": int(grp["Decoupled"].count()),
        })
    dash_kpi = pd.DataFrame(kpi_rows)

    # 2. DASH_RQ1_CMP & DASH_RQ1_N (Page 2: Q1 Jobs by Sector, 1991 vs 2022)
    rq1_base = df[df["IG"].notna() & df["Year"].isin([1991, 2022])]
    rq1_agg = (
        rq1_base.groupby(["IG", "Year"], as_index=False)
        .agg(
            Agriculture=("Agriculture Employment (%)", "mean"),
            Industry=("Industry Employment (%)", "mean"),
            Services=("Services Employment (%)", "mean"),
            N_Countries=("Agriculture Employment (%)", "count"),
        )
    )
    p91 = rq1_agg[rq1_agg["Year"] == 1991].set_index("IG")
    p22 = rq1_agg[rq1_agg["Year"] == 2022].set_index("IG")

    cmp_rows = []
    cmp_long_rows = []
    n_rows = []
    for ig in IG_ORDER:
        n_rows.append({
            "Income_group": ig,
            "Countries_1991": int(p91.loc[ig, "N_Countries"]),
            "Countries_2022": int(p22.loc[ig, "N_Countries"]),
        })
        for sec, _ in SECTORS:
            v91 = round(float(p91.loc[ig, sec]), 2)
            v22 = round(float(p22.loc[ig, sec]), 2)
            cmp_rows.append({
                "Income_group": ig,
                "Sector": sec,
                "Group_Sector": f"{ig}: {sec}",
                "Y1991": v91,
                "Y2022": v22,
                "Change_pp": round(v22 - v91, 2),
            })
            cmp_long_rows.append({"Income_group": ig, "Sector": sec, "Group_Sector": f"{ig}: {sec}", "Year": "1991", "Share_Pct": v91})
            cmp_long_rows.append({"Income_group": ig, "Sector": sec, "Group_Sector": f"{ig}: {sec}", "Year": "2022", "Share_Pct": v22})

    dash_rq1_cmp = pd.DataFrame(cmp_rows)
    dash_rq1_long = pd.DataFrame(cmp_long_rows)
    dash_rq1_n = pd.DataFrame(n_rows)

    # 3. DASH_RQ2 (Page 3: Q2 Income Threshold — Deciles)
    dec_df = df.dropna(subset=[DECILE_COL]).copy()
    dec_df[DECILE_COL] = dec_df[DECILE_COL].astype(int)
    rq2_rows = []
    for dec, grp in dec_df.groupby(DECILE_COL):
        r = grp["Resp"].dropna().to_numpy()
        gmin = float(grp[GDPPC_COL].min())
        gmax = float(grp[GDPPC_COL].max())
        level = f"D{dec:02d} (${gmin:,.0f}-${gmax:,.0f})"
        rq2_rows.append({
            "Decile": int(dec),
            "Level": level,
            "GDPpc_Min": round(gmin, 2),
            "GDPpc_Max": round(gmax, 2),
            "GDPpc_Median": round(float(grp[GDPPC_COL].median()), 2),
            "Median_Responsiveness": round(float(np.quantile(r, 0.5, method="averaged_inverted_cdf")), 4),
            "Resp_Q1": round(float(np.quantile(r, 0.25, method="averaged_inverted_cdf")), 4),
            "Resp_Q3": round(float(np.quantile(r, 0.75, method="averaged_inverted_cdf")), 4),
            "N_Resp": int(len(r)),
            "Pct_Growth_Years_Decoupled": round(float(grp["Decoupled"].mean()), 2),
        })
    dash_rq2 = pd.DataFrame(rq2_rows).sort_values("Decile")

    # 4. DASH_RQ3 (Page 4: Q3 Sector Mix — 20-point bands, N >= 20 filter)
    band_base = df[df["IG"].notna() & df["Resp"].notna()].copy()
    rq3_rows = []
    for sec, col in SECTORS:
        b = np.minimum(np.floor(band_base[col] / 20.0), 4).astype(int)
        for bi, blabel in enumerate(BANDS):
            for ig in IG_ORDER:
                grp = band_base[(b == bi) & (band_base["IG"] == ig)]
                n = len(grp)
                if n < 20:
                    continue
                med = round(float(grp["Resp"].median()), 4)
                rq3_rows.append({
                    "Sector": sec,
                    "Band_Order": bi + 1,
                    "Band": blabel,
                    "Income_group": ig,
                    "N": int(n),
                    "Median_Responsiveness": med,
                })
    dash_rq3 = pd.DataFrame(rq3_rows)

    # 5. DASH_SCATTER_GROWTH (Page 5: Figure 1, zoomed to -10<=Growth<=15, -5<=dU<=5)
    dash_scatter_growth = df[
        df["IG"].notna()
        & df["Growth"].notna()
        & df["dU"].notna()
        & (df["Growth"] >= -10)
        & (df["Growth"] <= 15)
        & (df["dU"] >= -5)
        & (df["dU"] <= 5)
    ][["Country", "Year", "IG", "Growth", "dU"]].rename(columns={"IG": "Income_group"}).copy()

    # 6. DASH_SCATTER_SECTOR (Page 6: Figure 3, zoomed to -0.5<=Resp<=0.5)
    dash_scatter_sector = df[
        df["IG"].notna()
        & df["Resp"].notna()
        & (df["Resp"] >= -0.5)
        & (df["Resp"] <= 0.5)
    ][[
        "Country", "Year", "IG",
        "Agriculture Employment (%)", "Industry Employment (%)", "Services Employment (%)",
        "Resp",
    ]].rename(columns={
        "IG": "Income_group",
        "Agriculture Employment (%)": "Agri",
        "Industry Employment (%)": "Ind",
        "Services Employment (%)": "Serv",
    }).copy()

    os.makedirs(OUT_DIR, exist_ok=True)
    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as writer:
        dash_kpi.to_excel(writer, sheet_name="DASH_KPI", index=False)
        dash_rq1_long.to_excel(writer, sheet_name="DASH_RQ1_LONG", index=False)
        dash_rq1_cmp.to_excel(writer, sheet_name="DASH_RQ1_CMP", index=False)
        dash_rq1_n.to_excel(writer, sheet_name="DASH_RQ1_N", index=False)
        dash_rq2.to_excel(writer, sheet_name="DASH_RQ2", index=False)
        dash_rq3.to_excel(writer, sheet_name="DASH_RQ3", index=False)
        dash_scatter_growth.to_excel(writer, sheet_name="DASH_SCATTER_GROWTH", index=False)
        dash_scatter_sector.to_excel(writer, sheet_name="DASH_SCATTER_SECTOR", index=False)

    print(f"Wrote {OUT_XLSX}")
    for name, frame in [
        ("DASH_KPI", dash_kpi),
        ("DASH_RQ1_LONG", dash_rq1_long),
        ("DASH_RQ1_CMP", dash_rq1_cmp),
        ("DASH_RQ1_N", dash_rq1_n),
        ("DASH_RQ2", dash_rq2),
        ("DASH_RQ3", dash_rq3),
        ("DASH_SCATTER_GROWTH", dash_scatter_growth),
        ("DASH_SCATTER_SECTOR", dash_scatter_sector),
    ]:
        print(f"  {name:22s}: {len(frame)} rows")


if __name__ == "__main__":
    main()
