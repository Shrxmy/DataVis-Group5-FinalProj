import os

import numpy as np
import pandas as pd

INCOME_GROUPS = [
    "Low income",
    "Lower-middle income",
    "Upper-middle income",
    "High income",
]
SECTORS = [
    ("Agriculture", "Agriculture Employment (%)"),
    ("Industry", "Industry Employment (%)"),
    ("Services", "Services Employment (%)"),
]
BANDS = ["0-20%", "20-40%", "40-60%", "60-80%", "80-100%"]
IG = "World Bank Income Group (Historical)"
X = "Real GDP Growth (%)"
Y = "Unemployment Change (pp)"
GDPPC = "Real GDP per Capita (2015 USD)"
DECILE = "GDP per Capita Decile"


def r4(value):
    return round(float(value), 4)


def main():
    df = pd.read_csv("data/processed/Cleaned_Dataviz_Dataset_Enriched_Analysis.csv", encoding="utf-8-sig")
    g = df[X]
    du = df[Y]
    df["resp"] = np.where((g >= 1) & du.notna(), -du / g.where(g >= 1), np.nan)
    df["decoupled"] = np.where(
        (g > 0) & du.notna(), np.where(du >= 0, 100.0, 0.0), np.nan
    )
    df["growth_year"] = (g > 0) & du.notna()

    rows = []
    for income_group, group in [("All economies", df)] + [
        (income_group, df[df[IG] == income_group]) for income_group in INCOME_GROUPS
    ]:
        rows.append(
            {
                "income_group": income_group,
                "median_resp": r4(group["resp"].median()),
                "pct_decoupled": r4(group["decoupled"].mean()),
                "n_resp": int(group["resp"].count()),
                "n_growth_years": int(group["growth_year"].sum()),
            }
        )
    t1 = pd.DataFrame(rows)

    decile_df = df.dropna(subset=[DECILE]).copy()
    decile_df[DECILE] = decile_df[DECILE].astype(int)
    rows = []
    for decile, group in decile_df.groupby(DECILE):
        rows.append(
            {
                "decile": int(decile),
                "gdppc_min": r4(group[GDPPC].min()),
                "gdppc_max": r4(group[GDPPC].max()),
                "median_resp": r4(group["resp"].median()),
                "resp_q1": r4(group["resp"].quantile(0.25)),
                "resp_q3": r4(group["resp"].quantile(0.75)),
                "n_resp": int(group["resp"].count()),
                "pct_decoupled": r4(group["decoupled"].mean()),
            }
        )
    t2 = pd.DataFrame(rows).sort_values("decile")

    band_df = df[df[IG].isin(INCOME_GROUPS)].dropna(subset=["resp"])
    rows = []
    for sector, column in SECTORS:
        band = np.minimum(np.floor(band_df[column] / 20), 4).astype(int)
        for band_index, label in enumerate(BANDS):
            for income_group in INCOME_GROUPS:
                group = band_df[(band == band_index) & (band_df[IG] == income_group)]
                n = len(group)
                if n == 0:
                    continue
                rows.append(
                    {
                        "sector": sector,
                        "band": label,
                        "income_group": income_group,
                        "n": n,
                        "median_resp": r4(group["resp"].median()) if n >= 20 else np.nan,
                    }
                )
    t3 = pd.DataFrame(rows)

    trend_df = df[df[IG].isin(INCOME_GROUPS) & df["Year"].isin([1991, 2022])]
    rows = []
    for (income_group, year), group in trend_df.groupby([IG, "Year"]):
        row = {"income_group": income_group, "year": int(year)}
        for sector, column in SECTORS:
            row[sector.lower()] = r4(group[column].mean())
        row["n_countries"] = len(group)
        rows.append(row)
    t4 = pd.DataFrame(rows).sort_values(["income_group", "year"])

    os.makedirs("data/processed/crosscheck", exist_ok=True)
    for name, table in [
        ("kpi", t1),
        ("decile", t2),
        ("sector_band", t3),
        ("sector_trend", t4),
    ]:
        table.to_csv(f"data/processed/crosscheck/{name}.csv", index=False)
        print(name, len(table))


if __name__ == "__main__":
    main()
