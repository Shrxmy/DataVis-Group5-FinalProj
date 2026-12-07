# Growth Without Jobs: GDP-per-Capita Thresholds, Sectoral Employment Structure, and Unemployment Across Global Economies, 1991–2022

**CS ELEC 3C: Data Analysis and Visualization — Final Course Project (Group 5, 4CSD)**  
**Authors:** Matthew Benedict U. Aquino, Joevanni Paulo T. Gumban, Davidica Justiniana P. Salaya  
**Department of Computer Science, College of Information and Computing Sciences, University of Santo Tomas**  
**Aligned UN SDG:** Goal 8 — Decent Work and Economic Growth

---

## Published Dashboards
- **SAS Visual Analytics Dashboard (6 pages):** [Growth Without Jobs – Group 5 Dashboard](https://vfl-053.engage.sas.com/SASVisualAnalytics/?reportUri=/reports/reports/d37d8f9e-f737-4c23-8f77-01e866a7aef6) *(requires SAS Viya for Learners sign-in)*
- **Tableau Public Dashboard (7 views: Figures 4–9 plus a policymaker overview):** [Growth Without Jobs – Group 5 DataViz (Public Mirror)](https://public.tableau.com/app/profile/joevanni.paulo.gumban/viz/Group5_SAS_Mirror_Dashboard/GeneralPublicAtaGlance) *(no sign-in required)*

---

## Repository Structure

```text
├── README.md                                       # Project overview & reproduction steps
├── requirements.txt                                # Python dependencies
├── data/
│   ├── Cleaned_Dataviz_Dataset_Enriched_Analysis.csv   # Master WDI-aligned panel (183 economies, 1991–2022, 5,751 rows)
│   ├── Group5_Tableau_Dashboard_Data.xlsx              # 7 SAS-mirrored tables feeding Tableau
│   ├── threshold_model_summary.json                    # Two-way FE segmented-slope breakpoint test results
│   └── crosscheck/                                     # Independent Python cross-check tables (kpi, decile, sector_band, sector_trend)
├── scripts/
│   ├── Group5_SAS_Viya_Dashboard_Tables.sas            # SAS Viya CAS table generation pipeline
│   ├── crosscheck_dashboard_tables.py                  # Independent Python verification of all SAS metrics
│   ├── export_tableau_dashboard_data.py                # Exports SAS-identical Excel tables from master CSV
│   └── build_clean_tableau_2026.py                     # Generates the 6-tab Tableau Desktop dashboard (.twb)
├── workbooks/
│   ├── Group5_SAS_Mirror_Dashboard.twb                 # Tableau Desktop workbook (Figures 4–9 + policymaker overview, mirrors the SAS pages)
│   └── Group 5 - Tableau Prep Flow.tfl                 # Tableau Prep data cleaning flow
└── visualizations/
    ├── eda/                                            # Preliminary EDA figures (Figures 1–3 + histograms)
    └── sas-viya-dashboard/                             # Exported 6-page SAS Viya dashboard PNGs (Figures 4–9)
```

---

## Reproduction & Setup Instructions

### 1. Python Environment (Cross-Check & Tableau Data Export)
```bash
pip install -r requirements.txt
```
From the project root (with `data/Cleaned_Dataviz_Dataset_Enriched_Analysis.csv` available):
- Run `scripts/crosscheck_dashboard_tables.py` to recompute all KPI, decile, sector-band, and 1991–2022 sectoral shift tables in Python.
- Run `scripts/export_tableau_dashboard_data.py` to regenerate `data/Group5_Tableau_Dashboard_Data.xlsx` (using `averaged_inverted_cdf` quantiles matching SAS `PROC MEANS QNTLDEF=5`, `N < 20` cell suppression, and exact scatterplot zoom windows).

### 2. SAS Viya CAS Pipeline
1. Upload `data/Cleaned_Dataviz_Dataset_Enriched_Analysis.csv` to `CASUSER.JOBS_GDP_RAW` in SAS Viya.
2. Execute `scripts/Group5_SAS_Viya_Dashboard_Tables.sas` in SAS Studio / Compute to build and promote all `CASUSER.DASH_*` global tables feeding the SAS Visual Analytics report.

### 3. Tableau Desktop / Tableau Public
1. Open `workbooks/Group5_SAS_Mirror_Dashboard.twb` in Tableau Desktop (repoint the Excel connection to `data/Group5_Tableau_Dashboard_Data.xlsx` if moved to another machine, then re-create the extracts via **Data → Extract Data**, since Tableau Public requires extracts).
2. Publish via **Server → Tableau Public → Save to Tableau Public** with **Show Sheets as Tabs** enabled.

---

## Data Sources
- **Primary Panel:** Sharma, A. (2025). *Global Jobs, GDP & Unemployment Data (1991 to 2022)* [World Bank WDI-aligned dataset]. Kaggle.
- **Macroeconomic Enrichment:** World Bank (2026). *World Development Indicators* (`NY.GDP.MKTP.KD.ZG`, `NY.GDP.PCAP.KD`) & *Historical Classification by Income*.
