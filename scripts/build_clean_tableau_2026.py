"""
Generate an editorial, Economist/World-Bank-styled Tableau 2026.2.4 workbook
(visualizations/Group5_SAS_Mirror_Dashboard.twb) using:
  - Cohesive UN SDG 8 color theme (Deep Slate #0F172A header, Warm Canvas #F4F5F7,
    Terracotta -> Amber -> Teal -> Cobalt income-group progression, Cool Grey -> Teal 1991->2022)
  - Nested Tiled layout-flow containers (vert/horz) so resizing/dragging auto-adjusts cleanly
  - 2 clean Audience Dashboards (General Public & Government Policymakers), all 13 worksheets hidden
  - Exact SAS-mirrored data from data/processed/Group5_Tableau_Dashboard_Data.xlsx (0 nulls)
"""

import os
import uuid
from xml.sax.saxutils import escape
import pandas as pd

XLSX = "C:/Documents/Compsci/CSELEC3C/Project/ProjectProposal/data/processed/Group5_Tableau_Dashboard_Data.xlsx"
OUT_TWB = r"C:\Documents\Compsci\CSELEC3C\Project\ProjectProposal\visualizations\Group5_SAS_Mirror_Dashboard.twb"

# Unslopped editorial palette (warm paper #F7F7F5, graphite ink #18181B, restrained series hues)
IG_COLORS = {
    "0. All economies": "#3F3F46",  # Graphite
    "1. Low income": "#B45309",     # Warm Ochre (highest decoupling)
    "2. Lower-middle": "#D97706",   # Soft Amber
    "3. Upper-middle": "#0F766E",   # Deep Pine Teal
    "4. High income": "#1E3A8A",    # Muted Ink Navy
}
YEAR_COLORS = {
    "1991": "#CBD5E1",              # Quiet Slate
    "2022": "#18181B",              # Primary Ink
}


def new_uuid():
    return "{" + str(uuid.uuid4()).upper() + "}"


def excel_col_letter(n_cols):
    return chr(ord("A") + n_cols - 1)


def col_types(series):
    if pd.api.types.is_integer_dtype(series):
        return "integer", "20", "I8", "quantitative", "measure", "Sum"
    if pd.api.types.is_float_dtype(series):
        return "real", "5", "R8", "quantitative", "measure", "Sum"
    return "string", "130", "WSTR", "nominal", "dimension", "Count"


def build_color_encoding(field_ref, color_map):
    maps = "\n".join(
        f"""            <map to='{hex_col}'>
              <bucket>&quot;{escape(val)}&quot;</bucket>
            </map>"""
        for val, hex_col in color_map.items()
    )
    return f"""          <encoding attr='color' field='{escape(field_ref)}' type='palette'>
{maps}
          </encoding>"""


def build_excel_datasource(ds_id, sheet_name, df, force_dims=()):
    conn_id = f"excel-direct.{uuid.uuid4().hex[:24]}"
    obj_id = f"{sheet_name.replace('_', '!')}_{uuid.uuid4().hex.upper()}"
    grid = f"A1:{excel_col_letter(len(df.columns))}{len(df)+1}:no:A1:{excel_col_letter(len(df.columns))}{len(df)+1}:0"

    rel_cols = []
    meta_recs = []
    ds_cols = []
    for i, col in enumerate(df.columns):
        dt, rtype, dbg, qtype, role, agg = col_types(df[col])
        if col in force_dims:
            qtype, role = "nominal", "dimension"
        rel_cols.append(f"            <column datatype='{dt}' name='{escape(col)}' ordinal='{i}' />")
        prec = "\n            <precision>15</precision>" if dt == "real" else ""
        coll = "\n            <collation flag='1' name='LEN_RUS_S2' />" if dt == "string" else ""
        meta_recs.append(f"""          <metadata-record class='column'>
            <remote-name>{escape(col)}</remote-name>
            <remote-type>{rtype}</remote-type>
            <local-name>[{escape(col)}]</local-name>
            <parent-name>[{escape(sheet_name)}]</parent-name>
            <remote-alias>{escape(col)}</remote-alias>
            <ordinal>{i}</ordinal>
            <local-type>{dt}</local-type>
            <aggregation>{agg}</aggregation>{prec}
            <contains-null>true</contains-null>{coll}
            <attributes>
              <attribute datatype='string' name='DebugRemoteType'>&quot;{dbg}&quot;</attribute>
            </attributes>
            <object-id>[{obj_id}]</object-id>
          </metadata-record>""")
        cap = col.replace("_", " ")
        ds_cols.append(
            f"      <column caption='{escape(cap)}' datatype='{dt}' name='[{escape(col)}]' role='{role}' type='{qtype}' />"
        )

    # Inject datasource-level color encodings so all charts share the exact theme
    col_style_rules = []
    if "Income_group" in df.columns:
        col_style_rules.append(build_color_encoding("[none:Income_group:nk]", IG_COLORS))
    if "Year" in df.columns and sheet_name == "DASH_RQ1_LONG":
        col_style_rules.append(build_color_encoding("[none:Year:nk]", YEAR_COLORS))
    ds_style = ""
    if col_style_rules:
        ds_style = f"""      <style>
        <style-rule element='mark'>
{chr(10).join(col_style_rules)}
        </style-rule>
      </style>"""

    rel_cols_str = "\n".join(rel_cols)
    return f"""    <datasource caption='{escape(sheet_name)} (Group5_Tableau_Dashboard_Data)' inline='true' name='{ds_id}' version='18.1'>
      <connection class='federated'>
        <named-connections>
          <named-connection caption='Group5_Tableau_Dashboard_Data' name='{conn_id}'>
            <connection class='excel-direct' cleaning='no' compat='no' dataRefreshTime='' filename='{escape(XLSX)}' interpretationMode='0' password='' server='' validate='no' />
          </named-connection>
        </named-connections>
        <relation connection='{conn_id}' name='{escape(sheet_name)}' table='[{escape(sheet_name)}$]' type='table'>
          <columns gridOrigin='{grid}' header='yes' outcome='6'>
{rel_cols_str}
          </columns>
        </relation>
        <metadata-records>
          <metadata-record class='capability'>
            <remote-name />
            <remote-type>0</remote-type>
            <parent-name>[{escape(sheet_name)}]</parent-name>
            <remote-alias />
            <aggregation>Count</aggregation>
            <contains-null>true</contains-null>
            <attributes>
              <attribute datatype='integer' name='context'>0</attribute>
              <attribute datatype='string' name='gridOrigin'>&quot;{grid}&quot;</attribute>
              <attribute datatype='boolean' name='header'>true</attribute>
              <attribute datatype='integer' name='outcome'>6</attribute>
            </attributes>
          </metadata-record>
{chr(10).join(meta_recs)}
        </metadata-records>
      </connection>
      <aliases enabled='yes' />
{chr(10).join(ds_cols)}
      <column caption='{escape(sheet_name)}' datatype='table' name='[__tableau_internal_object_id__].[{obj_id}]' role='measure' type='quantitative' />
      <layout dim-ordering='alphabetic' measure-ordering='alphabetic' show-structure='true' />
{ds_style}
      <semantic-values>
        <semantic-value key='[Country].[Name]' value='&quot;United States&quot;' />
      </semantic-values>
      <object-graph>
        <objects>
          <object caption='{escape(sheet_name)}' id='{obj_id}'>
            <properties context=''>
              <relation connection='{conn_id}' name='{escape(sheet_name)}' table='[{escape(sheet_name)}$]' type='table'>
                <columns gridOrigin='{grid}' header='yes' outcome='6'>
{rel_cols_str}
                </columns>
              </relation>
            </properties>
          </object>
        </objects>
      </object-graph>
    </datasource>"""


def build_worksheet(
    name,
    title,
    ds_id,
    ds_deps_xml,
    rows_expr,
    cols_expr,
    mark_class="Automatic",
    encodings_xml="",
    filters_xml="",
    disaggregate=False,
    mark_color=None,
    show_labels=False,
    mark_opacity=None,
    ref_lines_xml="",
):
    pane_style_rules = []
    if mark_color:
        pane_style_rules.append(f"              <format attr='mark-color' value='{mark_color}' />")
    if mark_opacity is not None:
        pane_style_rules.append(f"              <format attr='mark-transparency' value='{mark_opacity}' />")
    if show_labels:
        pane_style_rules.append("              <format attr='mark-labels-show' value='true' />")
        pane_style_rules.append("              <format attr='mark-labels-cull' value='true' />")
    pane_style_block = ""
    if pane_style_rules:
        pane_style_block = f"""            <style>
              <style-rule element='mark'>
{chr(10).join(pane_style_rules)}
              </style-rule>
            </style>"""

    return f"""    <worksheet name='{escape(name)}'>
      <layout-options>
        <title>
          <formatted-text>
            <run bold='true' fontcolor='#0F172A' fontname='Tableau Semibold' fontsize='10'>{escape(title)}</run>
          </formatted-text>
        </title>
      </layout-options>
      <table>
        <view>
          <datasources>
            <datasource name='{ds_id}' />
          </datasources>
          <datasource-dependencies datasource='{ds_id}'>
{ds_deps_xml}
          </datasource-dependencies>
{filters_xml}
          <aggregation value='{"false" if disaggregate else "true"}' />
        </view>
        <style>
          <style-rule element='worksheet'>
            <format attr='font-family' value='Tableau Book' />
            <format attr='font-size' value='8.5' />
            <format attr='color' value='#334155' />
          </style-rule>
          <style-rule element='gridline'>
            <format attr='stroke-color' value='#E2E8F0' />
            <format attr='line-pattern-only' value='dotted' />
          </style-rule>
          <style-rule element='zeroline'>
            <format attr='stroke-color' value='#94A3B8' />
            <format attr='stroke-size' value='1' />
          </style-rule>
          <style-rule element='table'>
            <format attr='background-color' value='#FFFFFF' />
          </style-rule>
        </style>
        <panes>
          <pane selection-relaxation-option='selection-relaxation-allow'>
            <view>
              <breakdown value='auto' />
            </view>
            <mark class='{mark_class}' />
            <encodings>
{encodings_xml}
            </encodings>
{ref_lines_xml}
{pane_style_block}
          </pane>
        </panes>
        <rows>{escape(rows_expr)}</rows>
        <cols>{escape(cols_expr)}</cols>
      </table>
      <simple-id uuid='{new_uuid()}' />
    </worksheet>"""


def zstyle(bg="#FFFFFF", border="#E4E4E7", bw="1", pad="12", margin="6"):
    return f"""              <zone-style>
                <format attr='border-color' value='{border}' />
                <format attr='border-style' value='{"solid" if bw != "0" else "none"}' />
                <format attr='border-width' value='{bw}' />
                <format attr='margin' value='{margin}' />
                <format attr='padding' value='{pad}' />
                <format attr='background-color' value='{bg}' />
              </zone-style>"""


def main():
    sheets = [
        ("DASH_KPI", ("Income_group",)),
        ("DASH_RQ1_LONG", ("Income_group", "Sector", "Group_Sector", "Year")),
        ("DASH_RQ1_N", ("Income_group",)),
        ("DASH_RQ2", ("Level", "Decile")),
        ("DASH_RQ3", ("Sector", "Band", "Band_Order", "Income_group")),
        ("DASH_SCATTER_GROWTH", ("Country", "Year", "Income_group")),
        ("DASH_SCATTER_SECTOR", ("Country", "Year", "Income_group")),
    ]
    ds_ids = {}
    datasources_xml = []
    for sname, fdims in sheets:
        df = pd.read_excel(XLSX, sheet_name=sname)
        ds_id = f"federated.{uuid.uuid4().hex[:24]}"
        ds_ids[sname] = ds_id
        datasources_xml.append(build_excel_datasource(ds_id, sname, df, force_dims=fdims))

    ds_kpi = ds_ids["DASH_KPI"]
    ds_rq1 = ds_ids["DASH_RQ1_LONG"]
    ds_rq1n = ds_ids["DASH_RQ1_N"]
    ds_rq2 = ds_ids["DASH_RQ2"]
    ds_rq3 = ds_ids["DASH_RQ3"]
    ds_sg = ds_ids["DASH_SCATTER_GROWTH"]
    ds_ss = ds_ids["DASH_SCATTER_SECTOR"]

    worksheets_xml = [
        build_worksheet(
            name="1a. KPI Tiles",
            title="Share of Positive-Growth Years With No Fall in Unemployment (%)",
            ds_id=ds_kpi,
            ds_deps_xml="""            <column caption='Income group' datatype='string' name='[Income_group]' role='dimension' type='nominal' />
            <column caption='Pct Growth Years Decoupled' datatype='real' name='[Pct_Growth_Years_Decoupled]' role='measure' type='quantitative' />
            <column caption='Median Responsiveness' datatype='real' name='[Median_Responsiveness]' role='measure' type='quantitative' />
            <column caption='N Growth Years' datatype='integer' name='[N_Growth_Years]' role='measure' type='quantitative' />
            <column-instance column='[Income_group]' derivation='None' name='[none:Income_group:nk]' pivot='key' type='nominal' />
            <column-instance column='[Pct_Growth_Years_Decoupled]' derivation='Avg' name='[avg:Pct_Growth_Years_Decoupled:qk]' pivot='key' type='quantitative' />
            <column-instance column='[Median_Responsiveness]' derivation='Avg' name='[avg:Median_Responsiveness:qk]' pivot='key' type='quantitative' />
            <column-instance column='[N_Growth_Years]' derivation='Sum' name='[sum:N_Growth_Years:qk]' pivot='key' type='quantitative' />""",
            rows_expr=f"[{ds_kpi}].[avg:Pct_Growth_Years_Decoupled:qk]",
            cols_expr=f"[{ds_kpi}].[none:Income_group:nk]",
            mark_class="Bar",
            encodings_xml=f"""              <color column='[{ds_kpi}].[none:Income_group:nk]' />
              <text column='[{ds_kpi}].[avg:Pct_Growth_Years_Decoupled:qk]' />
              <lod column='[{ds_kpi}].[avg:Median_Responsiveness:qk]' />
              <lod column='[{ds_kpi}].[sum:N_Growth_Years:qk]' />""",
            show_labels=True,
        ),
        build_worksheet(
            name="1b. Decile Decoupling",
            title="Growth Years Without Unemployment Fall (%), Poorest (D01) to Richest (D10)",
            ds_id=ds_rq2,
            ds_deps_xml="""            <column caption='Level' datatype='string' name='[Level]' role='dimension' type='nominal' />
            <column caption='Pct Growth Years Decoupled' datatype='real' name='[Pct_Growth_Years_Decoupled]' role='measure' type='quantitative' />
            <column caption='Median Responsiveness' datatype='real' name='[Median_Responsiveness]' role='measure' type='quantitative' />
            <column-instance column='[Level]' derivation='None' name='[none:Level:nk]' pivot='key' type='nominal' />
            <column-instance column='[Pct_Growth_Years_Decoupled]' derivation='Avg' name='[avg:Pct_Growth_Years_Decoupled:qk]' pivot='key' type='quantitative' />
            <column-instance column='[Median_Responsiveness]' derivation='Avg' name='[avg:Median_Responsiveness:qk]' pivot='key' type='quantitative' />""",
            rows_expr=f"[{ds_rq2}].[avg:Pct_Growth_Years_Decoupled:qk]",
            cols_expr=f"[{ds_rq2}].[none:Level:nk]",
            mark_class="Line",
            encodings_xml=f"""              <text column='[{ds_rq2}].[avg:Pct_Growth_Years_Decoupled:qk]' />
              <lod column='[{ds_rq2}].[avg:Median_Responsiveness:qk]' />""",
            mark_color="#C2410C",
            show_labels=True,
        ),
        build_worksheet(
            name="2a. Q1 Sector Shifts",
            title="Employment Share by Income Group & Sector: 1991 (Grey) vs. 2022 (Teal)",
            ds_id=ds_rq1,
            ds_deps_xml="""            <column caption='Group Sector' datatype='string' name='[Group_Sector]' role='dimension' type='nominal' />
            <column caption='Income group' datatype='string' name='[Income_group]' role='dimension' type='nominal' />
            <column caption='Year' datatype='integer' name='[Year]' role='dimension' type='nominal' />
            <column caption='Share Pct' datatype='real' name='[Share_Pct]' role='measure' type='quantitative' />
            <column-instance column='[Group_Sector]' derivation='None' name='[none:Group_Sector:nk]' pivot='key' type='nominal' />
            <column-instance column='[Income_group]' derivation='None' name='[none:Income_group:nk]' pivot='key' type='nominal' />
            <column-instance column='[Year]' derivation='None' name='[none:Year:nk]' pivot='key' type='nominal' />
            <column-instance column='[Share_Pct]' derivation='Avg' name='[avg:Share_Pct:qk]' pivot='key' type='quantitative' />""",
            rows_expr=f"([{ds_rq1}].[none:Group_Sector:nk] / [{ds_rq1}].[none:Year:nk])",
            cols_expr=f"[{ds_rq1}].[avg:Share_Pct:qk]",
            mark_class="Bar",
            encodings_xml=f"""              <color column='[{ds_rq1}].[none:Year:nk]' />""",
            filters_xml=f"""          <filter class='categorical' column='[{ds_rq1}].[none:Income_group:nk]'>
            <groupfilter function='level-members' level='[none:Income_group:nk]' />
          </filter>""",
        ),
        build_worksheet(
            name="2b. Q1 Country Counts",
            title="Countries per Group in 2022 (Hover for 1991; Note Upper-Middle 24 to 47)",
            ds_id=ds_rq1n,
            ds_deps_xml="""            <column caption='Income group' datatype='string' name='[Income_group]' role='dimension' type='nominal' />
            <column caption='Countries 1991' datatype='integer' name='[Countries_1991]' role='measure' type='quantitative' />
            <column caption='Countries 2022' datatype='integer' name='[Countries_2022]' role='measure' type='quantitative' />
            <column-instance column='[Income_group]' derivation='None' name='[none:Income_group:nk]' pivot='key' type='nominal' />
            <column-instance column='[Countries_1991]' derivation='Sum' name='[sum:Countries_1991:qk]' pivot='key' type='quantitative' />
            <column-instance column='[Countries_2022]' derivation='Sum' name='[sum:Countries_2022:qk]' pivot='key' type='quantitative' />""",
            rows_expr=f"[{ds_rq1n}].[none:Income_group:nk]",
            cols_expr=f"[{ds_rq1n}].[sum:Countries_2022:qk]",
            mark_class="Bar",
            encodings_xml=f"""              <color column='[{ds_rq1n}].[none:Income_group:nk]' />
              <text column='[{ds_rq1n}].[sum:Countries_2022:qk]' />
              <lod column='[{ds_rq1n}].[sum:Countries_1991:qk]' />""",
            show_labels=True,
        ),
        build_worksheet(
            name="3a. Q2 Decile Trend",
            title="RQ2: Median Responsiveness (pp per 1% Growth) Across GDP-per-Capita Deciles",
            ds_id=ds_rq2,
            ds_deps_xml="""            <column caption='Level' datatype='string' name='[Level]' role='dimension' type='nominal' />
            <column caption='Median Responsiveness' datatype='real' name='[Median_Responsiveness]' role='measure' type='quantitative' />
            <column caption='Resp Q1' datatype='real' name='[Resp_Q1]' role='measure' type='quantitative' />
            <column caption='Resp Q3' datatype='real' name='[Resp_Q3]' role='measure' type='quantitative' />
            <column caption='N Resp' datatype='integer' name='[N_Resp]' role='measure' type='quantitative' />
            <column caption='Pct Growth Years Decoupled' datatype='real' name='[Pct_Growth_Years_Decoupled]' role='measure' type='quantitative' />
            <column-instance column='[Level]' derivation='None' name='[none:Level:nk]' pivot='key' type='nominal' />
            <column-instance column='[Median_Responsiveness]' derivation='Avg' name='[avg:Median_Responsiveness:qk]' pivot='key' type='quantitative' />
            <column-instance column='[Resp_Q1]' derivation='Avg' name='[avg:Resp_Q1:qk]' pivot='key' type='quantitative' />
            <column-instance column='[Resp_Q3]' derivation='Avg' name='[avg:Resp_Q3:qk]' pivot='key' type='quantitative' />
            <column-instance column='[N_Resp]' derivation='Sum' name='[sum:N_Resp:qk]' pivot='key' type='quantitative' />
            <column-instance column='[Pct_Growth_Years_Decoupled]' derivation='Avg' name='[avg:Pct_Growth_Years_Decoupled:qk]' pivot='key' type='quantitative' />""",
            rows_expr=f"[{ds_rq2}].[avg:Median_Responsiveness:qk]",
            cols_expr=f"[{ds_rq2}].[none:Level:nk]",
            mark_class="Line",
            encodings_xml=f"""              <text column='[{ds_rq2}].[avg:Median_Responsiveness:qk]' />
              <lod column='[{ds_rq2}].[avg:Resp_Q1:qk]' />
              <lod column='[{ds_rq2}].[avg:Resp_Q3:qk]' />
              <lod column='[{ds_rq2}].[sum:N_Resp:qk]' />
              <lod column='[{ds_rq2}].[avg:Pct_Growth_Years_Decoupled:qk]' />""",
            mark_color="#1D4ED8",
            show_labels=True,
        ),
        build_worksheet(
            name="4a. Q3 Services",
            title="RQ3 Services Share: Stronger Response in Richer Tiers",
            ds_id=ds_rq3,
            ds_deps_xml="""            <column caption='Sector' datatype='string' name='[Sector]' role='dimension' type='nominal' />
            <column caption='Band' datatype='string' name='[Band]' role='dimension' type='nominal' />
            <column caption='Income group' datatype='string' name='[Income_group]' role='dimension' type='nominal' />
            <column caption='Median Responsiveness' datatype='real' name='[Median_Responsiveness]' role='measure' type='quantitative' />
            <column caption='N' datatype='integer' name='[N]' role='measure' type='quantitative' />
            <column-instance column='[Sector]' derivation='None' name='[none:Sector:nk]' pivot='key' type='nominal' />
            <column-instance column='[Band]' derivation='None' name='[none:Band:nk]' pivot='key' type='nominal' />
            <column-instance column='[Income_group]' derivation='None' name='[none:Income_group:nk]' pivot='key' type='nominal' />
            <column-instance column='[Median_Responsiveness]' derivation='Avg' name='[avg:Median_Responsiveness:qk]' pivot='key' type='quantitative' />
            <column-instance column='[N]' derivation='Sum' name='[sum:N:qk]' pivot='key' type='quantitative' />""",
            rows_expr=f"[{ds_rq3}].[avg:Median_Responsiveness:qk]",
            cols_expr=f"[{ds_rq3}].[none:Band:nk]",
            mark_class="Line",
            encodings_xml=f"""              <color column='[{ds_rq3}].[none:Income_group:nk]' />
              <lod column='[{ds_rq3}].[sum:N:qk]' />""",
            filters_xml=f"""          <filter class='categorical' column='[{ds_rq3}].[none:Sector:nk]'>
            <groupfilter function='member' level='[none:Sector:nk]' member='&quot;Services&quot;' />
          </filter>
          <filter class='categorical' column='[{ds_rq3}].[none:Income_group:nk]'>
            <groupfilter function='level-members' level='[none:Income_group:nk]' />
          </filter>""",
        ),
        build_worksheet(
            name="4b. Q3 Industry",
            title="RQ3 Industry Share: Divergent Across Tiers",
            ds_id=ds_rq3,
            ds_deps_xml="""            <column caption='Sector' datatype='string' name='[Sector]' role='dimension' type='nominal' />
            <column caption='Band' datatype='string' name='[Band]' role='dimension' type='nominal' />
            <column caption='Income group' datatype='string' name='[Income_group]' role='dimension' type='nominal' />
            <column caption='Median Responsiveness' datatype='real' name='[Median_Responsiveness]' role='measure' type='quantitative' />
            <column caption='N' datatype='integer' name='[N]' role='measure' type='quantitative' />
            <column-instance column='[Sector]' derivation='None' name='[none:Sector:nk]' pivot='key' type='nominal' />
            <column-instance column='[Band]' derivation='None' name='[none:Band:nk]' pivot='key' type='nominal' />
            <column-instance column='[Income_group]' derivation='None' name='[none:Income_group:nk]' pivot='key' type='nominal' />
            <column-instance column='[Median_Responsiveness]' derivation='Avg' name='[avg:Median_Responsiveness:qk]' pivot='key' type='quantitative' />
            <column-instance column='[N]' derivation='Sum' name='[sum:N:qk]' pivot='key' type='quantitative' />""",
            rows_expr=f"[{ds_rq3}].[avg:Median_Responsiveness:qk]",
            cols_expr=f"[{ds_rq3}].[none:Band:nk]",
            mark_class="Line",
            encodings_xml=f"""              <color column='[{ds_rq3}].[none:Income_group:nk]' />
              <lod column='[{ds_rq3}].[sum:N:qk]' />""",
            filters_xml=f"""          <filter class='categorical' column='[{ds_rq3}].[none:Sector:nk]'>
            <groupfilter function='member' level='[none:Sector:nk]' member='&quot;Industry&quot;' />
          </filter>
          <filter class='categorical' column='[{ds_rq3}].[none:Income_group:nk]'>
            <groupfilter function='level-members' level='[none:Income_group:nk]' />
          </filter>""",
        ),
        build_worksheet(
            name="4c. Q3 Agriculture",
            title="RQ3 Agriculture Share: Lower Response in Agrarian Tiers",
            ds_id=ds_rq3,
            ds_deps_xml="""            <column caption='Sector' datatype='string' name='[Sector]' role='dimension' type='nominal' />
            <column caption='Band' datatype='string' name='[Band]' role='dimension' type='nominal' />
            <column caption='Income group' datatype='string' name='[Income_group]' role='dimension' type='nominal' />
            <column caption='Median Responsiveness' datatype='real' name='[Median_Responsiveness]' role='measure' type='quantitative' />
            <column caption='N' datatype='integer' name='[N]' role='measure' type='quantitative' />
            <column-instance column='[Sector]' derivation='None' name='[none:Sector:nk]' pivot='key' type='nominal' />
            <column-instance column='[Band]' derivation='None' name='[none:Band:nk]' pivot='key' type='nominal' />
            <column-instance column='[Income_group]' derivation='None' name='[none:Income_group:nk]' pivot='key' type='nominal' />
            <column-instance column='[Median_Responsiveness]' derivation='Avg' name='[avg:Median_Responsiveness:qk]' pivot='key' type='quantitative' />
            <column-instance column='[N]' derivation='Sum' name='[sum:N:qk]' pivot='key' type='quantitative' />""",
            rows_expr=f"[{ds_rq3}].[avg:Median_Responsiveness:qk]",
            cols_expr=f"[{ds_rq3}].[none:Band:nk]",
            mark_class="Line",
            encodings_xml=f"""              <color column='[{ds_rq3}].[none:Income_group:nk]' />
              <lod column='[{ds_rq3}].[sum:N:qk]' />""",
            filters_xml=f"""          <filter class='categorical' column='[{ds_rq3}].[none:Sector:nk]'>
            <groupfilter function='member' level='[none:Sector:nk]' member='&quot;Agriculture&quot;' />
          </filter>
          <filter class='categorical' column='[{ds_rq3}].[none:Income_group:nk]'>
            <groupfilter function='level-members' level='[none:Income_group:nk]' />
          </filter>""",
        ),
        build_worksheet(
            name="5. Fig 1 Scatter",
            title="Country-Year Cloud: Real GDP Growth (%) vs. Unemployment Change (pp) — 95.8% Shown",
            ds_id=ds_sg,
            ds_deps_xml="""            <column caption='Country' datatype='string' name='[Country]' role='dimension' type='nominal' />
            <column caption='Year' datatype='integer' name='[Year]' role='dimension' type='nominal' />
            <column caption='Income group' datatype='string' name='[Income_group]' role='dimension' type='nominal' />
            <column caption='Growth' datatype='real' name='[Growth]' role='measure' type='quantitative' />
            <column caption='dU' datatype='real' name='[dU]' role='measure' type='quantitative' />
            <column-instance column='[Country]' derivation='None' name='[none:Country:nk]' pivot='key' type='nominal' />
            <column-instance column='[Year]' derivation='None' name='[none:Year:nk]' pivot='key' type='nominal' />
            <column-instance column='[Income_group]' derivation='None' name='[none:Income_group:nk]' pivot='key' type='nominal' />
            <column-instance column='[Growth]' derivation='None' name='[none:Growth:qk]' pivot='key' type='quantitative' />
            <column-instance column='[dU]' derivation='None' name='[none:dU:qk]' pivot='key' type='quantitative' />""",
            rows_expr=f"[{ds_sg}].[none:dU:qk]",
            cols_expr=f"[{ds_sg}].[none:Growth:qk]",
            mark_class="Circle",
            encodings_xml=f"""              <color column='[{ds_sg}].[none:Income_group:nk]' />
              <lod column='[{ds_sg}].[none:Country:nk]' />
              <lod column='[{ds_sg}].[none:Year:nk]' />""",
            filters_xml=f"""          <filter class='categorical' column='[{ds_sg}].[none:Income_group:nk]'>
            <groupfilter function='level-members' level='[none:Income_group:nk]' />
          </filter>""",
            disaggregate=True,
            mark_opacity="160",
        ),
    ]

    # Unslopped Tiled (layout-flow) dashboards: calm paper chrome, clear hierarchy, auto-adjusting containers
    dash_public = f"""    <dashboard enable-sort-zone-taborder='true' name='General Public — At a Glance'>
      <style>
        <style-rule element='dash-text'>
          <format attr='font-family' value='Tableau Book' />
        </style-rule>
      </style>
      <size maxheight='860' maxwidth='1360' minheight='860' minwidth='1360' />
      <zones>
        <zone h='100000' id='1' type-v2='layout-basic' w='100000' x='0' y='0'>
          <zone h='98000' id='2' param='vert' type-v2='layout-flow' w='98400' x='800' y='1000'>
            <zone forceUpdate='true' h='13500' id='3' type-v2='text' w='98400' x='800' y='1000'>
              <formatted-text>
                <run fontcolor='#71717A' fontname='Tableau Book' fontsize='9'>General public overview · UN SDG 8 · 183 economies, 1991–2022</run>
                <run bold='true' fontcolor='#18181B' fontname='Tableau Semibold' fontsize='16'>&#10;In 42.8% of economic growth years, unemployment did not fall</run>
                <run fontcolor='#52525B' fontname='Tableau Book' fontsize='10'>&#10;Lower-income economies experience growth without falling unemployment most often: 49.6% in low-income vs. 35.5% in high-income economies</run>
              </formatted-text>
{zstyle(bg="#F7F7F5", border="#E4E4E7", bw="0", pad="8", margin="4")}
            </zone>
            <zone h='33000' id='4' name='1a. KPI Tiles' w='98400' x='800' y='14500'>
{zstyle()}
            </zone>
            <zone h='47000' id='5' name='1b. Decile Decoupling' w='98400' x='800' y='47500'>
{zstyle()}
            </zone>
            <zone forceUpdate='true' h='4500' id='8' type-v2='text' w='98400' x='800' y='94500'>
              <formatted-text>
                <run fontcolor='#71717A' fontname='Tableau Book' fontsize='8'>Source: World Bank World Development Indicators via Kaggle (Sharma, 2025) and World Bank Historical Income Classification (2026) · Group 5</run>
              </formatted-text>
{zstyle(bg="#F7F7F5", border="#F7F7F5", bw="0", pad="4", margin="2")}
            </zone>
          </zone>
          <zone-style>
            <format attr='background-color' value='#F7F7F5' />
            <format attr='margin' value='6' />
          </zone-style>
        </zone>
      </zones>
      <simple-id uuid='{new_uuid()}' />
    </dashboard>"""

    dash_policy = f"""    <dashboard enable-sort-zone-taborder='true' name='Government Policymakers — Deep Dive'>
      <style>
        <style-rule element='dash-text'>
          <format attr='font-family' value='Tableau Book' />
        </style-rule>
      </style>
      <size maxheight='1220' maxwidth='1360' minheight='1220' minwidth='1360' />
      <zones>
        <zone h='100000' id='1' type-v2='layout-basic' w='100000' x='0' y='0'>
          <zone h='98400' id='2' param='vert' type-v2='layout-flow' w='98400' x='800' y='800'>
            <zone forceUpdate='true' h='10500' id='3' type-v2='text' w='98400' x='800' y='800'>
              <formatted-text>
                <run fontcolor='#71717A' fontname='Tableau Book' fontsize='9'>Government policymakers · Structural diagnostics (RQ1–RQ3) · 183 economies, 1991–2022</run>
                <run bold='true' fontcolor='#18181B' fontname='Tableau Semibold' fontsize='16'>&#10;Responsiveness rises with income and services share, with no stable weakening threshold</run>
                <run fontcolor='#52525B' fontname='Tableau Book' fontsize='9'>&#10;Row 1 (RQ1): Sectoral shifts and group counts (fixed 1991 upper-middle agriculture fell 13.5% to 7.9%) · Row 2 (RQ2): Decile gradient and Fig. 1 scatter (95.8% shown) · Row 3 (RQ3): 20-pp sector bands (N &lt; 20 excluded)</run>
              </formatted-text>
{zstyle(bg="#F7F7F5", border="#E4E4E7", bw="0", pad="8", margin="4")}
            </zone>
            <zone h='28000' id='4' param='horz' type-v2='layout-flow' w='98400' x='800' y='11300'>
              <zone h='28000' id='5' name='2a. Q1 Sector Shifts' w='66800' x='800' y='11300'>
{zstyle()}
              </zone>
              <zone h='28000' id='6' name='2b. Q1 Country Counts' w='31600' x='67600' y='11300'>
{zstyle()}
              </zone>
            </zone>
            <zone h='28000' id='7' param='horz' type-v2='layout-flow' w='98400' x='800' y='39300'>
              <zone h='28000' id='8' name='3a. Q2 Decile Trend' w='44000' x='800' y='39300'>
{zstyle()}
              </zone>
              <zone h='28000' id='9' name='5. Fig 1 Scatter' w='38400' x='44800' y='39300'>
{zstyle()}
              </zone>
              <zone h='28000' id='10' mode='checkdropdown' name='5. Fig 1 Scatter' param='[{ds_sg}].[none:Income_group:nk]' type-v2='filter' w='16000' x='83200' y='39300'>
{zstyle()}
              </zone>
            </zone>
            <zone h='28000' id='11' param='horz' type-v2='layout-flow' w='98400' x='800' y='67300'>
              <zone h='28000' id='12' name='4a. Q3 Services' w='27500' x='800' y='67300'>
{zstyle()}
              </zone>
              <zone h='28000' id='13' name='4b. Q3 Industry' w='27500' x='28300' y='67300'>
{zstyle()}
              </zone>
              <zone h='28000' id='14' name='4c. Q3 Agriculture' w='27400' x='55800' y='67300'>
{zstyle()}
              </zone>
              <zone h='28000' id='15' mode='checkdropdown' name='4a. Q3 Services' param='[{ds_rq3}].[none:Income_group:nk]' type-v2='filter' w='16000' x='83200' y='67300'>
{zstyle()}
              </zone>
            </zone>
            <zone forceUpdate='true' h='3900' id='16' type-v2='text' w='98400' x='800' y='95300'>
              <formatted-text>
                <run fontcolor='#71717A' fontname='Tableau Book' fontsize='8'>Source: World Bank World Development Indicators via Kaggle (Sharma, 2025) and World Bank Historical Income Classification (2026) · Two-way FE breakpoint test: no stable weakening threshold · Group 5</run>
              </formatted-text>
{zstyle(bg="#F7F7F5", border="#F7F7F5", bw="0", pad="4", margin="2")}
            </zone>
          </zone>
          <zone-style>
            <format attr='background-color' value='#F7F7F5' />
            <format attr='margin' value='6' />
          </zone-style>
        </zone>
      </zones>
      <simple-id uuid='{new_uuid()}' />
    </dashboard>"""

    ws_names = [
        "1a. KPI Tiles",
        "1b. Decile Decoupling",
        "2a. Q1 Sector Shifts",
        "2b. Q1 Country Counts",
        "3a. Q2 Decile Trend",
        "4a. Q3 Services",
        "4b. Q3 Industry",
        "4c. Q3 Agriculture",
        "5. Fig 1 Scatter",
    ]
    db_specs = [
        ("General Public — At a Glance", ["1a. KPI Tiles", "1b. Decile Decoupling"]),
        (
            "Government Policymakers — Deep Dive",
            [
                "2a. Q1 Sector Shifts",
                "2b. Q1 Country Counts",
                "3a. Q2 Decile Trend",
                "5. Fig 1 Scatter",
                "4a. Q3 Services",
                "4b. Q3 Industry",
                "4c. Q3 Agriculture",
            ],
        ),
    ]

    ws_windows = "\n".join(
        f"""    <window class='worksheet' hidden='true' name='{escape(w)}'>
      <cards>
        <edge name='left'>
          <strip size='160'>
            <card type='pages' />
            <card type='filters' />
            <card type='marks' />
          </strip>
        </edge>
        <edge name='top'>
          <strip size='2147483647'>
            <card type='columns' />
          </strip>
          <strip size='2147483647'>
            <card type='rows' />
          </strip>
          <strip size='31'>
            <card type='title' />
          </strip>
        </edge>
      </cards>
      <simple-id uuid='{new_uuid()}' />
    </window>"""
        for w in ws_names
    )

    db_windows = "\n".join(
        f"""    <window class='dashboard'{" maximized='true'" if i == 0 else ""} name='{escape(d)}'>
      <viewpoints>
{chr(10).join(f"        <viewpoint name='{escape(s)}'><zoom type='entire-view' /></viewpoint>" for s in s_list)}
      </viewpoints>
      <active id='-1' />
      <simple-id uuid='{new_uuid()}' />
    </window>"""
        for i, (d, s_list) in enumerate(db_specs)
    )

    twb = f"""<?xml version='1.0' encoding='utf-8' ?>

<!-- build 20262.26.1022.1144 -->
<workbook original-version='18.1' source-build='2026.2.4 (20262.26.1022.1144)' source-platform='win' version='18.1' xmlns:user='http://www.tableausoftware.com/xml/user'>
  <document-format-change-manifest>
    <AccessibleZoneTabOrder />
    <AnimationOnByDefault />
    <AutoCreateAndUpdateDSDPhoneLayouts />
    <MarkAnimation />
    <ObjectModelEncapsulateLegacy />
    <ObjectModelTableType />
    <SchemaViewerObjectModel />
    <SetMembershipControl />
    <SheetIdentifierTracking />
    <WindowsPersistSimpleIdentifiers />
  </document-format-change-manifest>
  <preferences>
    <preference name='ui.encoding.shelf.height' value='24' />
    <preference name='ui.shelf.height' value='26' />
  </preferences>
  <datasources>
{chr(10).join(datasources_xml)}
  </datasources>
  <worksheets>
{chr(10).join(worksheets_xml)}
  </worksheets>
  <dashboards>
{dash_public}
{dash_policy}
  </dashboards>
  <windows source-height='30'>
{ws_windows}
{db_windows}
  </windows>
</workbook>
"""
    with open(OUT_TWB, "w", encoding="utf-8") as f:
        f.write(twb)
    print(f"Wrote {OUT_TWB} ({os.path.getsize(OUT_TWB)} bytes)")


if __name__ == "__main__":
    main()
