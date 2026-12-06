"""
Build visualizations/Group5_SAS_Mirror_Dashboard.twb: a Tableau 2026.2 mirror of the
SAS Viya report "Growth Without Jobs - Group 5 Dashboard" (same 6 pages, same numbers).

Data: data/processed/Group5_Tableau_Dashboard_Data.xlsx (exported from the SAS DASH_* tables).
Design: one dashboard per SAS page (1280x800), a navy header with the page's answer, white
cards on a light canvas, the SAS Viya income-group colors used everywhere, readable field
captions/number formats, tooltips, legends, and income-group filters on the pages colored by group.
"""

import os
import uuid
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

import pandas as pd

XLSX = "C:/Documents/Compsci/CSELEC3C/Project/ProjectProposal/data/processed/Group5_Tableau_Dashboard_Data.xlsx"
OUT_TWB = r"C:\Documents\Compsci\CSELEC3C\Project\ProjectProposal\visualizations\Group5_SAS_Mirror_Dashboard.twb"

# ---------- theme ----------
# Chrome matches the Group 5 Canva deck: warm paper #F6F4F1, white cards, sage #5C7252, near-black text
INK, BODY, MUTED, HAIR, CANVAS, CARD = "#1C1C1A", "#3D3D3A", "#6B6B66", "#E6E4E1", "#F6F4F1", "#FFFFFF"
SAGE = "#5C7252"
HEADER_BG, HEADER_EYEBROW, HEADER_TITLE, HEADER_BODY = CANVAS, SAGE, INK, BODY
# Data colors stay as in the SAS Viya report (and the slides that show it)
ACCENT = "#3B7DDD"
# Same hue order as the SAS Viya report: low = blue, lower-middle = orange, upper-middle = green, high = pink
IG_COLORS = {
    "0. All economies": SAGE,
    "1. Low income": "#3B7DDD",
    "2. Lower-middle": "#E8833A",
    "3. Upper-middle": "#2A9D8F",
    "4. High income": "#C2549D",
}
YEAR_COLORS = {1991: "#3B7DDD", 2022: "#E8833A"}  # SAS: 1991 blue, 2022 orange
W_PX, H_PX = 1280, 800
SOURCE = ("Source: World Bank WDI series via Kaggle (Sharma, 2025); World Bank historical income "
          "classification. 183 economies, 1991-2022.  ·  Group 5  ·  Tableau mirror of the SAS Viya report")

PCT1 = 'n#,##0.0&quot;%&quot;;-#,##0.0&quot;%&quot;'
DEC3 = "n#,##0.000;-#,##0.000"
DEC2 = "n#,##0.00;-#,##0.00"
INT = "n#,##0;-#,##0"

# Captions follow the SAS Viya labels; formats are Tableau default-format strings.
COLUMN_META = {
    "Income_group": ("Income group", None),
    "Median_Responsiveness": ("Median responsiveness (pp per 1% growth)", DEC3),
    "Pct_Growth_Years_Decoupled": ("No fall in unemployment (%)", PCT1),
    "N_Resp": ("Country-years (n)", INT),
    "N_Growth_Years": ("Growth years (n)", INT),
    "Sector": ("Sector", None),
    "Group_Sector": ("Income group: sector", None),
    "Year": ("Year", None),
    "Share_Pct": ("Share of employment (%)", PCT1),
    "Countries_1991": ("Countries in 1991", INT),
    "Countries_2022": ("Countries in 2022", INT),
    "Decile": ("Decile", None),
    "Level": ("GDP per capita level (decile, 2015 USD)", None),
    "GDPpc_Min": ("GDP per capita min (2015 USD)", INT),
    "GDPpc_Max": ("GDP per capita max (2015 USD)", INT),
    "GDPpc_Median": ("GDP per capita median (2015 USD)", INT),
    "Resp_Q1": ("25th percentile", DEC3),
    "Resp_Q3": ("75th percentile", DEC3),
    "Band_Order": ("Band order", None),
    "Band": ("Share of jobs in the sector", None),
    "N": ("Country-years (n)", INT),
    "Country": ("Country", None),
    "Growth": ("Real GDP growth (%)", PCT1),
    "dU": ("Change in unemployment (pp)", DEC2),
    "Agri": ("Agriculture share of jobs (%)", PCT1),
    "Ind": ("Industry share of jobs (%)", PCT1),
    "Serv": ("Services share of jobs (%)", PCT1),
    "Resp": ("Responsiveness (pp per 1% growth)", DEC3),
}
SHEET_OVERRIDES = {  # same column, different SAS label on a given page
    ("DASH_RQ2", "Pct_Growth_Years_Decoupled"): "Growth years where unemployment did not fall (%)",
}
FORMAT_OVERRIDES = {  # SAS key-value tiles show whole numbers (43, 50, 48, 36, 35)
    ("DASH_KPI", "Pct_Growth_Years_Decoupled"): 'n#,##0;-#,##0',
}
DIMS = {"Income_group", "Sector", "Group_Sector", "Year", "Decile", "Level", "Band", "Band_Order", "Country"}
ORDINAL = {"Year", "Decile", "Band_Order"}


def qa(s):
    """Escape for a single-quoted XML attribute."""
    return escape(str(s), {"'": "&apos;"})


def new_uuid():
    return "{" + str(uuid.uuid4()).upper() + "}"


def excel_col_letter(n_cols):
    return chr(ord("A") + n_cols - 1)


def col_types(series):
    if pd.api.types.is_integer_dtype(series):
        return "integer", "20", "I8"
    if pd.api.types.is_float_dtype(series):
        return "real", "5", "R8"
    return "string", "130", "WSTR"


# ---------- datasources ----------
class DS:
    def __init__(self, sheet, df):
        self.sheet = sheet
        self.df = df
        self.id = f"federated.{uuid.uuid4().hex[:24]}"
        self.caption = f"{sheet} (Group5_Tableau_Dashboard_Data)"
        self.cols = {}
        for col in df.columns:
            dt = col_types(df[col])[0]
            cap, fmt = COLUMN_META.get(col, (col.replace("_", " "), None))
            cap = SHEET_OVERRIDES.get((sheet, col), cap)
            fmt = FORMAT_OVERRIDES.get((sheet, col), fmt)
            if col in DIMS:
                role, typ = "dimension", ("ordinal" if col in ORDINAL else "nominal")
                fmt = None
            else:
                role, typ = "measure", "quantitative"
            self.cols[col] = dict(caption=cap, datatype=dt, role=role, type=typ, fmt=fmt)

    def column_xml(self, col, indent):
        c = self.cols[col]
        fmt = f" default-format='{c['fmt']}'" if c["fmt"] else ""
        return (f"{indent}<column caption='{qa(c['caption'])}' datatype='{c['datatype']}'{fmt} "
                f"name='[{qa(col)}]' role='{c['role']}' type='{c['type']}' />")

    def inst(self, col, deriv="None"):
        """Instance name like [none:Level:nk] / [avg:X:qk]; deriv None|Avg|Sum."""
        c = self.cols[col]
        if deriv == "None":
            suffix = {"nominal": "nk", "ordinal": "ok", "quantitative": "qk"}[c["type"]]
            return f"[none:{col}:{suffix}]"
        return f"[{deriv.lower()}:{col}:qk]"

    def ref(self, col, deriv="None"):
        return f"[{self.id}].{self.inst(col, deriv)}"

    def instance_xml(self, col, deriv, indent):
        c = self.cols[col]
        typ = c["type"] if deriv == "None" else "quantitative"
        return (f"{indent}<column-instance column='[{qa(col)}]' derivation='{deriv}' "
                f"name='{qa(self.inst(col, deriv))}' pivot='key' type='{typ}' />")

    def deps_xml(self, uses, indent="            "):
        cols = sorted({c for c, _ in uses})
        out = [self.column_xml(c, indent) for c in cols]
        out += [self.instance_xml(c, d, indent) for c, d in sorted(set(uses))]
        return "\n".join(out)

    def xml(self):
        df, sheet = self.df, self.sheet
        conn_id = f"excel-direct.{uuid.uuid4().hex[:24]}"
        obj_id = f"{sheet.replace('_', '!')}_{uuid.uuid4().hex.upper()}"
        last = excel_col_letter(len(df.columns))
        grid = f"A1:{last}{len(df)+1}:no:A1:{last}{len(df)+1}:0"
        rel_cols, meta = [], []
        for i, col in enumerate(df.columns):
            dt, rtype, dbg = col_types(df[col])
            agg = "Count" if dt == "string" else "Sum"
            rel_cols.append(f"            <column datatype='{dt}' name='{qa(col)}' ordinal='{i}' />")
            prec = "\n            <precision>15</precision>" if dt == "real" else ""
            coll = "\n            <collation flag='1' name='LEN_RUS_S2' />" if dt == "string" else ""
            meta.append(f"""          <metadata-record class='column'>
            <remote-name>{escape(col)}</remote-name>
            <remote-type>{rtype}</remote-type>
            <local-name>[{escape(col)}]</local-name>
            <parent-name>[{escape(sheet)}]</parent-name>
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
        # Tableau drops a datasource palette unless the colored field also has a datasource-level
        # column-instance (that is how Tableau itself saves it).
        palette_cols = [c for c in ("Income_group", "Year") if c in df.columns
                        and (c == "Income_group" or sheet == "DASH_RQ1_LONG")]
        ds_instances = "\n".join(self.instance_xml(c, "None", "      ") for c in palette_cols)
        palettes = []
        if "Income_group" in df.columns:
            palettes.append(palette_xml(self.inst("Income_group"),
                                        {f"&quot;{k}&quot;": v for k, v in IG_COLORS.items()
                                         if k in set(df["Income_group"])}))
        if sheet == "DASH_RQ1_LONG":
            palettes.append(palette_xml(self.inst("Year"), {str(k): v for k, v in YEAR_COLORS.items()}))
        style = ""
        if palettes:
            style = ("      <style>\n        <style-rule element='mark'>\n" + "\n".join(palettes)
                     + "\n        </style-rule>\n      </style>")
        rel = "\n".join(rel_cols)
        ds_cols = "\n".join(self.column_xml(c, "      ") for c in df.columns)
        return f"""    <datasource caption='{qa(self.caption)}' inline='true' name='{self.id}' version='18.1'>
      <connection class='federated'>
        <named-connections>
          <named-connection caption='Group5_Tableau_Dashboard_Data' name='{conn_id}'>
            <connection class='excel-direct' cleaning='no' compat='no' dataRefreshTime='' filename='{qa(XLSX)}' interpretationMode='0' password='' server='' validate='no' />
          </named-connection>
        </named-connections>
        <relation connection='{conn_id}' name='{qa(sheet)}' table='[{qa(sheet)}$]' type='table'>
          <columns gridOrigin='{grid}' header='yes' outcome='6'>
{rel}
          </columns>
        </relation>
        <metadata-records>
          <metadata-record class='capability'>
            <remote-name />
            <remote-type>0</remote-type>
            <parent-name>[{escape(sheet)}]</parent-name>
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
{chr(10).join(meta)}
        </metadata-records>
      </connection>
      <aliases enabled='yes' />
{ds_cols}
      <column caption='{qa(sheet)}' datatype='table' name='[__tableau_internal_object_id__].[{obj_id}]' role='measure' type='quantitative' />
{ds_instances}
      <layout dim-ordering='alphabetic' measure-ordering='alphabetic' show-structure='true' />
{style}
      <semantic-values>
        <semantic-value key='[Country].[Name]' value='&quot;United States&quot;' />
      </semantic-values>
      <object-graph>
        <objects>
          <object caption='{qa(sheet)}' id='{obj_id}'>
            <properties context=''>
              <relation connection='{conn_id}' name='{qa(sheet)}' table='[{qa(sheet)}$]' type='table'>
                <columns gridOrigin='{grid}' header='yes' outcome='6'>
{rel}
                </columns>
              </relation>
            </properties>
          </object>
        </objects>
      </object-graph>
    </datasource>"""


def palette_xml(field, mapping):
    maps = "\n".join(f"            <map to='{v.lower()}'>\n              <bucket>{k}</bucket>\n            </map>"
                     for k, v in mapping.items())
    return f"          <encoding attr='color' field='{qa(field)}' type='palette'>\n{maps}\n          </encoding>"


# ---------- worksheets ----------
def tooltip_xml(lines):
    """lines: list of (label, field_ref). First item with label None is the bold heading."""
    runs = []
    for i, (label, ref) in enumerate(lines):
        nl = "&#10;" if i else ""
        if label is None:
            runs.append(f"                <run bold='true' fontcolor='{INK}' fontsize='10'><![CDATA[<{ref}>]]></run>")
        else:
            runs.append(f"                <run fontcolor='{MUTED}'>{nl}{escape(label)}:&#9;</run>")
            runs.append(f"                <run bold='true' fontcolor='{INK}'><![CDATA[<{ref}>]]></run>")
    return ("            <customized-tooltip>\n              <formatted-text>\n" + "\n".join(runs)
            + "\n              </formatted-text>\n            </customized-tooltip>")


def worksheet(name, title, ds, uses, rows, cols, mark, encodings, tooltip=None, filters="",
              slices=(), disaggregate=False, mark_style=(), extra_style="", manual_sort=""):
    enc = "\n".join(f"              <{kind} column='{qa(ref)}' />" for kind, ref in encodings)
    slices_xml = ""
    if slices:
        slices_xml = ("          <slices>\n" + "\n".join(f"            <column>{escape(s)}</column>" for s in slices)
                      + "\n          </slices>")
    mstyle = ""
    if mark_style:
        mstyle = ("            <style>\n              <style-rule element='mark'>\n"
                  + "\n".join(f"                <format attr='{a}' value='{v}' />" for a, v in mark_style)
                  + "\n              </style-rule>\n            </style>")
    rows_xml = f"<rows>{escape(rows)}</rows>" if rows else "<rows />"
    cols_xml = f"<cols>{escape(cols)}</cols>" if cols else "<cols />"
    return f"""    <worksheet name='{qa(name)}'>
      <layout-options>
        <title>
          <formatted-text>
            <run bold='true' fontcolor='{INK}' fontname='Tableau Semibold' fontsize='11'>{escape(title)}</run>
          </formatted-text>
        </title>
      </layout-options>
      <table>
        <view>
          <datasources>
            <datasource caption='{qa(ds.caption)}' name='{ds.id}' />
          </datasources>
          <datasource-dependencies datasource='{ds.id}'>
{ds.deps_xml(uses)}
          </datasource-dependencies>
{filters}{manual_sort}{slices_xml}
          <aggregation value='{"false" if disaggregate else "true"}' />
        </view>
        <style>
          <style-rule element='table'>
            <format attr='background-color' value='{CARD}' />
          </style-rule>
          <style-rule element='worksheet'>
            <format attr='font-family' value='Tableau Book' />
            <format attr='font-size' value='9' />
            <format attr='color' value='{BODY}' />
          </style-rule>
          <style-rule element='gridline'>
            <format attr='stroke-color' value='{HAIR}' />
            <format attr='line-pattern-only' value='dotted' />
          </style-rule>
          <style-rule element='zeroline'>
            <format attr='stroke-color' value='#94A3B8' />
            <format attr='stroke-size' value='1' />
          </style-rule>
{extra_style}
        </style>
        <panes>
          <pane selection-relaxation-option='selection-relaxation-allow'>
            <view>
              <breakdown value='auto' />
            </view>
            <mark class='{mark}' />
            <encodings>
{enc}
            </encodings>
{tooltip_xml(tooltip) if tooltip else ""}
{mstyle}
          </pane>
        </panes>
        {rows_xml}
        {cols_xml}
      </table>
      <simple-id uuid='{new_uuid()}' />
    </worksheet>"""


def axis_rule(items):
    """items: (field_ref, scope, title, min, max) -> axis style rule."""
    out = ["          <style-rule element='axis'>"]
    for ref, scope, title, lo, hi in items:
        out.append(f"            <format attr='title' class='0' field='{qa(ref)}' scope='{scope}' value='{qa(title)}' />")
        if lo is not None:
            out.append(f"            <encoding attr='space' class='0' field='{qa(ref)}' field-type='quantitative' "
                       f"max='{hi}' min='{lo}' range-type='fixed' scope='{scope}' type='space' />")
    out.append("          </style-rule>")
    return "\n".join(out)


def rule(element, formats):
    """formats: (attr, value, field_ref or None, scope or None)."""
    lines = [f"          <style-rule element='{element}'>"]
    for attr, value, field, scope in formats:
        f = f" field='{qa(field)}'" if field else ""
        s = f" scope='{scope}'" if scope else ""
        lines.append(f"            <format attr='{attr}'{f}{s} value='{qa(value)}' />")
    lines.append("          </style-rule>")
    return "\n".join(lines)


def member_filter(ds, col, member):
    return (f"          <filter class='categorical' column='[{ds.id}].{ds.inst(col)}'>\n"
            f"            <groupfilter function='member' level='{ds.inst(col)}' member='&quot;{qa(member)}&quot;' />\n"
            f"          </filter>\n")


def all_members_filter(ds, col):
    return (f"          <filter class='categorical' column='[{ds.id}].{ds.inst(col)}'>\n"
            f"            <groupfilter function='level-members' level='{ds.inst(col)}' />\n"
            f"          </filter>\n")


def measure_table(ds, measure_refs):
    """Measure Names filter + manual sort (pattern copied from Tableau's Superstore sample)."""
    members = "\n".join(f"              <groupfilter function='member' level='[:Measure Names]' member='&quot;{qa(r)}&quot;' />"
                        for r in measure_refs)
    buckets = "\n".join(f"              <bucket>&quot;{escape(r)}&quot;</bucket>" for r in measure_refs)
    filt = (f"          <filter class='categorical' column='[{ds.id}].[:Measure Names]'>\n"
            f"            <groupfilter function='union' user:op='manual'>\n{members}\n            </groupfilter>\n"
            f"          </filter>\n")
    sort = (f"          <manual-sort column='[{ds.id}].[:Measure Names]' direction='ASC'>\n"
            f"            <dictionary>\n{buckets}\n            </dictionary>\n          </manual-sort>\n")
    return filt, sort



TABLE_STYLE = lambda header_fields: "\n".join([  # noqa: E731
    rule("worksheet", [("display-field-labels", "false", None, "cols")]),
    rule("pane", [("band-color", "#F8FAFC", None, "rows")]),
    rule("table-div", [("line-visibility", "off", None, "cols"), ("stroke-color", HAIR, None, "rows")]),
    rule("label", [(a, v, f, None) for f in header_fields for a, v in (("font-weight", "bold"), ("color", INK))]),
])


def build_worksheets(d):
    kpi, rq1, rq1n, rq2, rq3, sg, ss = (d[k] for k in ("DASH_KPI", "DASH_RQ1_LONG", "DASH_RQ1_N", "DASH_RQ2",
                                                      "DASH_RQ3", "DASH_SCATTER_GROWTH", "DASH_SCATTER_SECTOR"))
    # Like the SAS charts: no data labels (values are in the tooltips and tables)
    line_marks = [("mark-color", ACCENT), ("mark-markers-mode", "all")]
    ws = []

    # Page 1
    ws.append(worksheet(
        "1a. KPI Tiles", "No fall in unemployment (%): share of growth years, by income group", kpi,
        [("Income_group", "None"), ("Pct_Growth_Years_Decoupled", "Avg"), ("N_Growth_Years", "Sum"),
         ("Median_Responsiveness", "Avg")],
        rows="", cols=kpi.ref("Income_group"), mark="Automatic",
        encodings=[("color", kpi.ref("Income_group")), ("text", kpi.ref("Pct_Growth_Years_Decoupled", "Avg")),
                   ("tooltip", kpi.ref("N_Growth_Years", "Sum")), ("tooltip", kpi.ref("Median_Responsiveness", "Avg"))],
        tooltip=[(None, kpi.ref("Income_group")),
                 ("No fall in unemployment", kpi.ref("Pct_Growth_Years_Decoupled", "Avg")),
                 ("Growth years counted", kpi.ref("N_Growth_Years", "Sum")),
                 ("Median responsiveness", kpi.ref("Median_Responsiveness", "Avg"))],
        extra_style="\n".join([
            rule("cell", [("font-size", "28", kpi.ref("Pct_Growth_Years_Decoupled", "Avg"), None),
                          ("font-weight", "bold", kpi.ref("Pct_Growth_Years_Decoupled", "Avg"), None),
                          ("text-align", "center", kpi.ref("Pct_Growth_Years_Decoupled", "Avg"), None)]),
            rule("label", [("font-size", "10", kpi.ref("Income_group"), None),
                           ("color", BODY, kpi.ref("Income_group"), None),
                           ("text-align", "center", kpi.ref("Income_group"), None)]),
            rule("worksheet", [("display-field-labels", "false", None, "cols")]),
            rule("table-div", [("line-visibility", "off", None, "cols"), ("line-visibility", "off", None, "rows")]),
        ])))
    ws.append(worksheet(
        "1b. Decile Decoupling", "Growth years with no fall in unemployment (%), poorest tenth (D01) to richest (D10)",
        rq2, [("Level", "None"), ("Pct_Growth_Years_Decoupled", "Avg"), ("N_Resp", "Sum")],
        rows=rq2.ref("Pct_Growth_Years_Decoupled", "Avg"), cols=rq2.ref("Level"), mark="Line",
        encodings=[],
        tooltip=[(None, rq2.ref("Level")),
                 ("Growth years where unemployment did not fall", rq2.ref("Pct_Growth_Years_Decoupled", "Avg"))],
        mark_style=line_marks,
        extra_style=axis_rule([(rq2.ref("Pct_Growth_Years_Decoupled", "Avg"), "rows",
                                "Growth years where unemployment did not fall (%)", 25, 55)])))  # SAS axis is not zero-based

    # Page 2 (Q1)
    ws.append(worksheet(
        "2a. Q1 Sector Shifts", "Share of employment by sector, 1991 vs 2022 (%), mean across countries in each group",
        rq1, [("Group_Sector", "None"), ("Year", "None"), ("Share_Pct", "Avg")],
        rows=f"({rq1.ref('Group_Sector')} / {rq1.ref('Year')})", cols=rq1.ref("Share_Pct", "Avg"), mark="Bar",
        encodings=[("color", rq1.ref("Year"))],
        tooltip=[(None, rq1.ref("Group_Sector")), ("Year", rq1.ref("Year")),
                 ("Share of employment", rq1.ref("Share_Pct", "Avg"))],
        extra_style="\n".join([
            axis_rule([(rq1.ref("Share_Pct", "Avg"), "cols", "Share of employment (%)", None, None)]),
            rule("label", [("font-size", "9", rq1.ref("Group_Sector"), None), ("color", INK, rq1.ref("Group_Sector"), None),
                           ("color", MUTED, rq1.ref("Year"), None)]),
        ])))
    m91, m22 = rq1n.ref("Countries_1991", "Sum"), rq1n.ref("Countries_2022", "Sum")
    f, s = measure_table(rq1n, [m91, m22])
    ws.append(worksheet(
        "2b. Q1 Country Counts", "Countries in each group (groups gain and lose members)", rq1n,
        [("Income_group", "None"), ("Countries_1991", "Sum"), ("Countries_2022", "Sum")],
        rows=rq1n.ref("Income_group"), cols=f"[{rq1n.id}].[:Measure Names]", mark="Automatic",
        encodings=[("text", f"[{rq1n.id}].[Multiple Values]")], filters=f, manual_sort=s,
        slices=[f"[{rq1n.id}].[:Measure Names]"],
        extra_style="\n".join([TABLE_STYLE([rq1n.ref("Income_group"), f"[{rq1n.id}].[:Measure Names]"]),
                               rule("cell", [("font-size", "11", f"[{rq1n.id}].[Multiple Values]", None)])])))

    # Page 3 (Q2)
    ws.append(worksheet(
        "3a. Q2 Decile Trend",
        "Median unemployment drop per 1% of real GDP growth, by income level (higher = jobs respond more)", rq2,
        [("Level", "None"), ("Median_Responsiveness", "Avg"), ("Resp_Q1", "Avg"), ("Resp_Q3", "Avg"), ("N_Resp", "Sum")],
        rows=rq2.ref("Median_Responsiveness", "Avg"), cols=rq2.ref("Level"), mark="Line",
        encodings=[("tooltip", rq2.ref("Resp_Q1", "Avg")),
                   ("tooltip", rq2.ref("Resp_Q3", "Avg")), ("tooltip", rq2.ref("N_Resp", "Sum"))],
        tooltip=[(None, rq2.ref("Level")), ("Median responsiveness", rq2.ref("Median_Responsiveness", "Avg")),
                 ("25th percentile", rq2.ref("Resp_Q1", "Avg")), ("75th percentile", rq2.ref("Resp_Q3", "Avg")),
                 ("Country-years (n)", rq2.ref("N_Resp", "Sum"))],
        mark_style=[("mark-color", ACCENT)],  # SAS Q2 line has no point markers
        extra_style=axis_rule([(rq2.ref("Median_Responsiveness", "Avg"), "rows",
                                "Median responsiveness (pp per 1% growth)", None, None)])))
    q2_measures = [rq2.ref("N_Resp", "Sum"), rq2.ref("Median_Responsiveness", "Avg"), rq2.ref("Resp_Q1", "Avg"),
                   rq2.ref("Resp_Q3", "Avg"), rq2.ref("Pct_Growth_Years_Decoupled", "Avg")]
    f, s = measure_table(rq2, q2_measures)
    ws.append(worksheet(
        "3b. Q2 Decile Table", "Values by decile. Responsiveness = -(change in unemployment) / real GDP growth, growth >= 1%",
        rq2, [("Level", "None"), ("N_Resp", "Sum"), ("Median_Responsiveness", "Avg"), ("Resp_Q1", "Avg"),
              ("Resp_Q3", "Avg"), ("Pct_Growth_Years_Decoupled", "Avg")],
        rows=rq2.ref("Level"), cols=f"[{rq2.id}].[:Measure Names]", mark="Automatic",
        encodings=[("text", f"[{rq2.id}].[Multiple Values]")], filters=f, manual_sort=s,
        slices=[f"[{rq2.id}].[:Measure Names]"],
        extra_style=TABLE_STYLE([rq2.ref("Level"), f"[{rq2.id}].[:Measure Names]"])))

    # Page 4 (Q3): one income-group filter shared by the three sector charts
    for key, sector, title in [
        ("4a. Q3 Services", "Services", "Services share: more services jobs, stronger response in richer groups"),
        ("4b. Q3 Industry", "Industry", "Industry share: more industry jobs, weaker response in high income"),
        ("4c. Q3 Agriculture", "Agriculture", "Agriculture share: more farm jobs, weaker response in upper-middle"),
    ]:
        ws.append(worksheet(
            key, title, rq3,
            [("Sector", "None"), ("Band", "None"), ("Income_group", "None"), ("Median_Responsiveness", "Avg"),
             ("N", "Sum")],
            rows=rq3.ref("Median_Responsiveness", "Avg"), cols=rq3.ref("Band"), mark="Line",
            encodings=[("color", rq3.ref("Income_group")), ("tooltip", rq3.ref("N", "Sum"))],
            tooltip=[(None, rq3.ref("Income_group")), (f"{sector} share of jobs", rq3.ref("Band")),
                     ("Median responsiveness", rq3.ref("Median_Responsiveness", "Avg")),
                     ("Country-years (n)", rq3.ref("N", "Sum"))],
            filters=member_filter(rq3, "Sector", sector),
            slices=[rq3.ref("Income_group"), rq3.ref("Sector")],
            mark_style=[("mark-markers-mode", "all")],
            extra_style=axis_rule([(rq3.ref("Median_Responsiveness", "Avg"), "rows",
                                    "Median responsiveness (pp per 1% growth)", None, None)])))

    # Page 5 (Fig. 1)
    ws.append(worksheet(
        "5. Fig 1 Scatter", "Real GDP growth vs. change in unemployment, one dot per country-year", sg,
        [("Country", "None"), ("Year", "None"), ("Income_group", "None"), ("Growth", "None"), ("dU", "None")],
        rows=sg.ref("dU"), cols=sg.ref("Growth"), mark="Circle",
        encodings=[("color", sg.ref("Income_group")), ("lod", sg.ref("Country")), ("lod", sg.ref("Year"))],
        tooltip=[(None, sg.ref("Country")), ("Year", sg.ref("Year")), ("Income group", sg.ref("Income_group")),
                 ("Real GDP growth", sg.ref("Growth")), ("Change in unemployment (pp)", sg.ref("dU"))],
        filters=all_members_filter(sg, "Income_group"), slices=[sg.ref("Income_group")], disaggregate=True,
        mark_style=[("mark-transparency", "150")],
        extra_style=axis_rule([(sg.ref("Growth"), "cols", "Real GDP growth (%)", -10, 15),
                               (sg.ref("dU"), "rows", "Change in unemployment (pp)", -5, 5)])))

    # Page 6 (Fig. 3): one income-group filter shared by the three scatters
    for key, col, label in [("6a. Fig 3 Services", "Serv", "Services share of jobs (%)"),
                            ("6b. Fig 3 Industry", "Ind", "Industry share of jobs (%)"),
                            ("6c. Fig 3 Agriculture", "Agri", "Agriculture share of jobs (%)")]:
        ws.append(worksheet(
            key, f"{label} vs. responsiveness", ss,
            [("Country", "None"), ("Year", "None"), ("Income_group", "None"), (col, "None"), ("Resp", "None")],
            rows=ss.ref("Resp"), cols=ss.ref(col), mark="Circle",
            encodings=[("color", ss.ref("Income_group")), ("lod", ss.ref("Country")), ("lod", ss.ref("Year"))],
            tooltip=[(None, ss.ref("Country")), ("Year", ss.ref("Year")), ("Income group", ss.ref("Income_group")),
                     (label.replace(" (%)", ""), ss.ref(col)), ("Responsiveness", ss.ref("Resp"))],
            slices=[ss.ref("Income_group")], disaggregate=True, mark_style=[("mark-transparency", "130")],
            extra_style=axis_rule([(ss.ref(col), "cols", label, 0, 100),
                                   (ss.ref("Resp"), "rows", "Responsiveness (pp per 1% growth)", -0.5, 0.5)])))
    return ws


# ---------- dashboards ----------
def zstyle(bg, border=None, pad=0, margin=0, indent="              "):
    b = (f"{indent}  <format attr='border-color' value='{border}' />\n"
         f"{indent}  <format attr='border-style' value='solid' />\n"
         f"{indent}  <format attr='border-width' value='1' />\n") if border else ""
    return (f"{indent}<zone-style>\n{b}"
            f"{indent}  <format attr='margin' value='{margin}' />\n"
            f"{indent}  <format attr='padding' value='{pad}' />\n"
            f"{indent}  <format attr='background-color' value='{bg}' />\n"
            f"{indent}</zone-style>")


class Layout:
    """Turns a pixel-based tree into Tableau zones (positions in 1/100000 of the dashboard)."""

    def __init__(self):
        self.next_id = 1

    def nid(self):
        self.next_id += 1
        return self.next_id

    @staticmethod
    def geo(x, y, w, h):
        sx, sy = 100000 / W_PX, 100000 / H_PX
        return f"h='{round(h*sy)}' w='{round(w*sx)}' x='{round(x*sx)}' y='{round(y*sy)}'"

    def render(self, node, x, y, w, h, ind):
        kind = node[0]
        g = self.geo(x, y, w, h)
        if kind in ("vert", "horz"):
            kids, off, out = node[1], 0, []
            for size, child in kids:
                if kind == "vert":
                    out.append(self.render(child, x, y + off, w, size, ind + "  "))
                else:
                    out.append(self.render(child, x + off, y, size, h, ind + "  "))
                off += size
            return (f"{ind}<zone {g} id='{self.nid()}' param='{kind}' type-v2='layout-flow'>\n"
                    + "\n".join(out) + f"\n{ind}</zone>")
        if kind == "sheet":
            return (f"{ind}<zone {g} id='{self.nid()}' name='{qa(node[1])}'>\n"
                    + zstyle(CARD, HAIR, 12, 6, ind + "  ") + f"\n{ind}</zone>")
        if kind == "filter":
            return (f"{ind}<zone {g} id='{self.nid()}' mode='checkdropdown' name='{qa(node[1])}' "
                    f"param='{qa(node[2])}' type-v2='filter'>\n" + zstyle(CARD, HAIR, 6, 6, ind + "  ")
                    + f"\n{ind}</zone>")
        if kind == "legend":
            return (f"{ind}<zone {g} id='{self.nid()}' leg-item-layout='horz' name='{qa(node[1])}' "
                    f"pane-specification-id='0' param='{qa(node[2])}' show-title='false' type-v2='color'>\n"
                    + zstyle(CARD, HAIR, 6, 6, ind + "  ") + f"\n{ind}</zone>")
        if kind == "text":
            _, runs, bg, pad, margin = node
            body = "\n".join(f"{ind}    <run{a}>{t}</run>" for a, t in runs)
            return (f"{ind}<zone forceUpdate='true' {g} id='{self.nid()}' type-v2='text'>\n"
                    f"{ind}  <formatted-text>\n{body}\n{ind}  </formatted-text>\n"
                    + zstyle(bg, None, pad, margin, ind + "  ") + f"\n{ind}</zone>")
        raise ValueError(kind)


def header(eyebrow, headline, body):
    runs = [
        (f" bold='true' fontcolor='{HEADER_EYEBROW}' fontname='Tableau Semibold' fontsize='9'", escape(eyebrow)),
        (f" bold='true' fontcolor='{HEADER_TITLE}' fontname='Tableau Semibold' fontsize='15'", "&#10;" + escape(headline)),
        (f" fontcolor='{HEADER_BODY}' fontname='Tableau Book' fontsize='10'", "&#10;" + escape(body)),
    ]
    return ("text", runs, HEADER_BG, 14, 0)


def footer():
    return ("text", [(f" fontcolor='{MUTED}' fontname='Tableau Book' fontsize='8'", escape(SOURCE))], CANVAS, 4, 2)


def dashboard(name, head_h, head, content):
    """content: list of (height_px, node). Header and footer are added around it."""
    foot_h = 30
    body_h = H_PX - head_h - foot_h
    assert sum(hh for hh, _ in content) == body_h, (name, body_h, sum(hh for hh, _ in content))
    tree = ("vert", [(head_h, head)] + content + [(foot_h, footer())])
    lay = Layout()
    inner = lay.render(tree, 0, 0, W_PX, H_PX, "          ")
    return f"""    <dashboard enable-sort-zone-taborder='true' name='{qa(name)}'>
      <style>
        <style-rule element='dash-text'>
          <format attr='font-family' value='Tableau Book' />
        </style-rule>
      </style>
      <size maxheight='{H_PX}' maxwidth='{W_PX}' minheight='{H_PX}' minwidth='{W_PX}' />
      <zones>
        <zone h='100000' id='1' type-v2='layout-basic' w='100000' x='0' y='0'>
{inner}
{zstyle(CANVAS, None, 0, 0, "          ")}
        </zone>
      </zones>
      <simple-id uuid='{new_uuid()}' />
    </dashboard>"""


def build_dashboards(d):
    rq1, rq3, sg, ss = d["DASH_RQ1_LONG"], d["DASH_RQ3"], d["DASH_SCATTER_GROWTH"], d["DASH_SCATTER_SECTOR"]
    W = W_PX
    pages = []
    # Dashboard names match the figure captions in the Group 5 slide deck (Figures 4-9)
    pages.append(("General Public — At a Glance", ["1a. KPI Tiles", "1b. Decile Decoupling"], dashboard(
        "General Public — At a Glance", 130,
        header("FIGURE 4  ·  FOR EVERYONE  ·  When economies grow, does unemployment fall?",
               "In about 4 of every 10 growth years since 1991, unemployment did not fall.",
               "Tiles: share of years with GDP growth in which unemployment stayed the same or rose. Poorer economies "
               "see it most: about half of growth years in low income vs about a third in high income."),
        [(170, ("sheet", "1a. KPI Tiles")), (470, ("sheet", "1b. Decile Decoupling"))])))
    pages.append(("Figure 5. Sectoral Employment Shifts (1991–2022)", ["2a. Q1 Sector Shifts", "2b. Q1 Country Counts"], dashboard(
        "Figure 5. Sectoral Employment Shifts (1991–2022)", 150,
        header("FIGURE 5  ·  FOR POLICYMAKERS  ·  Q1. How did the job mix shift from 1991 to 2022?",
               "Within each income group, the job mix shifted slowly: services gained most in low (+6.8 pts) and high "
               "income (+7.9 pts), and industry's share fell in upper-middle (-4.7) and high income (-5.9).",
               "Bars = average share of employment (%) across the countries in each World Bank income group in 1991 "
               "(blue) and 2022 (orange). Countries move between groups, so averages also change with membership: "
               "upper-middle's farm share rose (13.5% to 19.3%) as more agricultural economies joined it "
               "(24 to 47 countries, see table)."),
        [(620, ("horz", [(800, ("sheet", "2a. Q1 Sector Shifts")),
                         (W - 800, ("vert", [(56, ("legend", "2a. Q1 Sector Shifts", rq1.ref("Year"))),
                                             (564, ("sheet", "2b. Q1 Country Counts"))]))]))])))
    pages.append(("Figure 6. Responsiveness Across GDP-per-Capita Deciles", ["3a. Q2 Decile Trend", "3b. Q2 Decile Table"], dashboard(
        "Figure 6. Responsiveness Across GDP-per-Capita Deciles", 170,
        header("FIGURE 6  ·  FOR POLICYMAKERS  ·  Q2. Is there an income level where jobs stop responding to growth?",
               "Unemployment barely responds to growth below about $4,200 GDP per capita. The response rises to a peak "
               "at $10,100-$21,500, then eases slightly; there is no clear point where it weakens.",
               "Responsiveness = -(change in unemployment, pp) / real GDP growth (%), for years with growth of 1% or "
               "more; median per tenth (decile) of real GDP per capita, 2015 USD. Example: 0.05 means a 5% growth year "
               "comes with unemployment about 0.25 pp lower. The 25th-75th percentiles in the table overlap widely, so "
               "the dip after the peak is not a firm threshold."),
        [(290, ("sheet", "3a. Q2 Decile Trend")), (310, ("sheet", "3b. Q2 Decile Table"))])))
    third = W // 3
    pages.append(("Figure 7 – Responsiveness by Sector Share Band", ["4a. Q3 Services", "4b. Q3 Industry", "4c. Q3 Agriculture"], dashboard(
        "Figure 7 – Responsiveness by Sector Share Band", 150,
        header("FIGURE 7  ·  FOR POLICYMAKERS  ·  Q3. How is the job mix linked to responsiveness in each income group?",
               "In upper-middle and high-income economies, more services jobs go with a stronger response to growth, and "
               "more farm or factory jobs with a weaker one. In low and lower-middle income economies the response is "
               "near zero whatever the job mix.",
               "Each line = one income group; each point = median responsiveness of country-years whose sector share "
               "falls in that 20-point band. Missing points = fewer than 20 country-years (hidden as unreliable). "
               "Association only, not cause and effect."),
        # No filter here: a filter shared across sheets makes Tableau link every data source by
        # Income_group, which hid the "All economies" tile. Clicking the legend highlights a group.
        [(60, ("legend", "4a. Q3 Services", rq3.ref("Income_group"))),
         (560, ("horz", [(third, ("sheet", "4a. Q3 Services")), (third, ("sheet", "4b. Q3 Industry")),
                         (W - 2 * third, ("sheet", "4c. Q3 Agriculture"))]))])))
    pages.append(("Figure 8. GDP Growth vs. Unemployment Change (Zoomed)", ["5. Fig 1 Scatter"], dashboard(
        "Figure 8. GDP Growth vs. Unemployment Change (Zoomed)", 140,
        header("FIGURE 8  ·  FOR POLICYMAKERS  ·  Growth vs. change in unemployment",
               "Most years have growth (right of 0), yet many of those dots sit at or above 0: in 42.8% of growth years "
               "unemployment did not fall (potential decoupling).",
               "One dot = one country-year, colored by the World Bank income group of that year. Zoomed to growth of "
               "-10% to 15% and unemployment change of -5 to +5 pp, which keeps 5,239 of 5,469 country-years (95.8%)."),
        [(60, ("horz", [(300, ("filter", "5. Fig 1 Scatter", sg.ref("Income_group"))),
                        (W - 300, ("legend", "5. Fig 1 Scatter", sg.ref("Income_group")))])),
         (570, ("sheet", "5. Fig 1 Scatter"))])))
    pages.append(("Figure 9 – Sector Share vs. Responsiveness Scatterplots", ["6a. Fig 3 Services", "6b. Fig 3 Industry", "6c. Fig 3 Agriculture"],
                  dashboard(
        "Figure 9 – Sector Share vs. Responsiveness Scatterplots", 140,
        header("FIGURE 9  ·  FOR POLICYMAKERS  ·  Sector share vs. responsiveness",
               "Single years vary widely at every job mix, so one dot tells little. The medians in Figure 7 show the "
               "trend these clouds hide.",
               "Y = responsiveness, -(change in unemployment) / real GDP growth, for years with growth of 1% or more. "
               "Zoomed to -0.5 to 0.5, which keeps 4,021 of 4,302 country-years (93.5%). Color = income group of that year."),
        [(60, ("legend", "6a. Fig 3 Services", ss.ref("Income_group"))),
         (570, ("horz", [(third, ("sheet", "6a. Fig 3 Services")), (third, ("sheet", "6b. Fig 3 Industry")),
                         (W - 2 * third, ("sheet", "6c. Fig 3 Agriculture"))]))])))
    return pages


def windows(ws_names, pages):
    out = []
    for i, (name, sheets, _) in enumerate(pages):
        vps = "\n".join(f"        <viewpoint name='{qa(s)}'>\n          <zoom type='entire-view' />\n        </viewpoint>"
                        for s in sheets)
        out.append(f"""    <window class='dashboard'{" maximized='true'" if i == 0 else ""} name='{qa(name)}'>
      <viewpoints>
{vps}
      </viewpoints>
      <active id='-1' />
      <simple-id uuid='{new_uuid()}' />
    </window>""")
    for w in ws_names:
        out.append(f"""    <window class='worksheet' hidden='true' name='{qa(w)}'>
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
    </window>""")
    return "\n".join(out)


def main():
    sheets = ["DASH_KPI", "DASH_RQ1_LONG", "DASH_RQ1_N", "DASH_RQ2", "DASH_RQ3", "DASH_SCATTER_GROWTH",
              "DASH_SCATTER_SECTOR"]
    d = {s: DS(s, pd.read_excel(XLSX, sheet_name=s)) for s in sheets}
    ws_xml = build_worksheets(d)
    pages = build_dashboards(d)
    ws_names = [s for _, sl, _ in pages for s in sl]

    twb = f"""<?xml version='1.0' encoding='utf-8' ?>

<!-- build 20262.26.1022.1144 -->
<workbook original-version='18.1' source-build='2026.2.4 (20262.26.1022.1144)' source-platform='win' version='18.1' xmlns:user='http://www.tableausoftware.com/xml/user'>
  <document-format-change-manifest>
    <AccessibleZoneTabOrder />
    <AnimationOnByDefault />
    <MarkAnimation />
    <ObjectModelEncapsulateLegacy />
    <ObjectModelTableType />
    <SchemaViewerObjectModel />
    <SetMembershipControl />
    <SheetIdentifierTracking />
    <SortTagCleanup />
    <WindowsPersistSimpleIdentifiers />
  </document-format-change-manifest>
  <preferences>
    <preference name='ui.encoding.shelf.height' value='24' />
    <preference name='ui.shelf.height' value='26' />
  </preferences>
  <datasources>
{chr(10).join(ds.xml() for ds in d.values())}
  </datasources>
  <worksheets>
{chr(10).join(ws_xml)}
  </worksheets>
  <dashboards>
{chr(10).join(x for _, _, x in pages)}
  </dashboards>
  <windows source-height='30'>
{windows(ws_names, pages)}
  </windows>
</workbook>
"""
    ET.fromstring(twb.encode("utf-8"))  # fail loudly on malformed XML
    assert len(ws_names) == len(ws_xml) == len(set(ws_names)), "every worksheet must sit on exactly one dashboard"
    with open(OUT_TWB, "w", encoding="utf-8") as fh:
        fh.write(twb)
    print(f"Wrote {OUT_TWB} ({os.path.getsize(OUT_TWB)} bytes), {len(ws_xml)} sheets, {len(pages)} dashboards")


if __name__ == "__main__":
    main()
