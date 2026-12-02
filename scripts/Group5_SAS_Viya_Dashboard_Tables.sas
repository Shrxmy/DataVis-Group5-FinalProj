/* =====================================================================
   CS ELEC 3C - Group 5: Dashboard summary tables (SAS Viya)
   Input : CASUSER.JOBS_GDP_RAW  (Cleaned_Dataviz_Dataset_Enriched_Analysis.csv,
           columns renamed by table.alterTable to short names)
   Output: CASUSER.DASH_* tables (global scope) feeding the VA report.
   Measures follow the paper's Methodology:
     Responsiveness = -(Change in Unemployment) / Real GDP Growth, growth >= 1%
       -> summarised with the MEDIAN (a few extreme ratios distort the mean).
     Potential decoupling = growth > 0 and unemployment change >= 0.
   ===================================================================== */
options validvarname=any;
cas;
libname casuser cas caslib="CASUSER";

/* Upload the CSV first (SAS Viya Import, or sas-mcp upload_data) as CASUSER.JOBS_GDP_RAW,
   then shorten names over 32 characters so the compute DATA step can read them. Run once. */
proc cas;
  table.alterTable / caslib="CASUSER" name="JOBS_GDP_RAW" columns={
    {name="Agriculture Employment (%)", rename="Agri"}, {name="Industry Employment (%)", rename="Ind"},
    {name="Services Employment (%)", rename="Serv"}, {name="Unemployment Rate (%)", rename="Unemp"},
    {name="Real GDP Growth (%)", rename="Growth"}, {name="Real GDP per Capita (2015 USD)", rename="GDPpc"},
    {name="World Bank Income Group (Historical)", rename="IncomeGroup"},
    {name="Unemployment Change (pp)", rename="dUnemp"},
    {name="Unemployment Responsiveness (pp per 1% real GDP growth)", rename="RespRatioSrc"},
    {name="GDP per Capita Decile", rename="Decile"}, {name="Dominant Sector", rename="DominantSector"}};
quit;

/* Income groups get an order prefix so charts sort Low -> High */
proc format;
  value $igrp 'Low income'='1. Low income' 'Lower-middle income'='2. Lower-middle'
              'Upper-middle income'='3. Upper-middle' 'High income'='4. High income' other=' ';
run;

data work.base;
  set casuser.jobs_gdp_raw;
  length IG $16;
  IG = put(IncomeGroup, $igrp.);
  dU = input(dUnemp, ?? best32.);
  if Growth >= 1 and dU ne . then Resp = -dU / Growth;          /* paper's ratio */
  if Growth > 0 and dU ne . then Decoupled = (dU >= 0) * 100;   /* % of growth years */
run;

/* ---------- KPIs / overview: by income group and overall ---------- */
proc means data=work.base(where=(IG ne ' ')) noprint nway;
  class IG;
  var Resp Decoupled;
  output out=work.kpi(drop=_type_ _freq_) median(Resp)=Median_Responsiveness
         mean(Decoupled)=Pct_Growth_Years_Decoupled n(Resp)=N_Resp n(Decoupled)=N_Growth_Years;
run;
proc means data=work.base noprint;
  var Resp Decoupled;
  output out=work.kpi_all(drop=_type_ _freq_) median(Resp)=Median_Responsiveness
         mean(Decoupled)=Pct_Growth_Years_Decoupled n(Resp)=N_Resp n(Decoupled)=N_Growth_Years;
run;
data work.dash_kpi; length IG $16; set work.kpi_all(in=a) work.kpi; if a then IG='0. All economies'; run;

/* ---------- RQ1: mean sector shares, income group x year (wide per group) ---------- */
proc means data=work.base(where=(IG ne ' ')) noprint nway;
  class IG Year;
  var Agri Ind Serv;
  output out=work.rq1(drop=_type_ _freq_) mean=Agriculture Industry Services n(Agri)=N_Countries;
run;
%macro rq1(code, grp);
  data work.dash_rq1_&code; set work.rq1(where=(IG="&grp")); drop IG; run;
%mend;
%rq1(low, 1. Low income) %rq1(lmid, 2. Lower-middle) %rq1(umid, 3. Upper-middle) %rq1(high, 4. High income)

/* Dashboard Q1 chart: 1991 vs 2022 share per group x sector, plus group membership counts */
data work.dash_rq1_cmp;
  length Group_Sector $40;
  merge work.rq1(where=(Year=1991) rename=(Agriculture=A91 Industry=I91 Services=S91 N_Countries=N91))
        work.rq1(where=(Year=2022) rename=(Agriculture=A22 Industry=I22 Services=S22 N_Countries=N22));
  by IG;
  array y_a{3} A91 I91 S91; array y_b{3} A22 I22 S22; array nm{3} $12 _temporary_ ('Agriculture' 'Industry' 'Services');
  do i=1 to 3; Group_Sector=catx(': ', IG, nm{i}); Y1991=y_a{i}; Y2022=y_b{i}; Change=Y2022-Y1991; output; end;
  keep Group_Sector Y1991 Y2022 Change;
run;
data work.dash_rq1_n;
  merge work.rq1(where=(Year=1991) keep=IG Year N_Countries rename=(N_Countries=Countries_1991))
        work.rq1(where=(Year=2022) keep=IG Year N_Countries rename=(N_Countries=Countries_2022));
  by IG; length Income_group $16; Income_group=IG; keep Income_group Countries_1991 Countries_2022;
run;

/* ---------- RQ2: responsiveness across GDP-per-capita deciles ---------- */
proc means data=work.base(where=(Decile ne .)) noprint nway;
  class Decile;
  var GDPpc Resp Decoupled;
  output out=work.rq2(drop=_type_ _freq_) min(GDPpc)=GDPpc_Min max(GDPpc)=GDPpc_Max median(GDPpc)=GDPpc_Median
         median(Resp)=Median_Responsiveness q1(Resp)=Resp_Q1 q3(Resp)=Resp_Q3 n(Resp)=N_Resp
         mean(Decoupled)=Pct_Growth_Years_Decoupled;
run;
data work.dash_rq2;
  length Level $40;
  set work.rq2;
  Level = cats('D', put(Decile, z2.)) || ' (' || strip(put(GDPpc_Min, dollar10.)) || '-' || strip(put(GDPpc_Max, dollar10.)) || ')';
run;

/* ---------- RQ3: median responsiveness by sector-share band, per income group ---------- */
data work.long;
  set work.base(where=(IG ne ' ' and Resp ne .));
  length Sector $12 Band $10;
  array s{3} Agri Ind Serv; array nm{3} $12 _temporary_ ('Agriculture' 'Industry' 'Services');
  do i = 1 to 3;
    Sector = nm{i};
    b = min(floor(s{i} / 20), 4);                                /* 20-point bands */
    Band = cats(b*20, '-', b*20 + 20, '%');
    output;
  end;
  keep IG Sector Band b Resp;
run;
proc means data=work.long noprint nway;
  class Sector b Band IG;
  var Resp;
  output out=work.rq3(drop=_type_ _freq_) median=Median n=N;
run;
data work.rq3; set work.rq3; if N < 20 then Median = .; run;     /* hide thin cells */
proc transpose data=work.rq3 out=work.rq3w(drop=_name_);
  by Sector b Band; id IG; var Median;
run;
%macro rq3(code, sec);
  data work.dash_rq3_&code;
    set work.rq3w(where=(Sector="&sec"));
    rename '1. Low income'n=Low_income '2. Lower-middle'n=Lower_middle
           '3. Upper-middle'n=Upper_middle '4. High income'n=High_income;
    drop Sector b;
  run;
%mend;
%rq3(agri, Agriculture) %rq3(ind, Industry) %rq3(serv, Services)
proc sql; create table work.dash_rq3_n as select Sector, Band, IG, N from work.rq3 order by Sector, b, IG; quit;

/* ---------- Paper Fig. 1 and Fig. 3 scatterplots (zoom windows keep 95.8% / 93.5% of points) ---------- */
data work.dash_scatter_growth;
  set work.base(where=(IG ne ' ' and Growth ne . and dU ne . and -10<=Growth<=15 and -5<=dU<=5));
  length Income_group $16; Income_group=IG; keep Country Year Income_group Growth dU;
run;
data work.dash_scatter_sector;
  set work.base(where=(IG ne ' ' and Resp ne . and -0.5<=Resp<=0.5));
  length Income_group $16; Income_group=IG; keep Country Year Income_group Agri Ind Serv Resp;
run;

/* ---------- publish to CAS (global scope for VA) ---------- */
%macro pub(t);
  proc casutil; droptable casdata="&t" incaslib="CASUSER" quiet;
    load data=work.&t outcaslib="CASUSER" casout="&t" promote; run; quit;
%mend;
%pub(dash_kpi) %pub(dash_rq1_low) %pub(dash_rq1_lmid) %pub(dash_rq1_umid) %pub(dash_rq1_high)
%pub(dash_rq1_cmp) %pub(dash_rq1_n)
%pub(dash_rq2) %pub(dash_rq3_agri) %pub(dash_rq3_ind) %pub(dash_rq3_serv) %pub(dash_rq3_n)
%pub(dash_scatter_growth) %pub(dash_scatter_sector)

proc print data=work.dash_kpi noobs; format _numeric_ 8.3; run;
proc print data=work.dash_rq2 noobs; var Level N_Resp Median_Responsiveness Resp_Q1 Resp_Q3 Pct_Growth_Years_Decoupled; format _numeric_ 8.3; run;
proc print data=work.dash_rq3_agri noobs; format _numeric_ 8.3; run;
proc print data=work.dash_rq3_ind noobs; format _numeric_ 8.3; run;
proc print data=work.dash_rq3_serv noobs; format _numeric_ 8.3; run;
proc print data=work.dash_rq1_low(where=(Year in (1991 2022))) noobs; run;
proc print data=work.dash_rq1_high(where=(Year in (1991 2022))) noobs; run;
