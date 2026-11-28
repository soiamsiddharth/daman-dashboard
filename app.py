"""
Daman – Do planner overrides add value?
Interactive Streamlit dashboard + one-click Excel dashboard export.

Run:  python -m streamlit run app.py
"""
import io
import os

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import xlsxwriter

# ----------------------------------------------------------------------------
# Config & theme
# ----------------------------------------------------------------------------
DATA_FILE = "Data_Set_-_NextGen_SC_Planning_at_Daman.xlsx"
C_SYS = "#0EA5A4"      # system (OK6) = teal
C_FIN = "#F97316"      # planner / final = orange
C_GOOD = "#16A34A"
C_BAD = "#DC2626"
C_DARK = "#0F172A"
SIZE_ORDER = ["No change", "Up to 10%", "10% to 25%", "25% to 50%", "Over 50%"]

st.set_page_config(page_title="Daman Forecast Overrides", page_icon="📊", layout="wide")

st.markdown(
    f"""
<style>
.block-container {{padding-top: 1.2rem; max-width: 1400px;}}
#MainMenu, footer {{visibility: hidden;}}
.hero {{
  background: linear-gradient(120deg, #0F172A 0%, #1E3A8A 55%, #0EA5A4 100%);
  padding: 28px 34px; border-radius: 18px; color: white; margin-bottom: 18px;
  box-shadow: 0 8px 24px rgba(15,23,42,.25);
}}
.hero h1 {{margin: 0; font-size: 2rem; color: white;}}
.hero p {{margin: 6px 0 0; opacity: .85; font-size: 1rem;}}
.kpi {{
  background: white; border-radius: 16px; padding: 16px 18px;
  border: 1px solid #E2E8F0; box-shadow: 0 2px 10px rgba(15,23,42,.06);
  border-top: 5px solid var(--c); height: 100%;
}}
.kpi .l {{font-size: .78rem; color: #64748B; text-transform: uppercase; letter-spacing: .05em;}}
.kpi .v {{font-size: 1.9rem; font-weight: 700; color: {C_DARK}; line-height: 1.2;}}
.kpi .s {{font-size: .8rem; color: #64748B;}}
.callout {{
  border-radius: 14px; padding: 14px 18px; margin: 6px 0; font-size: .95rem;
  border-left: 6px solid var(--c); background: var(--bg); color: #0F172A;
}}
.stTabs [data-baseweb="tab-list"] {{gap: 6px;}}
.stTabs [data-baseweb="tab"] {{
  background: #F1F5F9; border-radius: 10px 10px 0 0; padding: 10px 18px; font-weight: 600;
}}
.stTabs [aria-selected="true"] {{background: {C_DARK}; color: white;}}
</style>
""",
    unsafe_allow_html=True,
)


def kpi(label, value, sub="", color=C_SYS):
    return (
        f'<div class="kpi" style="--c:{color}"><div class="l">{label}</div>'
        f'<div class="v">{value}</div><div class="s">{sub}</div></div>'
    )


def callout(text, kind="info"):
    colors = {
        "good": ("#16A34A", "#F0FDF4"),
        "bad": ("#DC2626", "#FEF2F2"),
        "info": ("#2563EB", "#EFF6FF"),
        "warn": ("#D97706", "#FFFBEB"),
    }
    c, bg = colors[kind]
    st.markdown(f'<div class="callout" style="--c:{c};--bg:{bg}">{text}</div>', unsafe_allow_html=True)


# ----------------------------------------------------------------------------
# Data preparation
# ----------------------------------------------------------------------------
def size_bucket(abs_change, override):
    if override == 0:
        return "No change"
    if abs_change <= 0.10:
        return "Up to 10%"
    if abs_change <= 0.25:
        return "10% to 25%"
    if abs_change <= 0.50:
        return "25% to 50%"
    return "Over 50%"


@st.cache_data(show_spinner=False)
def prepare(raw: pd.DataFrame) -> pd.DataFrame:
    d = raw[["ProductID", "UnitPrice", "Region", "Week", "ImportanceABC", "VariabilityXYZ",
             "ActualSales", "Promotion", "SystemForecast", "FinalForecast"]].copy()
    A = d.ActualSales.astype(float)
    d["ErrSys"] = (d.SystemForecast - A).abs() / A
    d["ErrFin"] = (d.FinalForecast - A).abs() / A
    d["AccSys"] = 1 - d.ErrSys
    d["AccFin"] = 1 - d.ErrFin
    d["Override"] = (d.FinalForecast != d.SystemForecast).astype(int)
    d["Change"] = (d.FinalForecast - d.SystemForecast) / d.SystemForecast
    d["Direction"] = np.where(d.Change > 0, "Up", np.where(d.Change < 0, "Down", "None"))
    d["BigChange"] = (d.Change.abs() > 0.25).astype(int)
    d["OVA"] = ((d.Override == 1) & (d.ErrFin < d.ErrSys)).astype(int)
    d["BiasSys"] = (d.SystemForecast - A) / A
    d["BiasFin"] = (d.FinalForecast - A) / A
    d["AbsChange"] = d.Change.abs()
    d["SizeBucket"] = [size_bucket(a, o) for a, o in zip(d.AbsChange, d.Override)]
    d["BigLabel"] = np.where(d.BigChange == 1, "Big (>25%)", "Small (≤25%)")
    d["PromoLabel"] = np.where(d.Promotion == 1, "Promotion", "No promotion")
    return d


def seg_stats(o: pd.DataFrame, by) -> pd.DataFrame:
    g = o.groupby(by, observed=True)
    out = pd.DataFrame({
        "Overrides": g.size(),
        "OVA": g.OVA.mean(),
        "Acc_System": 1 - g.ErrSys.mean(),
        "Acc_Final": 1 - g.ErrFin.mean(),
    })
    out["FVA"] = g.ErrSys.mean() - g.ErrFin.mean()   # >0 = planner better
    return out.reset_index()


# ----------------------------------------------------------------------------
# Excel dashboard export (formulas stay live)
# ----------------------------------------------------------------------------
def build_excel(df: pd.DataFrame) -> bytes:
    n = len(df)
    last = n + 1
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True})
    F = "Arial"

    def fmt(**kw):
        base = {"font_name": F, "font_size": 10, "valign": "vcenter"}
        base.update(kw)
        return wb.add_format(base)

    f_title = fmt(bold=True, font_size=20, font_color="white", bg_color="#1E3A8A")
    f_sub = fmt(font_size=10, font_color="#E2E8F0", bg_color="#1E3A8A", italic=True)
    f_klabel = fmt(bold=True, font_size=9, font_color="#64748B", bg_color="#F1F5F9", align="center", top=2, top_color="#0EA5A4")
    f_kpct = fmt(bold=True, font_size=18, font_color="#0F172A", bg_color="#F1F5F9", align="center", num_format="0.0%")
    f_head = fmt(bold=True, font_color="white", bg_color="#0F172A", align="center", border=1, border_color="#CBD5E1")
    f_sec = fmt(bold=True, font_size=13, font_color="#1E3A8A", bottom=2, bottom_color="#0EA5A4")
    f_txt = fmt(border=1, border_color="#E2E8F0")
    f_int = fmt(border=1, border_color="#E2E8F0", num_format="#,##0")
    f_pct = fmt(border=1, border_color="#E2E8F0", num_format="0.0%")
    f_pts = fmt(border=1, border_color="#E2E8F0", num_format="+0.0%;-0.0%;0.0%")
    f_wrap = fmt(text_wrap=True, valign="top")
    f_h2 = fmt(bold=True, font_size=12, font_color="#1E3A8A")
    f_note = fmt(italic=True, font_color="#64748B", font_size=9)
    d_head = fmt(bold=True, font_color="white", bg_color="#0F172A", border=1)
    d_calc = fmt(bold=True, font_color="white", bg_color="#0EA5A4", border=1)
    d_num = fmt(num_format="#,##0")
    d_dec = fmt(num_format="0.00")
    d_pct = fmt(num_format="0.0%")

    ws = wb.add_worksheet("Dashboard")
    wd = wb.add_worksheet("Data")
    wi = wb.add_worksheet("Insights")

    # ---------------- Data sheet ----------------
    base_cols = ["ProductID", "UnitPrice", "Region", "Week", "ImportanceABC", "VariabilityXYZ",
                 "ActualSales", "Promotion", "SystemForecast", "FinalForecast"]
    calc_cols = ["ErrSystem", "ErrFinal", "AccSystem", "AccFinal", "Override", "ChangeSize",
                 "Direction", "BigChange", "OVA", "BiasSystem", "BiasFinal", "AbsChange", "SizeBucket"]
    for j, c in enumerate(base_cols):
        wd.write(0, j, c, d_head)
    for j, c in enumerate(calc_cols):
        wd.write(0, 10 + j, c, d_calc)

    for i, row in enumerate(df.itertuples(index=False)):
        r = i + 1
        x = r + 1
        wd.write_number(r, 0, row.ProductID)
        wd.write_number(r, 1, row.UnitPrice, d_dec)
        wd.write_string(r, 2, str(row.Region))
        wd.write_number(r, 3, row.Week)
        wd.write_string(r, 4, row.ImportanceABC)
        wd.write_string(r, 5, row.VariabilityXYZ)
        wd.write_number(r, 6, row.ActualSales, d_num)
        wd.write_number(r, 7, row.Promotion)
        wd.write_number(r, 8, row.SystemForecast, d_num)
        wd.write_number(r, 9, row.FinalForecast, d_num)
        wd.write_formula(r, 10, f"=ABS(I{x}-G{x})/G{x}", d_pct, row.ErrSys)
        wd.write_formula(r, 11, f"=ABS(J{x}-G{x})/G{x}", d_pct, row.ErrFin)
        wd.write_formula(r, 12, f"=1-K{x}", d_pct, row.AccSys)
        wd.write_formula(r, 13, f"=1-L{x}", d_pct, row.AccFin)
        wd.write_formula(r, 14, f"=IF(J{x}<>I{x},1,0)", None, row.Override)
        wd.write_formula(r, 15, f"=(J{x}-I{x})/I{x}", d_pct, row.Change)
        wd.write_formula(r, 16, f'=IF(P{x}>0,"Up",IF(P{x}<0,"Down","None"))', None, row.Direction)
        wd.write_formula(r, 17, f"=IF(ABS(P{x})>0.25,1,0)", None, row.BigChange)
        wd.write_formula(r, 18, f"=IF(AND(O{x}=1,L{x}<K{x}),1,0)", None, row.OVA)
        wd.write_formula(r, 19, f"=(I{x}-G{x})/G{x}", d_pct, row.BiasSys)
        wd.write_formula(r, 20, f"=(J{x}-G{x})/G{x}", d_pct, row.BiasFin)
        wd.write_formula(r, 21, f"=ABS(P{x})", d_pct, row.AbsChange)
        wd.write_formula(
            r, 22,
            f'=IF(O{x}=0,"No change",IF(V{x}<=0.1,"Up to 10%",IF(V{x}<=0.25,"10% to 25%",'
            f'IF(V{x}<=0.5,"25% to 50%","Over 50%"))))', None, row.SizeBucket)
    wd.freeze_panes(1, 0)
    wd.autofilter(0, 0, n, 22)
    wd.set_column(0, 22, 14)

    def rng(col):
        return f"Data!${col}$2:${col}${last}"

    # ---------------- Dashboard sheet ----------------
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 26)
    ws.set_column(1, 7, 14)
    ws.set_column(8, 20, 11)
    ws.set_row(0, 34)
    ws.merge_range(0, 0, 0, 14, "  Daman – Do planner overrides add value?", f_title)
    ws.merge_range(1, 0, 1, 14, f"  Live Excel dashboard · {n:,} forecasts · all numbers are formulas on the 'Data' sheet", f_sub)

    kpis = [
        ("ACCURACY – SYSTEM (OK6)", f"=AVERAGE({rng('M')})", f_kpct),
        ("ACCURACY – FINAL (PLANNER)", f"=AVERAGE({rng('N')})", f_kpct),
        ("FORECASTS OVERRIDDEN", f"=AVERAGE({rng('O')})", f_kpct),
        ("AVG OVERRIDE SIZE", f"=AVERAGEIFS({rng('V')},{rng('O')},1)", f_kpct),
        ("OVERRIDE VALUE-ADD (OVA)", f"=SUM({rng('S')})/SUM({rng('O')})", f_kpct),
        ("FVA (MAPE PTS, +=BETTER)", f"=AVERAGEIFS({rng('K')},{rng('O')},1)-AVERAGEIFS({rng('L')},{rng('O')},1)",
         fmt(bold=True, font_size=18, font_color="#0F172A", bg_color="#F1F5F9", align="center", num_format="+0.0%;-0.0%")),
        ("BIAS – SYSTEM", f"=AVERAGE({rng('T')})",
         fmt(bold=True, font_size=18, font_color="#0F172A", bg_color="#F1F5F9", align="center", num_format="+0.0%;-0.0%")),
    ]
    ws.set_row(3, 22)
    ws.set_row(4, 36)
    spans = [(0, 0), (1, 2), (3, 4), (5, 6), (7, 8), (9, 10), (11, 12)]
    for (label, formula, kf), (c1, c2) in zip(kpis, spans):
        if c1 == c2:
            ws.write(3, c1, label, f_klabel)
            ws.write_formula(4, c1, formula, kf)
        else:
            ws.merge_range(3, c1, 3, c2, label, f_klabel)
            ws.merge_range(4, c1, 4, c2, "", kf)
            ws.write_formula(4, c1, formula, kf)

    ws.write(6, 0, "Reading guide: OVA = share of overrides that moved the forecast closer to actual sales. "
                    "FVA = system error minus planner error on overridden rows (negative = planners made it worse).", f_note)

    segs = [
        ("Override direction", "Q", [("Up", '"Up"'), ("Down", '"Down"')], False),
        ("Override size", "W", [("Up to 10%", '"Up to 10%"'), ("10% to 25%", '"10% to 25%"'),
                                ("25% to 50%", '"25% to 50%"'), ("Over 50%", '"Over 50%"')], False),
        ("Promotion", "H", [("No promotion", "0"), ("Promotion", "1")], True),
        ("Region", "C", [(r, f'"{r}"') for r in sorted(df.Region.unique())], True),
        ("ABC class (importance)", "E", [(c, f'"{c}"') for c in sorted(df.ImportanceABC.unique())], True),
        ("XYZ class (variability)", "F", [(c, f'"{c}"') for c in sorted(df.VariabilityXYZ.unique())], True),
    ]
    heads = ["Segment", "Overrides (n)", "Override rate", "OVA", "Accuracy system", "Accuracy final", "FVA (pts)"]

    row = 8
    O = rng("O")
    for title, dcol, items, has_rate in segs:
        ws.merge_range(row, 0, row, 6, title, f_sec)
        for j, h in enumerate(heads):
            ws.write(row + 1, j, h, f_head)
        first = row + 2
        for k, (label, crit) in enumerate(items):
            r = first + k
            x = r + 1
            D = rng(dcol)
            ws.write(r, 0, label, f_txt)
            ws.write_formula(r, 1, f"=COUNTIFS({D},{crit},{O},1)", f_int)
            if has_rate:
                ws.write_formula(r, 2, f"=IFERROR(COUNTIFS({D},{crit},{O},1)/COUNTIFS({D},{crit}),0)", f_pct)
            else:
                ws.write(r, 2, "–", f_txt)
            ws.write_formula(r, 3, f"=IFERROR(SUMIFS({rng('S')},{D},{crit})/B{x},0)", f_pct)
            ws.write_formula(r, 4, f"=IFERROR(1-AVERAGEIFS({rng('K')},{D},{crit},{O},1),0)", f_pct)
            ws.write_formula(r, 5, f"=IFERROR(1-AVERAGEIFS({rng('L')},{D},{crit},{O},1),0)", f_pct)
            ws.write_formula(r, 6, f"=F{x}-E{x}", f_pts)
        lastr = first + len(items) - 1

        ch1 = wb.add_chart({"type": "column"})
        ch1.add_series({"name": "Accuracy – system", "categories": ["Dashboard", first, 0, lastr, 0],
                        "values": ["Dashboard", first, 4, lastr, 4], "fill": {"color": C_SYS}})
        ch1.add_series({"name": "Accuracy – final", "categories": ["Dashboard", first, 0, lastr, 0],
                        "values": ["Dashboard", first, 5, lastr, 5], "fill": {"color": C_FIN}})
        ch1.set_title({"name": f"Accuracy on overridden rows – {title}", "name_font": {"size": 10, "name": F}})
        ch1.set_y_axis({"num_format": "0%", "min": 0, "max": 1, "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
        ch1.set_legend({"position": "bottom"})
        ch1.set_size({"width": 430, "height": 235})
        ws.insert_chart(row, 8, ch1)

        ch2 = wb.add_chart({"type": "column"})
        ch2.add_series({"name": "OVA", "categories": ["Dashboard", first, 0, lastr, 0],
                        "values": ["Dashboard", first, 3, lastr, 3], "fill": {"color": "#1E3A8A"},
                        "data_labels": {"value": True, "num_format": "0%"}})
        ch2.set_title({"name": f"Share of overrides that helped (OVA) – {title}", "name_font": {"size": 10, "name": F}})
        ch2.set_y_axis({"num_format": "0%", "min": 0, "max": 1, "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
        ch2.set_legend({"none": True})
        ch2.set_size({"width": 430, "height": 235})
        ws.insert_chart(row, 15, ch2)

        row = max(first + len(items) + 2, row + 13)

    # ---------------- Insights sheet ----------------
    wi.hide_gridlines(2)
    wi.set_column(0, 0, 4)
    wi.set_column(1, 1, 120)
    wi.write(0, 1, "Key findings & recommendations", fmt(bold=True, font_size=18, font_color="#1E3A8A"))
    wi.write(1, 1, "Text generated at export time from the data currently selected in the app.", f_note)
    r = 3
    for head, lines in insight_blocks(df):
        wi.write(r, 1, head, f_h2)
        r += 1
        for line in lines:
            wi.write(r, 1, "• " + line, f_wrap)
            wi.set_row(r, 32 if len(line) > 115 else 18)
            r += 1
        r += 1

    ws.activate()
    wb.close()
    return buf.getvalue()


# ----------------------------------------------------------------------------
# Insight text (shared by app + Excel)
# ----------------------------------------------------------------------------
def insight_blocks(f: pd.DataFrame):
    o = f[f.Override == 1]
    if len(o) == 0:
        return [("No overrides in selection", ["Change the filters to include overridden forecasts."])]
    sz = seg_stats(o, "SizeBucket").set_index("SizeBucket")
    dirs = seg_stats(o, "Direction").set_index("Direction")
    big = seg_stats(o, "BigLabel").set_index("BigLabel")
    pr = seg_stats(o, ["PromoLabel", "Direction"])
    reg = seg_stats(o, "Region").set_index("Region")
    ov_reg = f.groupby("Region").Override.mean()

    def g(df_, k, col):
        return df_.loc[k, col] if k in df_.index else float("nan")

    ova = o.OVA.mean()
    fva = o.ErrSys.mean() - o.ErrFin.mean()
    pu = pr[(pr.PromoLabel == "Promotion") & (pr.Direction == "Up")]
    pd_ = pr[(pr.PromoLabel == "Promotion") & (pr.Direction == "Down")]
    blocks = [
        ("1 · Overall picture", [
            f"System accuracy is {1 - f.ErrSys.mean():.1%}; after planner changes it is {1 - f.ErrFin.mean():.1%}.",
            f"{f.Override.mean():.1%} of forecasts were overridden, with an average size of {o.AbsChange.mean():.0%}.",
            f"Only {ova:.1%} of overrides improved accuracy (OVA). On overridden rows planners are "
            f"{abs(fva):.1%} MAPE-points {'worse' if fva < 0 else 'better'} than the system (FVA {fva:+.1%}).",
        ]),
        ("2 · Where overrides add value", [
            f"Small overrides (up to 10%) work: OVA {g(sz, 'Up to 10%', 'OVA'):.0%}.",
            f"Small downward overrides: OVA {o[(o.BigChange == 0) & (o.Direction == 'Down')].OVA.mean():.0%}.",
            (f"Downward overrides during promotions: OVA {pd_.OVA.iloc[0]:.0%}." if len(pd_) else "No downward promotion overrides in selection."),
        ]),
        ("3 · Where overrides destroy value", [
            f"Big overrides (>25%): OVA only {g(big, 'Big (>25%)', 'OVA'):.0%}; accuracy drops from "
            f"{g(big, 'Big (>25%)', 'Acc_System'):.0%} to {g(big, 'Big (>25%)', 'Acc_Final'):.0%}.",
            f"Overrides above 50%: OVA {g(sz, 'Over 50%', 'OVA'):.0%}.",
            f"Upward overrides: OVA {g(dirs, 'Up', 'OVA'):.0%} vs downward {g(dirs, 'Down', 'OVA'):.0%} (planner optimism).",
            (f"Upward overrides during promotions: OVA only {pu.OVA.iloc[0]:.0%}, accuracy {pu.Acc_Final.iloc[0]:.0%}." if len(pu) else "No upward promotion overrides in selection."),
        ]),
        ("4 · Bias", [
            f"System bias {f.BiasSys.mean():+.1%} vs final bias {f.BiasFin.mean():+.1%} (positive = over-forecast).",
            f"On overridden rows, upward overrides push bias to {o[o.Direction == 'Up'].BiasFin.mean():+.0%} and "
            f"downward overrides to {o[o.Direction == 'Down'].BiasFin.mean():+.0%}: planners amplify errors in both directions.",
        ]),
        ("5 · Regions & product classes", [
            f"Override rate by region: " + ", ".join(f"{k} {v:.0%}" for k, v in ov_reg.items()) + ".",
            f"Best OVA region: {reg.OVA.idxmax()} ({reg.OVA.max():.0%}); worst: {reg.OVA.idxmin()} ({reg.OVA.min():.0%}).",
            "ABC: A-items are overridden most, but OVA is about the same across A/B/C – extra effort on important items does not pay off.",
            "XYZ: system accuracy falls from stable (X) to volatile (Z) items; overrides hurt in all three classes.",
        ]),
        ("6 · Five recommendations", [
            "Feedback loop: report accuracy and FVA to each planner every month (by direction, size, region).",
            "Guardrails & targeted automation: auto-accept system forecasts outside promotions; automate or challenge upward overrides; require justification above 25%.",
            "Explainability: show the main drivers behind each OK6 number (e.g. SHAP/LIME-style) to reduce the black-box distrust.",
            "Input instead of output adjustments: let planners enter cues (promo dates, shelf-space changes) so OK6 learns, and blend system and human forecasts with learned weights.",
            "Training & incentives: train planners on how OK6 works, address optimism and blame culture, and focus planner time on promotions and downward corrections.",
        ]),
    ]
    return blocks


# ----------------------------------------------------------------------------
# Load data
# ----------------------------------------------------------------------------
st.markdown(
    '<div class="hero"><h1>📊 Do planner overrides add value?</h1>'
    "<p>Daman Inc. · OK6 system forecast vs. planner-adjusted forecast · "
    "forecast accuracy, override value-add, bias and product classification</p></div>",
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown("### 🎛️ Filters")
    upload = st.file_uploader("Use a different Excel file (optional)", type=["xlsx"])


def read_any(src):
    names = pd.ExcelFile(src).sheet_names
    sheet = "Sheet1" if "Sheet1" in names else ("Data" if "Data" in names else names[0])
    return pd.read_excel(src, sheet_name=sheet)


if upload is not None:
    raw = read_any(upload)
elif os.path.exists(DATA_FILE):
    raw = read_any(DATA_FILE)
else:
    st.error(f"Put '{DATA_FILE}' in the same folder as app.py, or upload it in the sidebar.")
    st.stop()

D = prepare(raw)

with st.sidebar:
    regions = st.multiselect("Region", sorted(D.Region.unique()), default=sorted(D.Region.unique()))
    abc = st.multiselect("ABC class", sorted(D.ImportanceABC.unique()), default=sorted(D.ImportanceABC.unique()))
    xyz = st.multiselect("XYZ class", sorted(D.VariabilityXYZ.unique()), default=sorted(D.VariabilityXYZ.unique()))
    promo = st.multiselect("Promotion", ["No promotion", "Promotion"], default=["No promotion", "Promotion"])

F = D[D.Region.isin(regions) & D.ImportanceABC.isin(abc) & D.VariabilityXYZ.isin(xyz) & D.PromoLabel.isin(promo)]
if len(F) == 0:
    st.warning("No rows match the filters.")
    st.stop()
O = F[F.Override == 1]

with st.sidebar:
    st.markdown("---")
    st.markdown("### 📥 Excel dashboard")
    st.caption("Downloads a formatted workbook with live formulas, KPI cards, tables and charts for the current filter.")


@st.cache_data(show_spinner="Building Excel dashboard…")
def _xlsx(df):
    return build_excel(df)


with st.sidebar:
    st.download_button(
        "⬇️ Download Excel dashboard",
        data=_xlsx(F),
        file_name="Daman_Override_Dashboard.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
        type="primary",
    )
    st.caption(f"{len(F):,} of {len(D):,} rows selected")

# ----------------------------------------------------------------------------
# KPIs
# ----------------------------------------------------------------------------
acc_s, acc_f = 1 - F.ErrSys.mean(), 1 - F.ErrFin.mean()
fva = (O.ErrSys.mean() - O.ErrFin.mean()) if len(O) else 0
cols = st.columns(6)
cards = [
    kpi("Accuracy · system", f"{acc_s:.1%}", "OK6 baseline", C_SYS),
    kpi("Accuracy · final", f"{acc_f:.1%}", f"{acc_f - acc_s:+.1%} vs system", C_FIN),
    kpi("Overridden", f"{F.Override.mean():.1%}", f"{len(O):,} forecasts", "#6366F1"),
    kpi("Avg override size", f"{O.AbsChange.mean():.0%}" if len(O) else "–", "vs system forecast", "#8B5CF6"),
    kpi("OVA", f"{O.OVA.mean():.1%}" if len(O) else "–", "overrides that helped", C_GOOD if len(O) and O.OVA.mean() >= .5 else C_BAD),
    kpi("FVA", f"{fva:+.1%}", "MAPE pts (– = worse)", C_GOOD if fva > 0 else C_BAD),
]
for c, html in zip(cols, cards):
    c.markdown(html, unsafe_allow_html=True)
st.write("")

PLOT = dict(template="plotly_white", font=dict(family="Arial", size=13), margin=dict(l=10, r=10, t=50, b=10))

tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs(
    ["🏠 Overview", "🎯 Where overrides help", "⚖️ Bias", "🧩 Segments", "📝 Findings & tasks", "🗂️ Data"])

# ---------------- Overview ----------------
with tab1:
    a, b = st.columns([1.1, 1])
    with a:
        w = F.groupby("Week").agg(System=("AccSys", "mean"), Final=("AccFin", "mean")).reset_index()
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=w.Week, y=w.System, name="System (OK6)", mode="lines+markers", line=dict(color=C_SYS, width=3)))
        fig.add_trace(go.Scatter(x=w.Week, y=w.Final, name="Final (planner)", mode="lines+markers", line=dict(color=C_FIN, width=3)))
        fig.update_layout(title="Forecast accuracy by period", yaxis_tickformat=".0%", xaxis_title="Period (week)", legend=dict(orientation="h", y=-0.2), **PLOT)
        st.plotly_chart(fig, width="stretch")
    with b:
        cnt = F.Direction.value_counts().reindex(["Up", "Down", "None"]).fillna(0)
        fig = go.Figure(go.Pie(labels=["Raised", "Lowered", "Not changed"], values=cnt.values, hole=.6,
                               marker=dict(colors=[C_FIN, "#6366F1", "#CBD5E1"]), textinfo="percent+label"))
        fig.update_layout(title="What planners did", showlegend=False, **PLOT)
        st.plotly_chart(fig, width="stretch")
    a, b = st.columns(2)
    with a:
        r = F.groupby("Region").Override.mean().reset_index()
        fig = px.bar(r, x="Region", y="Override", text=r.Override.map("{:.0%}".format), color_discrete_sequence=["#6366F1"])
        fig.update_layout(title="Share of forecasts overridden, by region", yaxis_tickformat=".0%", yaxis_title=None, **PLOT)
        st.plotly_chart(fig, width="stretch")
    with b:
        r = F.groupby("PromoLabel").Override.mean().reset_index()
        fig = px.bar(r, x="PromoLabel", y="Override", text=r.Override.map("{:.0%}".format), color_discrete_sequence=["#8B5CF6"])
        fig.update_layout(title="Share overridden: promotion vs. no promotion", yaxis_tickformat=".0%", yaxis_title=None, xaxis_title=None, **PLOT)
        st.plotly_chart(fig, width="stretch")
    callout(f"<b>Bottom line:</b> planners touched {F.Override.mean():.0%} of forecasts, but only {O.OVA.mean():.0%} of those changes "
            f"made the forecast better. Accuracy went from {acc_s:.0%} (system) to {acc_f:.0%} (final).", "warn")

# ---------------- Where overrides help ----------------
with tab2:
    if len(O) == 0:
        st.info("No overrides in the current selection.")
    else:
        sz = seg_stats(O, "SizeBucket")
        sz["SizeBucket"] = pd.Categorical(sz.SizeBucket, SIZE_ORDER, ordered=True)
        sz = sz.sort_values("SizeBucket")
        a, b = st.columns(2)
        with a:
            fig = px.bar(sz, x="SizeBucket", y="OVA", text=sz.OVA.map("{:.0%}".format), color="OVA",
                         color_continuous_scale=["#DC2626", "#FBBF24", "#16A34A"], range_color=[0, 1])
            fig.add_hline(y=0.5, line_dash="dash", line_color="#64748B", annotation_text="50% = coin flip")
            fig.update_layout(title="Override value-add by override size", yaxis_tickformat=".0%", coloraxis_showscale=False,
                              xaxis_title=None, yaxis_title=None, **PLOT)
            st.plotly_chart(fig, width="stretch")
        with b:
            m = sz.melt(id_vars="SizeBucket", value_vars=["Acc_System", "Acc_Final"], var_name="Forecast", value_name="Accuracy")
            m["Forecast"] = m.Forecast.map({"Acc_System": "System", "Acc_Final": "Final (planner)"})
            fig = px.bar(m, x="SizeBucket", y="Accuracy", color="Forecast", barmode="group",
                         color_discrete_map={"System": C_SYS, "Final (planner)": C_FIN})
            fig.update_layout(title="Accuracy on overridden rows, by size", yaxis_tickformat=".0%", xaxis_title=None, legend=dict(orientation="h", y=-0.2), **PLOT)
            st.plotly_chart(fig, width="stretch")

        a, b = st.columns(2)
        with a:
            h = seg_stats(O, ["Direction", "BigLabel"])
            piv = h.pivot(index="Direction", columns="BigLabel", values="OVA")
            fig = px.imshow(piv, text_auto=".0%", color_continuous_scale=["#DC2626", "#FBBF24", "#16A34A"], zmin=0, zmax=1, aspect="auto")
            fig.update_layout(title="OVA: direction × size", coloraxis_showscale=False, xaxis_title=None, yaxis_title=None, **PLOT)
            st.plotly_chart(fig, width="stretch")
        with b:
            h = seg_stats(O, ["PromoLabel", "Direction"])
            fig = px.bar(h, x="PromoLabel", y="OVA", color="Direction", barmode="group", text=h.OVA.map("{:.0%}".format),
                         color_discrete_map={"Up": C_FIN, "Down": "#6366F1"})
            fig.add_hline(y=0.5, line_dash="dash", line_color="#64748B")
            fig.update_layout(title="OVA: promotion × direction", yaxis_tickformat=".0%", xaxis_title=None, legend=dict(orientation="h", y=-0.2), **PLOT)
            st.plotly_chart(fig, width="stretch")

        for head, lines in insight_blocks(F)[1:3]:
            callout(f"<b>{head}</b><br>" + "<br>".join("• " + l for l in lines), "good" if head.startswith("2") else "bad")

# ---------------- Bias ----------------
with tab3:
    a, b = st.columns(2)
    with a:
        bb = pd.DataFrame({"Forecast": ["System", "Final (planner)"], "Bias": [F.BiasSys.mean(), F.BiasFin.mean()]})
        fig = px.bar(bb, x="Forecast", y="Bias", color="Forecast", text=bb.Bias.map("{:+.1%}".format),
                     color_discrete_map={"System": C_SYS, "Final (planner)": C_FIN})
        fig.update_layout(title="Average bias, all forecasts (positive = too high)", yaxis_tickformat=".0%", showlegend=False, xaxis_title=None, **PLOT)
        st.plotly_chart(fig, width="stretch")
    with b:
        if len(O):
            t = O.groupby("Direction")[["BiasSys", "BiasFin"]].mean().reset_index().melt(id_vars="Direction", var_name="Forecast", value_name="Bias")
            t["Forecast"] = t.Forecast.map({"BiasSys": "System", "BiasFin": "Final (planner)"})
            fig = px.bar(t, x="Direction", y="Bias", color="Forecast", barmode="group", text=t.Bias.map("{:+.0%}".format),
                         color_discrete_map={"System": C_SYS, "Final (planner)": C_FIN})
            fig.update_layout(title="Bias on overridden rows, by override direction", yaxis_tickformat=".0%", legend=dict(orientation="h", y=-0.2), xaxis_title=None, **PLOT)
            st.plotly_chart(fig, width="stretch")
    r = F.groupby("Region")[["BiasSys", "BiasFin"]].mean().reset_index().melt(id_vars="Region", var_name="Forecast", value_name="Bias")
    r["Forecast"] = r.Forecast.map({"BiasSys": "System", "BiasFin": "Final (planner)"})
    fig = px.bar(r, x="Region", y="Bias", color="Forecast", barmode="group", color_discrete_map={"System": C_SYS, "Final (planner)": C_FIN})
    fig.update_layout(title="Bias by region", yaxis_tickformat=".1%", legend=dict(orientation="h", y=-0.2), **PLOT)
    st.plotly_chart(fig, width="stretch")
    callout("Planners over-forecast when they raise numbers and under-forecast when they lower them – changes are large "
            "compared with the real error, so bias is amplified in both directions.", "info")

# ---------------- Segments ----------------
with tab4:
    if len(O) == 0:
        st.info("No overrides in the current selection.")
    else:
        a, b = st.columns(2)
        with a:
            h = O.groupby(["ImportanceABC", "VariabilityXYZ"]).OVA.mean().reset_index()
            piv = h.pivot(index="ImportanceABC", columns="VariabilityXYZ", values="OVA")
            fig = px.imshow(piv, text_auto=".0%", color_continuous_scale=["#DC2626", "#FBBF24", "#16A34A"], zmin=0, zmax=1, aspect="auto")
            fig.update_layout(title="OVA: ABC × XYZ", coloraxis_showscale=False, **PLOT)
            st.plotly_chart(fig, width="stretch")
        with b:
            h = F.groupby(["Region", "ImportanceABC"]).Override.mean().reset_index()
            piv = h.pivot(index="Region", columns="ImportanceABC", values="Override")
            fig = px.imshow(piv, text_auto=".0%", color_continuous_scale="Purples", aspect="auto")
            fig.update_layout(title="Override rate: region × ABC", coloraxis_showscale=False, **PLOT)
            st.plotly_chart(fig, width="stretch")

        for by, label in [("Region", "Region"), ("ImportanceABC", "ABC class"), ("VariabilityXYZ", "XYZ class")]:
            s = seg_stats(O, by).rename(columns={by: label})
            st.markdown(f"**By {label}**")
            st.dataframe(
                s.style.format({"OVA": "{:.1%}", "Acc_System": "{:.1%}", "Acc_Final": "{:.1%}", "FVA": "{:+.1%}", "Overrides": "{:,}"})
                 .background_gradient(subset=["OVA"], cmap="RdYlGn", vmin=0, vmax=1),
                width="stretch", hide_index=True)

# ---------------- Findings & tasks ----------------
with tab5:
    st.subheader("Task 1 · Consequences of forecast inaccuracy")
    c1, c2, c3 = st.columns(3)
    c1.markdown("**Over-forecasting**\n- Excess inventory, higher storage cost\n- Medicines expire → write-offs\n- Cash tied up\n- Wasted ingredients and factory time\n- Returns and discounts")
    c2.markdown("**Under-forecasting**\n- Stockouts and lost sales\n- Lost shelf space and retailer trust\n- Rush orders, airfreight, premium API prices\n- Unstable production and QA release plans")
    c3.markdown("**In general**\n- Errors ripple through every plan\n- Stockouts *and* excess at the same time\n- Sales vs. Finance conflict\n- Every function builds its own forecast")

    st.subheader("Task 2 · Why planners override – and is it valid?")
    st.dataframe(pd.DataFrame([
        ["Information the system lacks (shelf space, delays, reformulation)", "Valid", "Real knowledge; better entered as input cues"],
        ["Early flu / allergy season", "Partly valid", "Add live data to the system"],
        ["Promotion uplift", "Partly valid", "Planners know the details, but upward promo overrides perform worst"],
        ["Experience / gut feeling", "Weak", "Optimism and overconfidence"],
        ["Distrust of the black box", "Understandable, not a valid reason", "Fix with explainability"],
        ["Fear of blame / 'better too much than too little'", "Weak", "Creates systematic over-forecasting"],
        ["Need to defend numbers", "Weak", "Process problem – explain the system forecast instead"],
        ["Reacting to last miss", "Weak", "Overreaction to one data point"],
    ], columns=["Reason", "Validity", "Comment"]), width="stretch", hide_index=True)

    st.subheader("Task 3 · Findings from the data (updates with filters)")
    for head, lines in insight_blocks(F)[:5]:
        callout(f"<b>{head}</b><br>" + "<br>".join("• " + l for l in lines), "info")

    st.subheader("Task 4 · Five suggestions")
    for line in insight_blocks(F)[5][1]:
        callout(line, "good")

# ---------------- Data ----------------
with tab6:
    show = ["ProductID", "Region", "Week", "ImportanceABC", "VariabilityXYZ", "Promotion", "ActualSales", "SystemForecast",
            "FinalForecast", "AccSys", "AccFin", "Override", "Direction", "AbsChange", "OVA", "BiasSys", "BiasFin"]
    st.dataframe(F[show], width="stretch", height=500, hide_index=True)
    st.download_button("⬇️ Download calculated data (CSV)", F.to_csv(index=False).encode(), "daman_calculated.csv", "text/csv")