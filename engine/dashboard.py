"""
dashboard.py  —  Professional Founder Analytics Dashboard
Source : output/kpi/kpi_monthly.csv  +  output/kpi/kpi_summary.csv
Run    : streamlit run dashboard.py
"""

import json, os, sys
from pathlib import Path
from datetime import datetime

import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

# ── Paths & Config ─────────────────────────────────────────────
ROOT_DIR = Path(__file__).parent.parent
KPI_DIR  = ROOT_DIR / "output" / "kpi"

_cfg = ROOT_DIR / "config.json"
config  = json.load(open(_cfg)) if _cfg.exists() else {}
COMPANY = config.get("company_name", "SaaS Co.")
TH      = config.get("thresholds", {})

TH_CHURN_OK  = TH.get("churn_rate_healthy",    2.0)
TH_CHURN_BAD = TH.get("churn_rate_critical",   5.0)
TH_LTV_CAC   = TH.get("ltv_cac_healthy",       3.0)
TH_RW_SAFE   = TH.get("runway_months_safe",   12.0)
TH_RW_CRIT   = TH.get("runway_months_critical", 6.0)
TH_PAYBACK   = TH.get("cac_payback_months",   18.0)
TH_GM        = TH.get("gross_margin_pct",     70.0)

# ── Semantic Color System ──────────────────────────────────────
# Every color has ONE meaning — never used arbitrarily
# TEAL   = growth / revenue metrics
# GREEN  = healthy / on-target
# AMBER  = watch zone / caution
# CORAL  = action needed / critical
# VIOLET = unit economics (LTV, CAC)
# NAVY   = brand / UI chrome
C = dict(
    navy    = "#1B2A4A",
    navy2   = "#243352",
    teal    = "#0B7A8A",
    teal_l  = "#E0F4F6",
    green   = "#1B7F4F",
    green_l = "#E6F5ED",
    amber   = "#D97706",
    amber_l = "#FEF3C7",
    coral   = "#DC2626",
    coral_l = "#FEE2E2",
    violet  = "#6D28D9",
    violet_l= "#EDE9FE",
    slate   = "#64748B",
    slate_l = "#F1F5F9",
    border  = "#E2E8F0",
    grid    = "#F1F5F9",
    white   = "#FFFFFF",
    bg      = "#F8FAFC",
    text    = "#1E293B",
)

# ── Page config ────────────────────────────────────────────────
st.set_page_config(
    page_title=f"{COMPANY} · Analytics",
    page_icon="📊", layout="wide",
    initial_sidebar_state="expanded",
)

# ── Global CSS ────────────────────────────────────────────────
st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

html, body, [data-testid="stAppViewContainer"] {{
    background: {C['bg']};
    font-family: 'Inter', -apple-system, sans-serif;
    color: {C['text']};
}}
[data-testid="stAppViewContainer"] > .main {{
    background: {C['bg']};
}}

/* ── Sidebar ── */
[data-testid="stSidebar"] {{
    background: linear-gradient(160deg, {C['navy']} 0%, {C['navy2']} 100%);
    border-right: 1px solid rgba(255,255,255,0.06);
}}
[data-testid="stSidebar"] * {{ color: #94A3B8 !important; }}
[data-testid="stSidebar"] .sidebar-brand-name {{
    color: #FFFFFF !important; font-weight: 800;
}}
section[data-testid="stSidebar"] label {{
    font-size: 0.82rem !important;
    font-weight: 500 !important;
    color: #CBD5E1 !important;
    padding: 6px 0 !important;
}}
section[data-testid="stSidebar"] .stRadio div[role="radiogroup"] {{
    gap: 2px;
}}

/* ── KPI Cards ── */
.kpi-card {{
    background: {C['white']};
    border-radius: 10px;
    padding: 18px 20px 14px 20px;
    border-left: 3px solid {C['teal']};
    box-shadow: 0 1px 3px rgba(0,0,0,0.06), 0 1px 2px rgba(0,0,0,0.04);
    height: 100%;
    transition: box-shadow 0.15s ease;
}}
.kpi-card:hover {{
    box-shadow: 0 4px 12px rgba(0,0,0,0.1);
}}
.kpi-card.c-green  {{ border-left-color: {C['green']};  }}
.kpi-card.c-amber  {{ border-left-color: {C['amber']};  }}
.kpi-card.c-coral  {{ border-left-color: {C['coral']};  }}
.kpi-card.c-violet {{ border-left-color: {C['violet']}; }}
.kpi-card.c-navy   {{ border-left-color: {C['navy']};   }}

.kpi-label {{
    font-size: 0.68rem; font-weight: 700;
    letter-spacing: 0.09em; text-transform: uppercase;
    color: {C['slate']}; margin-bottom: 6px;
}}
.kpi-value {{
    font-size: 1.6rem; font-weight: 800;
    color: {C['navy']}; line-height: 1;
    margin-bottom: 4px;
}}
.kpi-sub {{
    font-size: 0.72rem; color: {C['slate']}; margin-top: 4px;
}}
.kpi-pill {{
    display: inline-flex; align-items: center;
    padding: 2px 9px; border-radius: 99px;
    font-size: 0.67rem; font-weight: 700;
    margin-top: 8px; gap: 4px;
}}
.pill-green  {{ background: {C['green_l']};  color: {C['green']};  }}
.pill-amber  {{ background: {C['amber_l']};  color: {C['amber']};  }}
.pill-coral  {{ background: {C['coral_l']};  color: {C['coral']};  }}
.pill-violet {{ background: {C['violet_l']}; color: {C['violet']}; }}

/* ── Page header ── */
.page-title {{
    font-size: 1.4rem; font-weight: 800;
    color: {C['navy']}; margin: 0 0 2px 0;
}}
.page-sub {{
    font-size: 0.8rem; color: {C['slate']}; margin-bottom: 20px;
}}

/* ── Section header ── */
.sec-hdr {{
    font-size: 0.78rem; font-weight: 700; text-transform: uppercase;
    letter-spacing: 0.08em; color: {C['slate']};
    padding-bottom: 8px; border-bottom: 2px solid {C['teal']};
    margin-bottom: 12px; display: block;
}}

/* ── Chart wrapper ── */
.chart-box {{
    background: {C['white']};
    border-radius: 10px; padding: 16px 16px 8px 16px;
    box-shadow: 0 1px 3px rgba(0,0,0,0.06);
    margin-bottom: 14px;
}}
.chart-title {{
    font-size: 0.82rem; font-weight: 700; color: {C['navy']};
    margin-bottom: 2px;
}}
.chart-sub {{
    font-size: 0.7rem; color: {C['slate']}; margin-bottom: 6px;
}}

/* ── Insight pills ── */
.ins-ok   {{ background:{C['green_l']}; border-left:3px solid {C['green']};
             padding:11px 14px; border-radius:8px; margin:4px 0;
             font-size:0.82rem; color:#1a3d2b; line-height:1.5; }}
.ins-warn {{ background:{C['amber_l']}; border-left:3px solid {C['amber']};
             padding:11px 14px; border-radius:8px; margin:4px 0;
             font-size:0.82rem; color:#78350f; line-height:1.5; }}
.ins-bad  {{ background:{C['coral_l']}; border-left:3px solid {C['coral']};
             padding:11px 14px; border-radius:8px; margin:4px 0;
             font-size:0.82rem; color:#7f1d1d; line-height:1.5; }}

/* ── Scenario param box ── */
.param-box {{
    background:{C['white']}; border-radius:10px; padding:16px 18px;
    box-shadow:0 1px 3px rgba(0,0,0,0.06); margin-bottom:10px;
}}
.param-label {{
    font-size:0.72rem; font-weight:700; text-transform:uppercase;
    letter-spacing:0.07em; color:{C['slate']}; margin-bottom:2px;
}}
.param-desc {{
    font-size:0.7rem; color:{C['slate']}; margin-bottom:8px;
}}

/* ── Misc ── */
#MainMenu, footer, header {{ visibility:hidden; }}
.block-container {{ padding-top:1.6rem; padding-bottom:1rem; }}
div[data-testid="stSlider"] label {{
    font-size:0.75rem !important; font-weight:600 !important;
    color:{C['navy']} !important;
}}
</style>
""", unsafe_allow_html=True)


# ═══════════════════════════════════════════════════════════════
# DATA
# ═══════════════════════════════════════════════════════════════

@st.cache_data(show_spinner=False)
def load_data():
    mp = KPI_DIR / "kpi_monthly.csv"
    sp = KPI_DIR / "kpi_summary.csv"
    if not mp.exists() or not sp.exists():
        return pd.DataFrame(), pd.Series()
    df_m  = pd.read_csv(mp)
    df_s  = pd.read_csv(sp)
    return df_m, df_s.iloc[0] if not df_s.empty else pd.Series()

df, ks = load_data()

if df.empty:
    st.error("KPI files not found — run `python engine/kpi.py` first.")
    st.stop()

def _v(key, d=0.0):
    try:
        x = float(ks.get(key, d))
        return d if (np.isnan(x) or np.isinf(x)) else x
    except: return d

def _r(row, key, d=0.0):
    try:
        x = float(row.get(key, d))
        return d if (np.isnan(x) or np.isinf(x)) else x
    except: return d

def fc(x): return f"Rs. {x:,.0f}"
def fp(x): return f"{x:.1f}%"
def fx(x): return f"{x:.2f}x"

def pill(val, good_hi, w, b, extra=""):
    if good_hi:
        if val >= w:   cls, lbl = "pill-green",  "Healthy"
        elif val >= b: cls, lbl = "pill-amber",  "Watch"
        else:          cls, lbl = "pill-coral",  "Action"
    else:
        if val <= w:   cls, lbl = "pill-green",  "Healthy"
        elif val <= b: cls, lbl = "pill-amber",  "Watch"
        else:          cls, lbl = "pill-coral",  "Action"
    dot = {"pill-green":"●","pill-amber":"●","pill-coral":"●"}.get(cls,"")
    return f'<span class="kpi-pill {cls}">{dot} {lbl}{extra}</span>'


# ═══════════════════════════════════════════════════════════════
# CHART THEME  — everything explicit, nothing ambiguous
# ═══════════════════════════════════════════════════════════════

BASE_LAYOUT = dict(
    paper_bgcolor = "rgba(0,0,0,0)",
    plot_bgcolor  = "rgba(0,0,0,0)",
    font          = dict(family="Inter,-apple-system,sans-serif",
                         size=11, color=C['slate']),
    margin        = dict(l=8, r=8, t=10, b=8),
    legend        = dict(
        orientation="h", yanchor="bottom", y=1.04,
        xanchor="left",  x=0,
        bgcolor="rgba(0,0,0,0)",
        font=dict(size=10, color=C['slate']),
        itemsizing="constant",
        traceorder="normal",
    ),
    xaxis = dict(
        showgrid=False, zeroline=False,
        showline=True,  linecolor=C['border'],
        tickfont=dict(size=10, color=C['slate']),
        title_font=dict(size=10, color=C['slate']),
    ),
    yaxis = dict(
        showgrid=True, gridcolor=C['grid'], gridwidth=1,
        zeroline=False, showline=False,
        tickfont=dict(size=10, color=C['slate']),
        title_font=dict(size=10, color=C['slate']),
    ),
    hoverlabel = dict(
        bgcolor="#1E293B",
        bordercolor="#334155",
        font_size=11,
        font_color="#F8FAFC",
        font_family="Inter,sans-serif",
        namelength=-1,
    ),
    hovermode = "x unified",
)

def mk_fig(title="", sub="", h=320, rows=1, cols=1,
           shared_x=False, specs=None, subplot_titles=None):
    if rows > 1 or cols > 1:
        kw = dict(shared_xaxes=shared_x,
                  vertical_spacing=0.14)
        if specs:          kw["specs"]           = specs
        if subplot_titles: kw["subplot_titles"]  = subplot_titles
        fig = make_subplots(rows=rows, cols=cols, **kw)
    else:
        fig = go.Figure()
    fig.update_layout(**BASE_LAYOUT, height=h)
    return fig

def chart(fig, title="", sub=""):
    html  = f'<div class="chart-box">'
    if title: html += f'<div class="chart-title">{title}</div>'
    if sub:   html += f'<div class="chart-sub">{sub}</div>'
    st.markdown(html, unsafe_allow_html=True)
    st.plotly_chart(fig, use_container_width=True,
                    config={"displayModeBar": False})
    st.markdown('</div>', unsafe_allow_html=True)

def kcard(label, val, sub="", color="c-teal", pill_html=""):
    sub_html = f'<div class="kpi-sub">{sub}</div>' if sub else ""
    return (
        f'<div class="kpi-card {color}">' +
        f'<div class="kpi-label">{label}</div>' +
        f'<div class="kpi-value">{val}</div>' +
        sub_html +
        pill_html +
        '</div>'
    )

def sec(title):
    st.markdown(f'<span class="sec-hdr">{title}</span>',
                unsafe_allow_html=True)

def ins(text, s="ok"):
    st.markdown(f'<div class="ins-{s}">{text}</div>',
                unsafe_allow_html=True)

def gap(px=12):
    st.markdown(f"<div style='height:{px}px'></div>",
                unsafe_allow_html=True)

def color_for(val, good_hi, w, b):
    if good_hi: return C['green'] if val>=w else C['amber'] if val>=b else C['coral']
    else:       return C['green'] if val<=w else C['amber'] if val<=b else C['coral']


# ═══════════════════════════════════════════════════════════════
# SIDEBAR
# ═══════════════════════════════════════════════════════════════

with st.sidebar:
    st.markdown(f"""
    <div style="padding:16px 4px 24px;">
      <div class="sidebar-brand-name"
           style="font-size:1.05rem;font-weight:800;
                  color:#FFFFFF;letter-spacing:.01em;">{COMPANY}</div>
      <div style="font-size:.68rem;color:#64748B;text-transform:uppercase;
                  letter-spacing:.1em;margin-top:3px;">Founder Analytics</div>
    </div>""", unsafe_allow_html=True)

    page = st.radio("Navigation", [
        "Overview",
        "Revenue",
        "Customers",
        "Unit Economics",
        "Cash Flow",
        "Scenario Lab",
    ], label_visibility="collapsed")

    st.markdown("<hr style='border-color:rgba(255,255,255,.08);margin:10px 0'>",
                unsafe_allow_html=True)

    months_all = sorted(df["month"].astype(str).unique())
    if len(months_all) >= 2:
        rng = st.select_slider(
            "Date Range", options=months_all,
            value=(months_all[0], months_all[-1]),
        )
        df_f = df[(df["month"].astype(str) >= rng[0]) &
                  (df["month"].astype(str) <= rng[1])
                  ].reset_index(drop=True)
    else:
        df_f = df.copy()
        rng  = (months_all[0], months_all[-1]) if months_all else ("", "")

    st.markdown(f"""
    <div style="font-size:.7rem;color:#64748B;line-height:2;margin-top:8px;">
      <span style="color:#94A3B8;font-weight:600;">Period</span><br>
      {rng[0]} → {rng[1]}<br>
      <span style="color:#94A3B8;font-weight:600;">Months</span>
      &nbsp;{len(df_f)}<br>
      <span style="color:#94A3B8;font-weight:600;">Updated</span>
      &nbsp;{datetime.today().strftime('%d %b %Y')}
    </div>""", unsafe_allow_html=True)

    st.markdown("""
    <div style="margin-top:20px;font-size:.68rem;line-height:2;color:#475569;">
      <span style="color:#94A3B8;font-weight:600;">COLOR SYSTEM</span><br>
      <span style="color:#0B7A8A;">■</span> Teal &nbsp;= Revenue / Growth<br>
      <span style="color:#1B7F4F;">■</span> Green = Healthy / On Target<br>
      <span style="color:#D97706;">■</span> Amber = Watch Zone<br>
      <span style="color:#DC2626;">■</span> Coral = Action Needed<br>
      <span style="color:#6D28D9;">■</span> Violet = Unit Economics
    </div>""", unsafe_allow_html=True)


# ═══════════════════════════════════════════════════════════════
# PAGE 1 — OVERVIEW
# ═══════════════════════════════════════════════════════════════

if page == "Overview":
    st.markdown('<p class="page-title">Financial Overview</p>',
                unsafe_allow_html=True)
    st.markdown(f'<p class="page-sub">Full-year performance · '
                f'{rng[0]} to {rng[1]} · {len(df_f)} months</p>',
                unsafe_allow_html=True)

    # Row 1
    c1, c2, c3, c4 = st.columns(4)
    gm   = _v("avg_gross_margin_pct")
    nm   = _v("avg_net_margin_pct")
    with c1: st.markdown(kcard(
        "Total Revenue", fc(_v("total_revenue")),
        f"Paid {fc(_v('total_paid_revenue'))}"),
        unsafe_allow_html=True)
    with c2: st.markdown(kcard(
        "Final ARR", fc(_v("final_arr")),
        f"Net MRR {fc(_v('final_net_mrr'))}"),
        unsafe_allow_html=True)
    with c3: st.markdown(kcard(
        "Gross Margin", fp(gm),
        f"Benchmark > {TH_GM}%",
        "c-green" if gm >= TH_GM else "c-amber",
        pill(gm, True, TH_GM, 50)),
        unsafe_allow_html=True)
    with c4: st.markdown(kcard(
        "Net Margin", fp(nm),
        "Operating profitability",
        "c-green" if nm >= 10 else "c-amber" if nm >= 0 else "c-coral",
        pill(nm, True, 10, 0)),
        unsafe_allow_html=True)

    gap()

    # Row 2
    c1, c2, c3, c4 = st.columns(4)
    ch  = _v("avg_monthly_churn_rate_pct")
    ltc = _v("avg_ltv_cac_ratio")
    pb  = _v("avg_cac_payback_months")
    mg  = _v("avg_mom_growth_pct")

    with c1: st.markdown(kcard(
        "Monthly Churn Rate", fp(ch),
        f"Annual {fp(_v('avg_annual_churn_rate_pct'))}",
        "c-green" if ch <= TH_CHURN_OK else "c-amber" if ch <= TH_CHURN_BAD else "c-coral",
        pill(ch, False, TH_CHURN_OK, TH_CHURN_BAD)),
        unsafe_allow_html=True)
    with c2: st.markdown(kcard(
        "LTV : CAC Ratio", fx(ltc),
        f"Benchmark > {TH_LTV_CAC}x", "c-violet",
        pill(ltc, True, TH_LTV_CAC, 1)),
        unsafe_allow_html=True)
    with c3: st.markdown(kcard(
        "CAC Payback", f"{pb:.1f} months",
        f"Benchmark < {TH_PAYBACK} months",
        "c-green" if 0 < pb <= TH_PAYBACK else "c-amber",
        pill(pb, False, TH_PAYBACK, TH_PAYBACK*2) if pb>0 else ""),
        unsafe_allow_html=True)
    with c4: st.markdown(kcard(
        "Avg MoM Growth", fp(mg),
        "Monthly revenue growth rate",
        "c-green" if mg >= 10 else "c-amber" if mg >= 3 else "c-coral",
        pill(mg, True, 10, 3)),
        unsafe_allow_html=True)

    gap(20)

    # Chart R1 — Revenue breakdown + Margin
    col1, col2 = st.columns([3, 2])
    with col1:
        fig = mk_fig(h=310)
        months = df_f["month"].astype(str)
        fig.add_bar(x=months, y=df_f["paid_revenue"],
                    name="Paid Revenue", marker_color=C['green'],
                    hovertemplate="<b>Paid Revenue</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        fig.add_bar(x=months, y=df_f["partial_revenue"],
                    name="Partial Revenue", marker_color=C['amber'],
                    hovertemplate="<b>Partial Revenue</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        fig.add_bar(x=months, y=df_f["not_paid_revenue"],
                    name="Pending Revenue", marker_color=C['coral'],
                    hovertemplate="<b>Pending Revenue</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        fig.add_scatter(x=months, y=df_f["net_mrr"],
                        name="Net MRR", mode="lines+markers",
                        line=dict(color=C['teal'], width=2.5, dash="dot"),
                        marker=dict(size=5, color=C['teal']),
                        hovertemplate="<b>Net MRR</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        fig.update_layout(barmode="stack",
                          yaxis_title="Amount (Rs.)",
                          xaxis_title="Month")
        chart(fig, "Monthly Revenue Breakdown",
              "Stacked: Paid (Green) · Partial (Amber) · Pending (Coral) + Net MRR trend (Teal dashed)")

    with col2:
        fig = mk_fig(h=310)
        months = df_f["month"].astype(str)
        gm_cols = [C['green'] if x >= TH_GM else C['amber'] if x >= 50 else C['coral']
                   for x in df_f["gross_margin_pct"]]
        fig.add_bar(x=months, y=df_f["gross_margin_pct"],
                    name="Gross Margin %", marker_color=gm_cols,
                    hovertemplate="<b>Gross Margin</b><br>%{x}<br>%{y:.1f}%<extra></extra>")
        fig.add_scatter(x=months, y=df_f["net_margin_pct"],
                        name="Net Margin %", mode="lines+markers",
                        line=dict(color=C['navy'], width=2),
                        marker=dict(size=5),
                        hovertemplate="<b>Net Margin</b><br>%{x}<br>%{y:.1f}%<extra></extra>")
        fig.add_hline(y=TH_GM, line_dash="dot", line_color=C['amber'],
                      line_width=1.5,
                      annotation_text=f"Gross target {TH_GM}%",
                      annotation_font_size=9,
                      annotation_font_color=C['amber'])
        fig.update_layout(yaxis_title="Margin (%)", xaxis_title="Month")
        chart(fig, "Gross & Net Margin Trend",
              "Bars = Gross Margin % · Line = Net Margin % · Dashed = Target")

    # Chart R2 — Customer movement + MoM
    col1, col2 = st.columns(2)
    with col1:
        fig = mk_fig(h=300)
        months = df_f["month"].astype(str)
        fig.add_bar(x=months, y=df_f["new_customers"],
                    name="New Customers", marker_color=C['green'], opacity=0.85,
                    hovertemplate="<b>New Customers</b><br>%{x}<br>Count: %{y}<extra></extra>")
        fig.add_bar(x=months, y=[-x for x in df_f["churned_customers"]],
                    name="Churned Customers", marker_color=C['coral'], opacity=0.85,
                    hovertemplate="<b>Churned</b><br>%{x}<br>Count: %{y}<extra></extra>")
        fig.add_scatter(x=months, y=df_f["end_customers"],
                        name="Total Active (right axis)",
                        mode="lines+markers",
                        line=dict(color=C['navy'], width=2),
                        marker=dict(size=5, color=C['navy']),
                        yaxis="y2",
                        hovertemplate="<b>Active Customers</b><br>%{x}<br>Count: %{y}<extra></extra>")
        fig.update_layout(
            barmode="relative",
            yaxis=dict(title="New / Churned Count",
                       showgrid=True, gridcolor=C['grid']),
            yaxis2=dict(title="Total Active Customers",
                        overlaying="y", side="right",
                        showgrid=False,
                        tickfont=dict(size=10, color=C['navy'])),
        )
        chart(fig, "Customer Movement",
              "Bars: New (Green, up) vs Churned (Coral, down) · Line: Total active (right axis)")

    with col2:
        fig = mk_fig(h=300)
        months = df_f["month"].astype(str)
        mom_c = [C['green'] if x >= 5 else C['amber'] if x >= 0 else C['coral']
                 for x in df_f["mom_growth_pct"]]
        fig.add_bar(x=months, y=df_f["mom_growth_pct"],
                    name="MoM Revenue Growth (%)",
                    marker_color=mom_c,
                    hovertemplate="<b>MoM Growth</b><br>%{x}<br>%{y:.1f}%<extra></extra>")
        fig.add_hline(y=0, line_color=C['border'], line_width=1)
        fig.add_hline(y=5, line_dash="dot", line_color=C['green'],
                      line_width=1.5,
                      annotation_text="5% target",
                      annotation_font_size=9,
                      annotation_font_color=C['green'])
        fig.update_layout(yaxis_title="Growth (%)", xaxis_title="Month")
        chart(fig, "Month-over-Month Revenue Growth",
              "Green ≥ 5% · Amber = 0–5% · Coral = negative growth")

    # Auto Insights
    gap(8)
    sec("Auto Insights")
    ic1, ic2 = st.columns(2)
    all_ins = []

    # Churn
    if ch <= TH_CHURN_OK:
        all_ins.append(("ok",
            f"<b>Churn {ch:.1f}%</b> — Healthy retention. "
            f"Below {TH_CHURN_OK}% benchmark. Keep onboarding strong."))
    elif ch <= TH_CHURN_BAD:
        all_ins.append(("warn",
            f"<b>Churn {ch:.1f}%</b> — Elevated above {TH_CHURN_OK}% benchmark. "
            f"Run exit surveys. Check month-3 drop-off patterns."))
    else:
        all_ins.append(("bad",
            f"<b>Churn {ch:.1f}%</b> — Critical. MRR is actively eroding. "
            f"Launch retention programme immediately."))
    # LTV:CAC
    if ltc >= TH_LTV_CAC:
        all_ins.append(("ok",
            f"<b>LTV:CAC {ltc:.2f}x</b> — Strong unit economics. "
            f"Above {TH_LTV_CAC}x threshold. Customer acquisition is justified."))
    elif ltc > 1:
        all_ins.append(("warn",
            f"<b>LTV:CAC {ltc:.2f}x</b> — Below {TH_LTV_CAC}x benchmark. "
            f"Improve retention or reduce CAC through lower-cost channels."))
    else:
        all_ins.append(("bad",
            f"<b>LTV:CAC {ltc:.2f}x</b> — Below 1x. "
            f"Acquiring customers at a net loss. Fix urgently."))
    # Gross Margin
    if gm >= TH_GM:
        all_ins.append(("ok",
            f"<b>Gross Margin {gm:.1f}%</b> — Above {TH_GM}% SaaS benchmark. "
            f"Healthy product economics."))
    elif gm >= 50:
        all_ins.append(("warn",
            f"<b>Gross Margin {gm:.1f}%</b> — Below {TH_GM}% target. "
            f"Review COGS: hosting, support, infrastructure costs."))
    else:
        all_ins.append(("bad",
            f"<b>Gross Margin {gm:.1f}%</b> — Critically low. "
            f"Must improve before scaling spend."))
    # Net Margin
    if nm >= 10:
        all_ins.append(("ok",
            f"<b>Net Margin {nm:.1f}%</b> — Business is profitable. "
            f"Operating surplus available for reinvestment."))
    elif nm >= 0:
        all_ins.append(("warn",
            f"<b>Net Margin {nm:.1f}%</b> — Near breakeven. "
            f"Optimise OPEX before the next growth push."))
    else:
        all_ins.append(("bad",
            f"<b>Net Margin {nm:.1f}%</b> — Operating at a loss. "
            f"Urgent OPEX review required."))

    for i, (s, t) in enumerate(all_ins):
        with (ic1 if i % 2 == 0 else ic2):
            ins(t, s)


# ═══════════════════════════════════════════════════════════════
# PAGE 2 — REVENUE
# ═══════════════════════════════════════════════════════════════

elif page == "Revenue":
    st.markdown('<p class="page-title">Revenue Analysis</p>',
                unsafe_allow_html=True)
    st.markdown('<p class="page-sub">MRR movement · Collection mix · Growth trends</p>',
                unsafe_allow_html=True)

    c1,c2,c3,c4,c5 = st.columns(5)
    for col,lbl,val,clr in [
        (c1,"Total Revenue",   fc(_v("total_revenue")),         ""),
        (c2,"Paid Revenue",    fc(_v("total_paid_revenue")),    "c-green"),
        (c3,"Partial Revenue", fc(_v("total_partial_revenue")), "c-amber"),
        (c4,"Pending Revenue", fc(_v("total_pending_revenue")), "c-coral"),
        (c5,"Final Net MRR",   fc(_v("final_net_mrr")),         ""),
    ]:
        with col: st.markdown(kcard(lbl,val,color=clr),
                               unsafe_allow_html=True)
    gap(20)

    col1, col2 = st.columns([2,1])
    with col1:
        new_fy     = df_f["new_mrr"].sum()
        churn_fy   = df_f["churned_mrr"].sum()
        net_fy     = new_fy - churn_fy
        fig = mk_fig(h=300)
        fig.add_trace(go.Waterfall(
            orientation="v",
            measure=["relative","relative","total"],
            x=["New MRR","Churned MRR","Net MRR"],
            y=[new_fy, -churn_fy, net_fy],
            text=[fc(new_fy), fc(churn_fy), fc(net_fy)],
            textposition="outside",
            textfont=dict(size=11, color=C['navy']),
            connector=dict(line=dict(color=C['border'], width=1)),
            increasing=dict(marker=dict(color=C['green'])),
            decreasing=dict(marker=dict(color=C['coral'])),
            totals=dict(marker=dict(color=C['teal'])),
            hovertemplate="<b>%{x}</b><br>Rs. %{y:,.0f}<extra></extra>",
        ))
        fig.update_layout(showlegend=False,
                          yaxis_title="Amount (Rs.)",
                          hovermode="closest")
        chart(fig, "FY MRR Waterfall",
              "New MRR (Green) → Churned MRR (Coral) → Net MRR result (Teal)")

    with col2:
        paid    = _v("total_paid_revenue")
        partial = _v("total_partial_revenue")
        pending = _v("total_pending_revenue")
        total   = max(paid+partial+pending, 1)
        fig = mk_fig(h=300)
        fig.add_trace(go.Pie(
            labels=["Paid","Partial","Pending"],
            values=[paid, partial, pending],
            hole=0.60,
            marker_colors=[C['green'], C['amber'], C['coral']],
            textinfo="label+percent",
            textfont=dict(size=11),
            hovertemplate="<b>%{label}</b><br>Rs. %{value:,.0f}<br>%{percent}<extra></extra>",
            pull=[0.03, 0, 0],
        ))
        fig.add_annotation(
            text=f"<b>{paid/total*100:.0f}%</b><br><span style='font-size:10px'>Collected</span>",
            x=0.5, y=0.5, showarrow=False,
            font=dict(size=14, color=C['navy']))
        fig.update_layout(showlegend=True, hovermode="closest",
                          legend=dict(orientation="h", y=-0.08))
        chart(fig, "Revenue Collection Mix",
              "What % of billed revenue has been collected")

    col1, col2 = st.columns(2)
    with col1:
        fig = mk_fig(h=300)
        months = df_f["month"].astype(str)
        fig.add_bar(x=months, y=df_f["new_mrr"],
                    name="New MRR", marker_color=C['green'], opacity=0.8,
                    hovertemplate="<b>New MRR</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        fig.add_bar(x=months, y=[-x for x in df_f["churned_mrr"]],
                    name="Churned MRR", marker_color=C['coral'], opacity=0.8,
                    hovertemplate="<b>Churned MRR</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        fig.add_scatter(x=months, y=df_f["net_mrr"],
                        name="Net MRR", mode="lines+markers",
                        line=dict(color=C['teal'], width=2.5),
                        marker=dict(size=5),
                        hovertemplate="<b>Net MRR</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        fig.update_layout(barmode="relative",
                          yaxis_title="Amount (Rs.)", xaxis_title="Month")
        chart(fig, "Monthly MRR Movement",
              "Green bars = New MRR · Coral bars = Churned · Teal line = Net MRR")

    with col2:
        fig = mk_fig(h=300)
        months = df_f["month"].astype(str)
        fig.add_scatter(x=months, y=df_f["arr"],
                        name="ARR", mode="lines+markers",
                        line=dict(color=C['navy'], width=2.5),
                        fill="tozeroy", fillcolor="rgba(27,42,74,0.06)",
                        marker=dict(size=5),
                        hovertemplate="<b>ARR</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        for i, (m, mv) in enumerate(zip(months, df_f["mom_growth_pct"])):
            if abs(mv) > 0.5 and i > 0:
                fig.add_annotation(x=m, y=df_f["arr"].iloc[i],
                                   text=f"{mv:+.0f}%", showarrow=False,
                                   yshift=16, font=dict(
                    size=9, color=C['green'] if mv > 0 else C['coral']))
        fig.update_layout(yaxis_title="ARR (Rs.)", xaxis_title="Month")
        chart(fig, "ARR Trend with MoM Growth Annotations",
              "ARR = Net MRR × 12 · Labels show month-over-month growth %")


# ═══════════════════════════════════════════════════════════════
# PAGE 3 — CUSTOMERS
# ═══════════════════════════════════════════════════════════════

elif page == "Customers":
    st.markdown('<p class="page-title">Customer Analytics</p>',
                unsafe_allow_html=True)
    st.markdown('<p class="page-sub">Acquisition · Churn · Retention</p>',
                unsafe_allow_html=True)

    ch = _v("avg_monthly_churn_rate_pct")
    c1,c2,c3,c4 = st.columns(4)
    with c1: st.markdown(kcard("Active Customers",
        f"{int(_v('final_end_customers')):,}", "End of period"), unsafe_allow_html=True)
    with c2: st.markdown(kcard("Total New",
        f"{int(_v('total_new_customers')):,}", "Added during period",
        "c-green"), unsafe_allow_html=True)
    with c3: st.markdown(kcard("Total Churned",
        f"{int(_v('total_churned_customers')):,}", "Lost during period",
        "c-coral"), unsafe_allow_html=True)
    with c4: st.markdown(kcard("Avg Monthly Churn",
        fp(ch), f"Annual {fp(_v('avg_annual_churn_rate_pct'))}",
        "c-green" if ch<=TH_CHURN_OK else "c-amber" if ch<=TH_CHURN_BAD else "c-coral",
        pill(ch, False, TH_CHURN_OK, TH_CHURN_BAD)), unsafe_allow_html=True)

    gap(20)

    col1, col2 = st.columns(2)
    with col1:
        fig = mk_fig(h=320)
        months = df_f["month"].astype(str)
        fig.add_scatter(x=months, y=df_f["end_customers"],
                        name="Active Customer Base",
                        mode="lines", line=dict(width=0),
                        fill="tozeroy",
                        fillcolor="rgba(11,122,138,0.10)",
                        showlegend=False,
                        hoverinfo="skip")
        fig.add_scatter(x=months, y=df_f["end_customers"],
                        name="Total Active",
                        mode="lines+markers",
                        line=dict(color=C['teal'], width=2.5),
                        marker=dict(size=6),
                        yaxis="y2",
                        hovertemplate="<b>Active</b><br>%{x}<br>%{y} customers<extra></extra>")
        fig.add_bar(x=months, y=df_f["new_customers"],
                    name="New", marker_color=C['green'], opacity=0.85,
                    hovertemplate="<b>New</b><br>%{x}<br>%{y} customers<extra></extra>")
        fig.add_bar(x=months, y=[-x for x in df_f["churned_customers"]],
                    name="Churned", marker_color=C['coral'], opacity=0.85,
                    hovertemplate="<b>Churned</b><br>%{x}<br>%{y} customers<extra></extra>")
        fig.update_layout(
            barmode="relative",
            yaxis=dict(title="New / Churned", showgrid=True, gridcolor=C['grid']),
            yaxis2=dict(title="Total Active", overlaying="y", side="right",
                        showgrid=False, tickfont=dict(size=10, color=C['teal'])),
        )
        chart(fig, "Customer Movement",
              "Bars: New (Green, +) and Churned (Coral, −) · Line: Total active (right axis)")

    with col2:
        fig = mk_fig(h=320)
        months = df_f["month"].astype(str)
        fig.add_hrect(y0=0, y1=TH_CHURN_OK,
                      fillcolor=C['green_l'], opacity=0.5, line_width=0,
                      annotation_text=f"Healthy zone (< {TH_CHURN_OK}%)",
                      annotation_font_size=9,
                      annotation_font_color=C['green'],
                      annotation_position="top left")
        fig.add_hrect(y0=TH_CHURN_OK, y1=TH_CHURN_BAD,
                      fillcolor=C['amber_l'], opacity=0.5, line_width=0,
                      annotation_text=f"Watch zone ({TH_CHURN_OK}–{TH_CHURN_BAD}%)",
                      annotation_font_size=9,
                      annotation_font_color=C['amber'],
                      annotation_position="top left")
        dot_colors = [
            C['green'] if x<=TH_CHURN_OK else C['amber'] if x<=TH_CHURN_BAD else C['coral']
            for x in df_f["churn_rate_pct"]]
        fig.add_scatter(x=months, y=df_f["churn_rate_pct"],
                        mode="lines+markers", name="Monthly Churn Rate",
                        line=dict(color=C['coral'], width=2.5),
                        marker=dict(size=8, color=dot_colors,
                                    line=dict(color=C['white'], width=2)),
                        hovertemplate="<b>Churn Rate</b><br>%{x}<br>%{y:.2f}%<extra></extra>")
        fig.update_layout(yaxis_title="Churn Rate (%)", xaxis_title="Month")
        chart(fig, "Monthly Churn Rate vs Benchmarks",
              "Green zone = healthy · Amber zone = watch · Dots colored by zone")

    col1, col2 = st.columns(2)
    with col1:
        cum_new = df_f["new_customers"].cumsum()
        cum_ch  = df_f["churned_customers"].cumsum()
        fig = mk_fig(h=280)
        months = df_f["month"].astype(str)
        fig.add_scatter(x=months, y=cum_new,
                        name="Cumulative New",
                        mode="lines+markers", line=dict(color=C['green'], width=2),
                        fill="tozeroy", fillcolor="rgba(27,127,79,0.07)",
                        marker=dict(size=5),
                        hovertemplate="<b>Cumulative New</b><br>%{x}<br>%{y} total<extra></extra>")
        fig.add_scatter(x=months, y=cum_ch,
                        name="Cumulative Churned",
                        mode="lines+markers", line=dict(color=C['coral'], width=2),
                        fill="tozeroy", fillcolor="rgba(220,38,38,0.07)",
                        marker=dict(size=5),
                        hovertemplate="<b>Cumulative Churned</b><br>%{x}<br>%{y} total<extra></extra>")
        fig.update_layout(yaxis_title="Cumulative Customers",
                          xaxis_title="Month")
        chart(fig, "Cumulative Acquisition vs Churn",
              "How many customers acquired vs lost in total over time")

    with col2:
        df_f["ret"] = 100 - df_f["churn_rate_pct"]
        fig = mk_fig(h=280)
        months = df_f["month"].astype(str)
        fig.add_scatter(x=months, y=df_f["ret"],
                        name="Monthly Retention Rate",
                        mode="lines+markers",
                        line=dict(color=C['violet'], width=2.5),
                        fill="tozeroy", fillcolor="rgba(109,40,217,0.06)",
                        marker=dict(size=6),
                        hovertemplate="<b>Retention Rate</b><br>%{x}<br>%{y:.1f}%<extra></extra>")
        fig.add_hline(y=98, line_dash="dot", line_color=C['green'],
                      line_width=1.5,
                      annotation_text="98% target",
                      annotation_font_size=9,
                      annotation_font_color=C['green'])
        fig.update_layout(yaxis_title="Retention Rate (%)",
                          xaxis_title="Month",
                          yaxis_range=[max(0, df_f["ret"].min()-5), 102])
        chart(fig, "Monthly Retention Rate",
              "Retention = 100% − Churn Rate · Target: 98%+")


# ═══════════════════════════════════════════════════════════════
# PAGE 4 — UNIT ECONOMICS
# ═══════════════════════════════════════════════════════════════

elif page == "Unit Economics":
    st.markdown('<p class="page-title">Unit Economics</p>',
                unsafe_allow_html=True)
    st.markdown('<p class="page-sub">Customer value vs acquisition cost · Margin health</p>',
                unsafe_allow_html=True)

    ltv  = _v("avg_ltv");  cac  = _v("avg_cac")
    ltc  = _v("avg_ltv_cac_ratio"); pb = _v("avg_cac_payback_months")
    c1,c2,c3,c4 = st.columns(4)
    with c1: st.markdown(kcard("Avg Customer LTV",   fc(ltv),
        "Lifetime value per customer", "c-violet"), unsafe_allow_html=True)
    with c2: st.markdown(kcard("Avg CAC",            fc(cac),
        "Cost to acquire one customer","c-violet"), unsafe_allow_html=True)
    with c3: st.markdown(kcard("LTV : CAC Ratio",    fx(ltc),
        f"Benchmark > {TH_LTV_CAC}x", "c-violet",
        pill(ltc, True, TH_LTV_CAC, 1)), unsafe_allow_html=True)
    with c4: st.markdown(kcard("CAC Payback",        f"{pb:.1f} months",
        f"Months to recover CAC",
        "c-green" if 0<pb<=TH_PAYBACK else "c-amber",
        pill(pb, False, TH_PAYBACK, TH_PAYBACK*2) if pb>0 else ""),
        unsafe_allow_html=True)

    gap(20)

    col1, col2 = st.columns(2)
    with col1:
        fig = mk_fig(h=300)
        months = df_f["month"].astype(str)
        fig.add_bar(x=months, y=df_f["ltv"],
                    name="LTV (Customer Lifetime Value)",
                    marker_color=C['violet'], opacity=0.85,
                    hovertemplate="<b>LTV</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        fig.add_bar(x=months, y=df_f["cac"],
                    name="CAC (Acquisition Cost)",
                    marker_color=C['amber'], opacity=0.85,
                    hovertemplate="<b>CAC</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        fig.update_layout(barmode="group",
                          yaxis_title="Amount (Rs.)", xaxis_title="Month")
        chart(fig, "LTV vs CAC — Monthly",
              "Violet = LTV (what customer is worth) · Amber = CAC (what acquisition costs)")

    with col2:
        max_y = max(df_f["ltv_cac_ratio"].max()*1.15, TH_LTV_CAC+2)
        fig = mk_fig(h=300)
        months = df_f["month"].astype(str)
        fig.add_hrect(y0=TH_LTV_CAC, y1=max_y,
                      fillcolor=C['green_l'], opacity=0.45, line_width=0,
                      annotation_text=f"Healthy (> {TH_LTV_CAC}x)",
                      annotation_font_size=9,
                      annotation_font_color=C['green'],
                      annotation_position="top left")
        fig.add_hrect(y0=1, y1=TH_LTV_CAC,
                      fillcolor=C['amber_l'], opacity=0.45, line_width=0,
                      annotation_text=f"Watch (1x – {TH_LTV_CAC}x)",
                      annotation_font_size=9,
                      annotation_font_color=C['amber'],
                      annotation_position="top left")
        dot_c = [C['green'] if x>=TH_LTV_CAC else C['amber'] if x>=1 else C['coral']
                 for x in df_f["ltv_cac_ratio"]]
        fig.add_scatter(x=months, y=df_f["ltv_cac_ratio"],
                        name="LTV:CAC Ratio", mode="lines+markers",
                        line=dict(color=C['violet'], width=2.5),
                        marker=dict(size=8, color=dot_c,
                                    line=dict(color=C['white'], width=2)),
                        hovertemplate="<b>LTV:CAC</b><br>%{x}<br>%{y:.2f}x<extra></extra>")
        fig.update_layout(yaxis_title="LTV:CAC Ratio (x)",
                          xaxis_title="Month",
                          yaxis_range=[0, max_y])
        chart(fig, "LTV : CAC Ratio vs Benchmark Zones",
              f"Green zone = healthy (>{TH_LTV_CAC}x) · Amber = watch (1–{TH_LTV_CAC}x)")

    col1, col2 = st.columns(2)
    with col1:
        fig = mk_fig(h=280)
        months = df_f["month"].astype(str)
        gm_c = [C['green'] if x>=TH_GM else C['amber'] if x>=50 else C['coral']
                for x in df_f["gross_margin_pct"]]
        fig.add_bar(x=months, y=df_f["gross_margin_pct"],
                    name="Gross Margin %",
                    marker_color=gm_c,
                    hovertemplate="<b>Gross Margin</b><br>%{x}<br>%{y:.1f}%<extra></extra>")
        fig.add_hline(y=TH_GM, line_dash="dot", line_color=C['green'],
                      line_width=1.5,
                      annotation_text=f"Target {TH_GM}%",
                      annotation_font_size=9, annotation_font_color=C['green'])
        fig.update_layout(yaxis_title="Gross Margin (%)",
                          xaxis_title="Month")
        chart(fig, "Gross Margin % Monthly",
              f"Green = above {TH_GM}% target · Amber = 50–{TH_GM}% · Coral = below 50%")

    with col2:
        fig = mk_fig(h=280)
        months = df_f["month"].astype(str)
        pb_c = [C['green'] if 0<x<=TH_PAYBACK else C['amber'] if x<=TH_PAYBACK*1.5
                else C['coral'] for x in df_f["cac_payback_months"]]
        fig.add_bar(x=months, y=df_f["cac_payback_months"],
                    name="CAC Payback (months)",
                    marker_color=pb_c,
                    hovertemplate="<b>CAC Payback</b><br>%{x}<br>%{y:.1f} months<extra></extra>")
        fig.add_hline(y=TH_PAYBACK, line_dash="dot", line_color=C['amber'],
                      line_width=1.5,
                      annotation_text=f"{TH_PAYBACK}mo benchmark",
                      annotation_font_size=9, annotation_font_color=C['amber'])
        fig.update_layout(yaxis_title="Months to Recover CAC",
                          xaxis_title="Month")
        chart(fig, "CAC Payback Period",
              f"How many months to recover acquisition cost · Target < {TH_PAYBACK} months")


# ═══════════════════════════════════════════════════════════════
# PAGE 5 — CASH FLOW
# ═══════════════════════════════════════════════════════════════

elif page == "Cash Flow":
    st.markdown('<p class="page-title">Cash Flow</p>',
                unsafe_allow_html=True)
    st.markdown('<p class="page-sub">'
                'Cash balance · Monthly burn · Runway · Cost structure</p>',
                unsafe_allow_html=True)

    last     = df_f.iloc[-1] if not df_f.empty else {}
    cash_bal = _r(last, "cash_balance")
    burn     = _r(last, "burn_rate")
    runway   = _r(last, "runway_months")
    cogs_tot = _v("total_cogs")
    opex_tot = _v("total_opex")

    c1,c2,c3,c4 = st.columns(4)
    with c1: st.markdown(kcard("Cash Balance",
        fc(cash_bal), f"As of {str(last.get('month',''))}"),
        unsafe_allow_html=True)
    with c2: st.markdown(kcard("Latest Monthly Burn",
        fc(burn), "Cash spent last month",
        "c-coral" if burn > 0 else "c-green"),
        unsafe_allow_html=True)
    with c3: st.markdown(kcard("Cash Runway",
        f"{runway:.1f} months",
        f"At current burn of {fc(burn)}/mo",
        "c-green" if runway>=TH_RW_SAFE else "c-amber" if runway>=TH_RW_CRIT else "c-coral",
        pill(runway, True, TH_RW_SAFE, TH_RW_CRIT)),
        unsafe_allow_html=True)
    with c4: st.markdown(kcard("Total COGS + OPEX",
        fc(cogs_tot+opex_tot),
        f"COGS {fc(cogs_tot)} · OPEX {fc(opex_tot)}",
        "c-amber"), unsafe_allow_html=True)

    gap(20)

    # Cash balance trend + Runway gauge
    col1, col2 = st.columns([3, 2])
    with col1:
        fig = mk_fig(h=320)
        months = df_f["month"].astype(str)
        fig.add_scatter(x=months, y=df_f["cash_balance"],
                        name="Closing Cash Balance",
                        mode="lines+markers",
                        line=dict(color=C['teal'], width=2.5),
                        fill="tozeroy",
                        fillcolor="rgba(11,122,138,0.08)",
                        marker=dict(size=6, color=C['teal']),
                        hovertemplate="<b>Cash Balance</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        fig.add_bar(x=months, y=df_f["burn_rate"],
                    name="Monthly Burn Rate",
                    marker_color=C['coral'], opacity=0.55,
                    hovertemplate="<b>Monthly Burn</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
        fig.add_hline(y=0, line_dash="dash",
                      line_color=C['coral'], line_width=1.5,
                      annotation_text="Zero cash line",
                      annotation_font_size=9,
                      annotation_font_color=C['coral'])
        fig.update_layout(
            barmode="overlay",
            yaxis=dict(title="Cash Balance (Rs.)",
                       showgrid=True, gridcolor=C['grid']),
            yaxis2=dict(title="Burn Rate (Rs.)", overlaying="y",
                        side="right", showgrid=False),
            xaxis_title="Month",
        )
        chart(fig, "Cash Balance & Monthly Burn Rate",
              "Teal area = closing cash balance (left axis) · "
              "Coral bars = monthly burn rate · Dashed red = zero cash")

    with col2:
        max_rw = max(runway * 1.5, TH_RW_SAFE * 1.5, 24)
        fig = go.Figure(go.Indicator(
            mode="gauge+number+delta",
            value=runway,
            delta={"reference": TH_RW_SAFE,
                   "suffix": " mo vs target",
                   "relative": False,
                   "increasing": {"color": C['green']},
                   "decreasing": {"color": C['coral']}},
            number={"suffix": " mo",
                    "font": {"size": 32, "color": C['navy'],
                             "family": "Inter, sans-serif"}},
            gauge={
                "axis": {"range": [0, max_rw],
                         "tickcolor": C['slate'],
                         "tickwidth": 1,
                         "tickfont": {"size": 10}},
                "bar":  {"color": (C['green'] if runway>=TH_RW_SAFE
                                   else C['amber'] if runway>=TH_RW_CRIT
                                   else C['coral']),
                         "thickness": 0.28},
                "bgcolor": C['white'],
                "borderwidth": 0,
                "steps": [
                    {"range": [0, TH_RW_CRIT],
                     "color": C['coral_l'], "name": f"Critical (<{TH_RW_CRIT}mo)"},
                    {"range": [TH_RW_CRIT, TH_RW_SAFE],
                     "color": C['amber_l'], "name": f"Watch ({TH_RW_CRIT}–{TH_RW_SAFE}mo)"},
                    {"range": [TH_RW_SAFE, max_rw],
                     "color": C['green_l'], "name": f"Safe (>{TH_RW_SAFE}mo)"},
                ],
                "threshold": {
                    "line": {"color": C['navy'], "width": 2.5},
                    "thickness": 0.8,
                    "value": TH_RW_SAFE,
                },
            },
            title={"text": "<b>Current Cash Runway</b><br>"
                           "<span style='font-size:11px;color:#64748B'>"
                           f"Target: {TH_RW_SAFE} months</span>",
                   "font": {"size": 13, "color": C['navy'],
                            "family": "Inter, sans-serif"}},
        ))
        fig.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            margin=dict(l=20, r=20, t=80, b=20),
            height=320,
            font=dict(family="Inter, sans-serif"),
        )
        st.markdown('<div class="chart-box">', unsafe_allow_html=True)
        st.markdown('<div class="chart-title">Cash Runway Gauge</div>'
                    '<div class="chart-sub">'
                    f'Coral = critical (&lt;{TH_RW_CRIT}mo) · '
                    f'Amber = watch ({TH_RW_CRIT}–{TH_RW_SAFE}mo) · '
                    f'Green = safe (&gt;{TH_RW_SAFE}mo) · '
                    f'Line = {TH_RW_SAFE}mo target'
                    '</div>', unsafe_allow_html=True)
        st.plotly_chart(fig, use_container_width=True,
                        config={"displayModeBar": False})
        st.markdown('</div>', unsafe_allow_html=True)

    # Cost structure
    fig = mk_fig(h=300)
    months = df_f["month"].astype(str)
    fig.add_bar(x=months, y=df_f["total_cogs"],
                name="COGS (Cost of Goods Sold)",
                marker_color=C['coral'], opacity=0.80,
                hovertemplate="<b>COGS</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
    fig.add_bar(x=months, y=df_f["total_opex"],
                name="OPEX (Operating Expenses)",
                marker_color=C['amber'], opacity=0.80,
                hovertemplate="<b>OPEX</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
    op_colors = [C['green'] if x >= 0 else C['coral']
                 for x in df_f["operating_profit"]]
    fig.add_scatter(x=months, y=df_f["operating_profit"],
                    name="Operating Profit / Loss",
                    mode="lines+markers",
                    line=dict(color=C['green'], width=2.5),
                    marker=dict(size=7, color=op_colors,
                                line=dict(color=C['white'], width=1.5)),
                    hovertemplate="<b>Operating Profit</b><br>%{x}<br>Rs. %{y:,.0f}<extra></extra>")
    fig.add_hline(y=0, line_color=C['border'], line_width=1)
    fig.update_layout(barmode="stack",
                      yaxis_title="Amount (Rs.)", xaxis_title="Month")
    chart(fig, "Monthly Cost Structure — COGS · OPEX · Operating Profit",
          "Stacked bars = total costs (Coral=COGS, Amber=OPEX) · "
          "Line = operating profit (Green=positive, Coral=negative)")

    # Runway insight
    gap(4)
    if runway < TH_RW_CRIT:
        ins(f"<b>Critical runway — {runway:.1f} months.</b> "
            f"At current burn of {fc(burn)}/month, cash runs out soon. "
            f"Raise capital or cut burn immediately.", "bad")
    elif runway < TH_RW_SAFE:
        ins(f"<b>Runway at {runway:.1f} months</b> — below the {TH_RW_SAFE}-month "
            f"safe threshold. Start fundraising conversations now.", "warn")
    else:
        ins(f"<b>Runway {runway:.1f} months</b> — above the {TH_RW_SAFE}-month "
            f"target. Sufficient time to execute towards next milestone.", "ok")


# ═══════════════════════════════════════════════════════════════
# PAGE 6 — SCENARIO LAB
# ═══════════════════════════════════════════════════════════════

elif page == "Scenario Lab":
    st.markdown('<p class="page-title">Scenario Lab</p>',
                unsafe_allow_html=True)
    st.markdown('<p class="page-sub">'
                'Adjust business levers and see projected financial impact in real-time</p>',
                unsafe_allow_html=True)

    # Base values
    base_mrr   = _v("final_net_mrr")
    base_burn  = df_f["burn_rate"].replace(0, np.nan).mean() if "burn_rate" in df_f else 0
    if np.isnan(base_burn) or base_burn == 0:
        base_burn = (_v("total_cogs") + _v("total_opex")) / max(len(df_f), 1)
    base_cash  = _r(df_f.iloc[-1] if not df_f.empty else {}, "cash_balance")
    base_churn = _v("avg_monthly_churn_rate_pct")
    base_cac   = _v("avg_cac")
    base_cust  = _v("final_end_customers")

    col_l, col_r = st.columns([1, 2])

    with col_l:
        sec("Adjust Business Variables")
        gap(4)

        st.markdown('<div class="param-box">'
                    '<div class="param-label">MRR Growth Rate (% per month)</div>'
                    '<div class="param-desc">How fast Net MRR grows each month. '
                    '0 = flat, +10 = growing 10%/mo</div>',
                    unsafe_allow_html=True)
        mrr_g = st.slider("mrr_growth", -20, 50, 0, 1,
                           label_visibility="collapsed")
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<div class="param-box">'
                    '<div class="param-label">Churn Rate Change (percentage points)</div>'
                    '<div class="param-desc">Change in monthly churn. '
                    'Negative = retention improvement</div>',
                    unsafe_allow_html=True)
        churn_d = st.slider("churn_delta", -5.0, 10.0, 0.0, 0.25,
                             label_visibility="collapsed")
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<div class="param-box">'
                    '<div class="param-label">Burn Rate Change (%)</div>'
                    '<div class="param-desc">Reduce or increase monthly expenses. '
                    'Negative = cost cuts</div>',
                    unsafe_allow_html=True)
        burn_c = st.slider("burn_change", -50, 100, 0, 5,
                            label_visibility="collapsed")
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<div class="param-box">'
                    '<div class="param-label">New Hires</div>'
                    '<div class="param-desc">Each hire adds ~Rs. 80,000/month '
                    'to burn rate</div>',
                    unsafe_allow_html=True)
        hires = st.slider("new_hires", 0, 20, 0, 1,
                           label_visibility="collapsed")
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<div class="param-box">'
                    '<div class="param-label">CAC Change (%)</div>'
                    '<div class="param-desc">Improve or worsen customer '
                    'acquisition cost</div>',
                    unsafe_allow_html=True)
        cac_c = st.slider("cac_change", -50, 100, 0, 5,
                           label_visibility="collapsed")
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<div class="param-box">'
                    '<div class="param-label">Projection Period (months)</div>'
                    '<div class="param-desc">How far ahead to model the scenario</div>',
                    unsafe_allow_html=True)
        proj_n = st.slider("proj_months", 3, 36, 12, 3,
                            label_visibility="collapsed")
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown(f"""
        <div style="background:{C['slate_l']};border-radius:8px;
                    padding:12px 14px;margin-top:6px;font-size:.72rem;
                    color:{C['slate']};line-height:2;">
          <b style="color:{C['navy']};">Base values (actuals)</b><br>
          Net MRR: {fc(base_mrr)}<br>
          Monthly Burn: {fc(base_burn)}<br>
          Cash Balance: {fc(base_cash)}<br>
          Monthly Churn: {base_churn:.1f}%<br>
          Avg CAC: {fc(base_cac)}
        </div>""", unsafe_allow_html=True)

    with col_r:
        # Scenario calculations
        new_churn = max(0.0, base_churn + churn_d)
        new_burn  = base_burn * (1 + burn_c/100) + (hires * 80_000)
        new_cac   = base_cac * (1 + cac_c/100)
        mrr_per_c = (base_mrr / base_cust) if base_cust > 0 else 0
        new_ltv   = (mrr_per_c / (new_churn/100)) if new_churn > 0 else 0
        new_ratio = new_ltv / new_cac if new_cac > 0 else 0

        proj_months  = list(range(1, proj_n + 1))
        proj_mrr_l   = []
        proj_cash_l  = []
        base_mrr_l   = []
        base_cash_l  = []
        mrr   = base_mrr
        cash  = base_cash

        for m in proj_months:
            mrr   = mrr * (1 + mrr_g/100)
            cash  = cash + mrr - new_burn
            proj_mrr_l.append(mrr)
            proj_cash_l.append(cash)
            base_mrr_l.append(base_mrr)
            base_cash_l.append(base_cash + (base_mrr - base_burn)*m)

        # Runway calc
        cash_zero = next((i for i, c in enumerate(proj_cash_l) if c <= 0), None)
        if cash_zero is not None:
            sc_runway = cash_zero + 1
        else:
            sc_runway = proj_n + (proj_cash_l[-1]/new_burn if new_burn > 0 else 999)

        base_rw = base_cash / base_burn if base_burn > 0 else 0

        # Impact cards
        sec("Projected Impact")
        gap(4)
        c1, c2, c3 = st.columns(3)
        with c1: st.markdown(kcard(
            "Projected MRR",
            fc(proj_mrr_l[-1] if proj_mrr_l else base_mrr),
            f"Delta vs base: {fc(proj_mrr_l[-1]-base_mrr if proj_mrr_l else 0)}",
            "c-teal"), unsafe_allow_html=True)
        with c2: st.markdown(kcard(
            "New Monthly Burn",
            fc(new_burn),
            f"Delta vs base: {fc(new_burn - base_burn)}",
            "c-coral" if new_burn > base_burn else "c-green"),
            unsafe_allow_html=True)
        with c3: st.markdown(kcard(
            "Projected Runway",
            f"{sc_runway:.1f} months",
            f"Base scenario: {base_rw:.1f} months",
            "c-green" if sc_runway>=TH_RW_SAFE else
            "c-amber" if sc_runway>=TH_RW_CRIT else "c-coral",
            pill(sc_runway, True, TH_RW_SAFE, TH_RW_CRIT)),
            unsafe_allow_html=True)

        gap(8)
        c1, c2, c3 = st.columns(3)
        with c1: st.markdown(kcard(
            "New Monthly Churn",
            fp(new_churn),
            f"Base: {fp(base_churn)}  Change: {churn_d:+.2f}pp",
            "c-green" if new_churn<=TH_CHURN_OK else
            "c-amber" if new_churn<=TH_CHURN_BAD else "c-coral",
            pill(new_churn, False, TH_CHURN_OK, TH_CHURN_BAD)),
            unsafe_allow_html=True)
        with c2: st.markdown(kcard(
            "New LTV : CAC",
            fx(new_ratio),
            f"Base: {fx(_v('avg_ltv_cac_ratio'))}",
            "c-violet",
            pill(new_ratio, True, TH_LTV_CAC, 1)),
            unsafe_allow_html=True)
        with c3: st.markdown(kcard(
            "New Avg CAC",
            fc(new_cac),
            f"Base: {fc(base_cac)}  Change: {cac_c:+}%",
            "c-green" if new_cac < base_cac else "c-amber"),
            unsafe_allow_html=True)

        gap(14)

        # Projection chart
        fig = mk_fig(h=380, rows=2, cols=1, shared_x=True,
                     subplot_titles=["Cash Balance Projection (Rs.)",
                                     "Net MRR Projection (Rs.)"])

        cash_end_col = C['green'] if (proj_cash_l and proj_cash_l[-1]>0) else C['coral']
        fill_col     = ("rgba(27,127,79,0.09)" if cash_end_col == C['green']
                        else "rgba(220,38,38,0.09)")

        fig.add_scatter(x=proj_months, y=proj_cash_l,
                        name="Scenario Cash",
                        mode="lines+markers",
                        line=dict(color=cash_end_col, width=2.5),
                        fill="tozeroy", fillcolor=fill_col,
                        marker=dict(size=5, color=[
                            C['green'] if c > 0 else C['coral']
                            for c in proj_cash_l]),
                        hovertemplate="<b>Scenario Cash</b><br>"
                                      "Month %{x}<br>Rs. %{y:,.0f}<extra></extra>",
                        row=1, col=1)
        fig.add_scatter(x=proj_months, y=base_cash_l,
                        name="Base (no change)",
                        mode="lines",
                        line=dict(color=C['slate'], width=1.5, dash="dot"),
                        hovertemplate="<b>Base Cash</b><br>"
                                      "Month %{x}<br>Rs. %{y:,.0f}<extra></extra>",
                        row=1, col=1)
        fig.add_hline(y=0, line_dash="dash",
                      line_color=C['coral'], line_width=1.5,
                      annotation_text="Zero cash",
                      annotation_font_size=9,
                      annotation_font_color=C['coral'],
                      row=1, col=1)

        fig.add_scatter(x=proj_months, y=proj_mrr_l,
                        name="Scenario MRR",
                        mode="lines+markers",
                        line=dict(color=C['teal'], width=2.5),
                        fill="tozeroy", fillcolor="rgba(11,122,138,0.08)",
                        marker=dict(size=5),
                        hovertemplate="<b>Scenario MRR</b><br>"
                                      "Month %{x}<br>Rs. %{y:,.0f}<extra></extra>",
                        row=2, col=1)
        fig.add_scatter(x=proj_months, y=base_mrr_l,
                        name="Base MRR (flat)",
                        mode="lines",
                        line=dict(color=C['slate'], width=1.5, dash="dot"),
                        hovertemplate="<b>Base MRR</b><br>"
                                      "Month %{x}<br>Rs. %{y:,.0f}<extra></extra>",
                        row=2, col=1)

        fig.update_xaxes(title_text="Month (from today)",
                         showgrid=False, linecolor=C['border'])
        fig.update_yaxes(showgrid=True, gridcolor=C['grid'])
        fig.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            margin=dict(l=8, r=8, t=40, b=8),
            font=dict(family="Inter, sans-serif", size=11, color=C['slate']),
            legend=dict(orientation="h", yanchor="bottom", y=1.03,
                        xanchor="left", x=0, bgcolor="rgba(0,0,0,0)",
                        font=dict(size=10)),
            hoverlabel=dict(
                bgcolor="#1E293B",
                bordercolor="#334155",
                font_size=11,
                font_color="#F8FAFC",
            ),
            hovermode="x unified",
        )
        chart(fig,
              f"12-Month Forward Projection  (MRR growth: {mrr_g:+}% · "
              f"Burn change: {burn_c:+}% · {hires} new hires)",
              "Solid lines = this scenario · Dotted lines = base (no changes) · "
              "Teal = MRR · Cash line turns coral when negative")

        gap(4)
        # Recommendations
        if sc_runway < TH_RW_CRIT:
            ins(f"<b>Critical:</b> Runway drops to {sc_runway:.1f} months under this scenario. "
                f"Cash runs out before the {TH_RW_CRIT}-month safe threshold. "
                f"Raise capital or cut burn by {abs(burn_c):.0f}%+ immediately.", "bad")
        elif sc_runway < TH_RW_SAFE:
            ins(f"<b>Watch:</b> Runway at {sc_runway:.1f} months — below the "
                f"{TH_RW_SAFE}-month target. Start investor conversations now.", "warn")
        else:
            ins(f"<b>Healthy:</b> Runway extends to {sc_runway:.1f} months under this scenario. "
                f"Sufficient time to execute towards next milestone.", "ok")

        if new_ratio < 1 and new_cac > 0:
            ins(f"<b>Unit economics alert:</b> LTV:CAC drops to {new_ratio:.2f}x — "
                f"below 1x means acquiring customers at a net loss. "
                f"Reduce CAC or improve churn first.", "bad")
        elif 0 < new_ratio < TH_LTV_CAC:
            ins(f"<b>LTV:CAC {new_ratio:.2f}x</b> is below the {TH_LTV_CAC}x healthy "
                f"threshold in this scenario. Monitor closely.", "warn")

        if new_churn > base_churn + 1:
            ins(f"<b>Churn increases to {new_churn:.1f}%</b> in this scenario — "
                f"{churn_d:+.1f}pp above base. "
                f"Customer retention should be a top priority before scaling.", "warn")