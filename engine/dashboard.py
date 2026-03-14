"""
dashboard.py
Interactive Streamlit Dashboard with Scenario Modeling
"""

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import json
import sys
import os

sys.path.insert(0, os.path.abspath(
    os.path.join(os.path.dirname(__file__), '..')
))
from engine.kpi import run_all as kpi_run

# ── Config ────────────────────────────────────────────────────
with open("config.json", "r") as f:
    config = json.load(f)

# ── Page setup ────────────────────────────────────────────────
st.set_page_config(
    page_title=f"{config['company_name']} — Dashboard",
    page_icon="📊",
    layout="wide"
)

# ── Custom CSS ────────────────────────────────────────────────
st.markdown("""
<style>
  .main { background-color: #FFFFFF; }
[data-testid="stSidebar"] { 
    background-color: #1B2A4A; 
}
[data-testid="stSidebar"] * { 
    color: #FFFFFF !important; 
}
.stMetric {
    background: #F5F7FA;
    border-radius: 10px;
    padding: 12px;
    border-left: 4px solid #2E5090;
}
</style>
""", unsafe_allow_html=True)


# ── Load Data ─────────────────────────────────────────────────
@st.cache_data
def load_data():
    summary, df_customers = kpi_run()
    df_revenue       = pd.read_csv("output/clean_revenue.csv")
    df_expenses      = pd.read_csv("output/clean_expenses.csv")
    df_cashflow      = pd.read_csv("output/clean_cash_flow.csv")
    df_balance_sheet = pd.read_csv("output/clean_balance_sheet.csv")
    return summary, df_customers, df_revenue, \
           df_expenses, df_cashflow, df_balance_sheet

summary, df_customers, df_revenue, \
df_expenses, df_cashflow, df_balance_sheet = load_data()


# ══════════════════════════════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════════════════════════════

st.sidebar.image("https://via.placeholder.com/200x60/1B2A4A/FFFFFF"
                 "?text=SaaS+System", width=200)
st.sidebar.title("Navigation")

page = st.sidebar.radio("Go to", [
    "📊 Dashboard",
    "📈 Revenue Analysis",
    "👥 Customer Analysis",
    "💰 Cash Flow",
    "🎯 Scenario Modeling",
])

st.sidebar.markdown("---")
st.sidebar.markdown(f"**Company:** {config['company_name']}")
st.sidebar.markdown(f"**Date:** {config['analysis_date']}")


# ══════════════════════════════════════════════════════════════
# PAGE 1 — DASHBOARD
# ══════════════════════════════════════════════════════════════

if page == "📊 Dashboard":

    st.title(f"📊 {config['company_name']} — Financial Dashboard")
    st.markdown(f"*Analysis Date: {config['analysis_date']}*")
    st.markdown("---")

    # ── KPI Row 1 ─────────────────────────────────────────────
    c1,c2,c3,c4,c5,c6 = st.columns(6)

    c1.metric("Total MRR",
              f"${summary['total_mrr']:,.0f}")
    c2.metric("Total ARR",
              f"${summary['total_arr']:,.0f}")
    c3.metric("Active Customers",
              f"{summary['active_customers']}")
    c4.metric("Churn Rate",
              f"{summary['churn_rate']:.1f}%",
              delta=f"Benchmark <{config['thresholds']['churn_rate_healthy']}%",
              delta_color="inverse")
    c5.metric("LTV : CAC",
              f"{summary['ltv_cac_ratio']:.1f}x",
              delta="Benchmark >3x")
    c6.metric("Runway",
              f"{summary['runway_months']:.1f} mo",
              delta=summary['runway_status'],
              delta_color="inverse" 
              if summary['runway_status'] != "Safe" 
              else "normal")

    st.markdown("---")

    # ── Row 2 — Charts ────────────────────────────────────────
    col1, col2 = st.columns(2)

    with col1:
        st.subheader("MRR by Plan")
        mrr_df = pd.DataFrame(
            list(summary['mrr_by_plan'].items()),
            columns=["Plan","MRR"]
        )
        fig = px.pie(mrr_df, values="MRR", names="Plan",
                     color_discrete_sequence=px.colors.sequential.Blues_r)
        fig.update_layout(height=300)
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        st.subheader("Customer Status Mix")
        status_df = pd.DataFrame(
            list(summary['status_counts'].items()),
            columns=["Status","Count"]
        )
        colors_map = {
            "Active":"#1A7A4A",
            "Churned":"#C0392B",
            "Trial":"#E67E22"
        }
        fig = px.bar(status_df, x="Status", y="Count",
                     color="Status",
                     color_discrete_map=colors_map)
        fig.update_layout(height=300, showlegend=False)
        st.plotly_chart(fig, use_container_width=True)

    # ── Row 3 — Health Metrics ────────────────────────────────
    st.markdown("---")
    st.subheader("Health Metrics")

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Avg LTV",    f"${summary['avg_ltv']:,.0f}")
    col2.metric("Avg CAC",    f"${summary['avg_cac']:,.0f}")
    col3.metric("CAC Payback",f"{summary['cac_payback_months']:.1f} mo")
    col4.metric("Rule of 40", f"{summary['rule_of_40']:.1f}")

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("NPS Score",      str(summary['nps_score']))
    col2.metric("Gross Margin",   f"{summary['gross_margin_pct']:.0f}%")
    col3.metric("Monthly Burn",   f"${summary['avg_monthly_burn']:,.0f}")
    col4.metric("Working Capital",f"${summary['working_capital']:,.0f}")


# ══════════════════════════════════════════════════════════════
# PAGE 2 — REVENUE ANALYSIS
# ══════════════════════════════════════════════════════════════

elif page == "📈 Revenue Analysis":
    st.title("📈 Revenue Analysis")
    st.markdown("---")

    df_rev = df_revenue.copy()
    df_rev["month"] = pd.to_datetime(df_rev["month"],
                                      errors="coerce")
    for col in ["new_mrr","churned_mrr",
                "net_mrr","total_revenue"]:
        if col in df_rev.columns:
            df_rev[col] = pd.to_numeric(df_rev[col],
                                         errors="coerce")
    df_rev = df_rev.sort_values("month")

    # ── Revenue Trend ─────────────────────────────────────────
    st.subheader("Monthly Revenue Trend")
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=df_rev["month"], y=df_rev["total_revenue"],
        mode="lines+markers", name="Total Revenue",
        line=dict(color="#2E5090", width=2),
        fill="tozeroy",
        fillcolor="rgba(46,80,144,0.1)"
    ))
    fig.add_trace(go.Scatter(
        x=df_rev["month"], y=df_rev["net_mrr"],
        mode="lines+markers", name="Net MRR",
        line=dict(color="#1A7A4A", width=2)
    ))
    fig.update_layout(height=400,
                      xaxis_title="Month",
                      yaxis_title="Amount ($)")
    st.plotly_chart(fig, use_container_width=True)

    # ── MRR Waterfall ─────────────────────────────────────────
    st.subheader("MRR Movement")
    col1, col2 = st.columns(2)

    with col1:
        fig = go.Figure(go.Waterfall(
            name="MRR Movement",
            orientation="v",
            measure=["relative","relative","total"],
            x=["New MRR","Churned MRR","Net MRR"],
            y=[
                summary["total_new_mrr"],
                -summary["total_churned_mrr"],
                summary["net_mrr_movement"]
            ],
            connector={"line":{"color":"#888"}},
            increasing={"marker":{"color":"#1A7A4A"}},
            decreasing={"marker":{"color":"#C0392B"}},
            totals={"marker":{"color":"#2E5090"}}
        ))
        fig.update_layout(height=350)
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        st.subheader("Key Revenue Metrics")
        st.metric("Total Revenue",
                  f"${summary['total_revenue']:,.0f}")
        st.metric("Avg MoM Growth",
                  f"{summary['avg_mom_growth']:.1f}%")
        st.metric("Net MRR Movement",
                  f"${summary['net_mrr_movement']:,.0f}")
        st.metric("Latest MRR",
                  f"${summary['total_mrr']:,.0f}")


# ══════════════════════════════════════════════════════════════
# PAGE 3 — CUSTOMER ANALYSIS
# ══════════════════════════════════════════════════════════════

elif page == "👥 Customer Analysis":
    st.title("👥 Customer Analysis")
    st.markdown("---")

    col1, col2 = st.columns(2)

    with col1:
        st.subheader("Customers by Plan")
        plan_df = df_customers.groupby("plan").size()\
                               .reset_index(name="Count")
        fig = px.bar(plan_df, x="plan", y="Count",
                     color="plan",
                     color_discrete_sequence=
                     px.colors.sequential.Blues_r)
        fig.update_layout(height=300, showlegend=False)
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        st.subheader("Top Countries")
        country_df = pd.DataFrame(
            list(summary['country_counts'].items()),
            columns=["Country","Customers"]
        )
        fig = px.bar(country_df,
                     x="Customers", y="Country",
                     orientation="h",
                     color_discrete_sequence=["#2E5090"])
        fig.update_layout(height=300)
        st.plotly_chart(fig, use_container_width=True)

    # ── Plan Analysis Table ───────────────────────────────────
    st.subheader("Plan Performance")
    df_c = df_customers.copy()
    df_c["mrr"] = pd.to_numeric(df_c["mrr"], errors="coerce")

    plan_analysis = []
    for plan, grp in df_c.groupby("plan"):
        active_n  = (grp["status"]=="Active").sum()
        churned_n = (grp["status"]=="Churned").sum()
        total_n   = active_n + churned_n
        churn_pct = churned_n/total_n*100 if total_n else 0
        avg_mrr   = grp[grp["status"]=="Active"]["mrr"].mean()
        plan_analysis.append({
            "Plan":       plan,
            "Active":     active_n,
            "Churned":    churned_n,
            "Churn Rate": f"{churn_pct:.1f}%",
            "Avg MRR":    f"${avg_mrr:,.0f}" 
                          if not pd.isna(avg_mrr) else "N/A"
        })

    st.dataframe(pd.DataFrame(plan_analysis),
                 use_container_width=True,
                 hide_index=True)


# ══════════════════════════════════════════════════════════════
# PAGE 4 — CASH FLOW
# ══════════════════════════════════════════════════════════════

elif page == "💰 Cash Flow":
    st.title("💰 Cash Flow Analysis")
    st.markdown("---")

    df_cf = df_cashflow.copy()
    df_cf["month"] = pd.to_datetime(df_cf["month"],
                                     errors="coerce")
    for col in ["cash_inflow_operations",
                "cash_outflow_operations",
                "net_cash_flow",
                "closing_cash_balance"]:
        if col in df_cf.columns:
            df_cf[col] = pd.to_numeric(df_cf[col],
                                        errors="coerce")
    df_cf = df_cf.sort_values("month")

    # KPIs
    col1,col2,col3 = st.columns(3)
    col1.metric("Latest Cash Balance",
                f"${summary['latest_cash']:,.0f}")
    col2.metric("Avg Monthly Burn",
                f"${summary['avg_monthly_burn']:,.0f}")
    col3.metric("Runway",
                f"{summary['runway_months']:.1f} months",
                delta=summary['runway_status'],
                delta_color="inverse"
                if summary['runway_status'] != "Safe"
                else "normal")

    st.markdown("---")

    # ── Cash Balance Trend ────────────────────────────────────
    st.subheader("Cash Balance Trend")
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=df_cf["month"],
        y=df_cf["closing_cash_balance"],
        mode="lines+markers",
        name="Cash Balance",
        line=dict(color="#2E5090", width=2),
        fill="tozeroy",
        fillcolor="rgba(46,80,144,0.1)"
    ))
    fig.add_hline(y=0, line_dash="dash",
                  line_color="red",
                  annotation_text="Zero Cash")
    fig.update_layout(height=350,
                      xaxis_title="Month",
                      yaxis_title="Balance ($)")
    st.plotly_chart(fig, use_container_width=True)

    # ── Inflow vs Outflow ─────────────────────────────────────
    st.subheader("Inflow vs Outflow")
    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=df_cf["month"],
        y=df_cf["cash_inflow_operations"],
        name="Inflow",
        marker_color="#1A7A4A"
    ))
    fig.add_trace(go.Bar(
        x=df_cf["month"],
        y=df_cf["cash_outflow_operations"],
        name="Outflow",
        marker_color="#C0392B"
    ))
    fig.update_layout(height=350,
                      barmode="group",
                      xaxis_title="Month",
                      yaxis_title="Amount ($)")
    st.plotly_chart(fig, use_container_width=True)


# ══════════════════════════════════════════════════════════════
# PAGE 5 — SCENARIO MODELING
# ══════════════════════════════════════════════════════════════

elif page == "🎯 Scenario Modeling":
    st.title("🎯 Scenario Modeling")
    st.markdown("*Real-time impact analysis — "
                "adjust sliders to see results instantly*")
    st.markdown("---")

    col1, col2 = st.columns([1,2])

    with col1:
        st.subheader("Adjust Variables")

        expense_change = st.slider(
            "Expenses Change (%)",
            min_value=-50, max_value=50, value=0, step=5,
            help="Negative = cost reduction"
        )
        churn_change = st.slider(
            "Churn Rate Change (%)",
            min_value=-5.0, max_value=10.0,
            value=0.0, step=0.5,
            help="Negative = improvement"
        )
        mrr_growth = st.slider(
            "MRR Growth (%)",
            min_value=-20, max_value=50,
            value=0, step=5,
            help="Monthly MRR change"
        )
        new_hires = st.slider(
            "New Hires",
            min_value=0, max_value=10,
            value=0, step=1,
            help="Each hire ~$8,000/month"
        )

    with col2:
        st.subheader("Projected Impact")

        # ── Calculations ──────────────────────────────────────
        base_burn    = summary["avg_monthly_burn"]
        base_mrr     = summary["total_mrr"]
        base_churn   = summary["churn_rate"]
        base_cash    = summary["latest_cash"]

        new_burn     = base_burn * (1 + expense_change/100) \
                       + (new_hires * 8000)
        new_mrr      = base_mrr * (1 + mrr_growth/100)
        new_churn    = max(0, base_churn + churn_change)
        new_runway   = base_cash / new_burn \
                       if new_burn > 0 else 999
        new_arr      = new_mrr * 12
        new_r40      = mrr_growth + config["gross_margin_pct"]

        # ── Delta display ─────────────────────────────────────
        c1,c2,c3 = st.columns(3)
        c1.metric("New MRR",
                  f"${new_mrr:,.0f}",
                  delta=f"${new_mrr-base_mrr:+,.0f}")
        c2.metric("New Burn Rate",
                  f"${new_burn:,.0f}",
                  delta=f"${new_burn-base_burn:+,.0f}",
                  delta_color="inverse")
        c3.metric("New Runway",
                  f"{new_runway:.1f} mo",
                  delta=f"{new_runway-summary['runway_months']:+.1f} mo",
                  delta_color="normal"
                  if new_runway > summary["runway_months"]
                  else "inverse")

        c1,c2,c3 = st.columns(3)
        c1.metric("New ARR",    f"${new_arr:,.0f}")
        c2.metric("New Churn",  f"{new_churn:.1f}%")
        c3.metric("Rule of 40", f"{new_r40:.1f}")

        # ── Cash projection chart ─────────────────────────────
        st.subheader("12-Month Cash Projection")
        months_ahead = list(range(1,13))
        cash_proj    = []
        cash         = base_cash

        for m in months_ahead:
            mrr_m  = new_mrr * (1 + mrr_growth/100/12 * m)
            cash  += mrr_m - new_burn
            cash_proj.append(cash)

        fig = go.Figure()
        fig.add_trace(go.Scatter(
            x=months_ahead, y=cash_proj,
            mode="lines+markers",
            name="Projected Cash",
            line=dict(
                color="#1A7A4A"
                if cash_proj[-1] > 0 else "#C0392B",
                width=2
            ),
            fill="tozeroy",
            fillcolor="rgba(26,122,74,0.1)"
            if cash_proj[-1] > 0
            else "rgba(192,57,43,0.1)"
        ))
        fig.add_hline(y=0, line_dash="dash",
                      line_color="red",
                      annotation_text="Cash = 0")
        fig.update_layout(
            height=300,
            xaxis_title="Months Ahead",
            yaxis_title="Cash Balance ($)"
        )
        st.plotly_chart(fig, use_container_width=True)

        # ── Recommendation ────────────────────────────────────
        st.markdown("**Recommendation:**")
        if new_runway < 6:
            st.error("🚨 Critical — Raise capital or cut "
                     "burn immediately")
        elif new_runway < 12:
            st.warning("⚠️ Start fundraising conversations now")
        else:
            st.success("✅ Runway is healthy under "
                       "this scenario")