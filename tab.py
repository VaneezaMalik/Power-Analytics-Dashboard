import streamlit as st
import pandas as pd
import plotly.express as px
from pathlib import Path

# =========================
# PAGE SETUP
# =========================
st.set_page_config(page_title="Power Systems Analytics Dashboard", layout="wide")

# =========================
# GLOBAL STYLING
# =========================
st.markdown(
    """
    <style>
    .stApp {
        background-color: #1f2733;
        color: #f1f5f9;
    }

    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
        max-width: 1450px;
    }

    header[data-testid="stHeader"] {
        background-color: #1f2733;
    }

    h1, h2, h3, h4, h5, h6, p, label, div {
        color: #f1f5f9;
    }

    .use-case-box {
        background: linear-gradient(135deg, #2a3441 0%, #1e2c3a 100%);
        border: 1px solid #3b4f63;
        border-left: 4px solid #ff6b81;
        border-radius: 12px;
        padding: 14px 20px;
        margin-bottom: 18px;
        display: flex;
        gap: 32px;
    }

    .use-case-block {
        flex: 1;
    }

    .use-case-label {
        font-size: 0.72rem;
        text-transform: uppercase;
        letter-spacing: 0.1em;
        color: #94a3b8;
        margin-bottom: 4px;
    }

    .use-case-text {
        font-size: 0.88rem;
        color: #e2e8f0;
        line-height: 1.4;
    }

    .objective-text {
        font-size: 0.92rem;
        color: #dbe4ee;
        line-height: 1.45;
    }

    .kpi-card {
        background: #111827;
        border-radius: 18px;
        padding: 18px 20px;
        border: 1px solid #334155;
        box-shadow: 0 14px 34px rgba(0,0,0,0.28);
    }

    .kpi-label {
        font-size: 0.78rem;
        text-transform: uppercase;
        letter-spacing: .08em;
        color: #94a3b8;
        margin-bottom: 6px;
    }

    .kpi-value {
        font-size: 2rem;
        font-weight: 800;
        color: #f8fafc;
    }

    .kpi-unit {
        font-size: 0.9rem;
        color: #cbd5e1;
        margin-left: 4px;
    }

    .chip-lilac {
        display: inline-block;
        padding: 4px 10px;
        border-radius: 999px;
        font-size: 0.76rem;
        margin-top: 8px;
        background: rgba(196, 181, 253, 0.18);
        color: #d8ccff;
    }

    .chip-blue {
        display: inline-block;
        padding: 4px 10px;
        border-radius: 999px;
        font-size: 0.76rem;
        margin-top: 8px;
        background: rgba(147, 197, 253, 0.18);
        color: #bfdbfe;
    }

    .chip-pink {
        display: inline-block;
        padding: 4px 10px;
        border-radius: 999px;
        font-size: 0.76rem;
        margin-top: 8px;
        background: rgba(244, 114, 182, 0.16);
        color: #f9a8d4;
    }

    .panel-card {
        background: #25303d;
        border-radius: 18px;
        padding: 16px 18px 10px 18px;
        border: 1px solid #39485b;
        box-shadow: 0 10px 28px rgba(0,0,0,0.22);
        margin-bottom: 16px;
    }

    .panel-title {
        font-size: 1rem;
        font-weight: 700;
        color: #f8fafc;
        margin-bottom: 4px;
    }

    .panel-sub {
        font-size: 0.8rem;
        color: #b8c4d3;
        margin-bottom: 10px;
    }

    .method-box {
        background: #2a3441;
        border: 1px solid #3b4654;
        border-radius: 14px;
        padding: 14px 16px;
        margin-bottom: 12px;
        color: #e2e8f0;
    }

    div[data-baseweb="select"] > div {
        background-color: #d9dde3 !important;
        color: #111827 !important;
        border-radius: 14px !important;
    }

    div[data-baseweb="select"] * {
        color: #111827 !important;
    }

    div[data-baseweb="popover"] * {
        color: #111827 !important;
    }

    ul[data-baseweb="menu"] li {
        color: #111827 !important;
        background-color: #f1f5f9 !important;
    }

    ul[data-baseweb="menu"] li:hover {
        background-color: #dde3ea !important;
    }

    div[data-baseweb="tag"],
    div[data-baseweb="tag"] *,
    span[data-baseweb="tag"],
    span[data-baseweb="tag"] *,
    .stMultiSelect span[data-baseweb="tag"],
    .stMultiSelect [data-baseweb="tag"] {
        background-color: #d9dde3 !important;
        color: #111827 !important;
        border-radius: 8px !important;
        border: none !important;
    }

    .stTabs [data-baseweb="tab-list"] {
        gap: 14px;
    }

    .stTabs [data-baseweb="tab"] {
        background-color: transparent;
        color: #cbd5e1;
        font-size: 1.05rem;
        padding: 8px 4px;
    }

    .stTabs [aria-selected="true"] {
        color: #f8fafc !important;
        border-bottom: 2px solid #ff6b81 !important;
    }

    .stDataFrame, .stTable {
        background-color: #25303d !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# =========================
# HEADER
# =========================
st.title("⚡ Power Systems Analytics & Intelligence Dashboard")
st.caption("Future Energy Scenarios (FES) 2025 — electricity-only decision-support dashboard for demand growth, peak stress, and supply transformation.")

# =========================
# FILE PATH
# =========================
FILE_PATH = Path(__file__).parent / "data" / "Original-Workbook.xlsx"

# =========================
# HELPERS
# =========================
def year_columns(df: pd.DataFrame) -> list:
    cols = []
    for c in df.columns:
        if isinstance(c, (int, float)) and 2020 <= int(c) <= 2050:
            cols.append(c)
    return cols

def clean_base_df(df: pd.DataFrame) -> pd.DataFrame:
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all").copy()
    unnamed = [c for c in df.columns if isinstance(c, str) and c.startswith("Unnamed")]
    if unnamed:
        df = df.drop(columns=unnamed, errors="ignore")
    return df

def safe_numeric(df: pd.DataFrame, cols: list) -> pd.DataFrame:
    for c in cols:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    return df

def apply_dashboard_theme(fig):
    fig.update_layout(
        paper_bgcolor="#25303d",
        plot_bgcolor="#25303d",
        font=dict(color="#e5edf5"),
        margin=dict(l=30, r=20, t=30, b=30),
        legend=dict(
            bgcolor="rgba(0,0,0,0)",
            font=dict(color="#dbe4ee")
        ),
        xaxis=dict(
            showgrid=False,
            zeroline=False,
            linecolor="#516172",
            tickfont=dict(color="#dbe4ee")
        ),
        yaxis=dict(
            showgrid=True,
            gridcolor="rgba(203,213,225,0.10)",
            zeroline=False,
            linecolor="#516172",
            tickfont=dict(color="#dbe4ee")
        )
    )
    return fig

DEMAND_COLORS = ["#c4b5fd", "#93c5fd", "#f9a8d4", "#a5b4fc", "#fbcfe8"]
SUPPLY_COLORS = ["#c4b5fd", "#93c5fd", "#f9a8d4", "#a7f3d0", "#fde68a", "#bfdbfe"]


# =========================
# LOAD SHEETS
# =========================
@st.cache_data
def load_fes_sheets(path: Path):
    ed1 = pd.read_excel(path, sheet_name="ED1", header=4, engine="openpyxl")
    es1 = pd.read_excel(path, sheet_name="ES1", header=8, engine="openpyxl")
    

    ed1 = clean_base_df(ed1)
    es1 = clean_base_df(es1)
   

    ed1 = safe_numeric(ed1, year_columns(ed1))
    es1 = safe_numeric(es1, year_columns(es1))
    

    return ed1, es1

try:
    ed1_df, es1_df = load_fes_sheets(FILE_PATH)
except FileNotFoundError:
    st.error(f"Excel file not found at: {FILE_PATH}")
    st.stop()
except Exception as e:
    st.error(f"Error loading workbook: {e}")
    st.stop()

# =========================
# TIDY FUNCTIONS
# =========================
@st.cache_data
def tidy_ed1_total_demand(ed1: pd.DataFrame) -> pd.DataFrame:
    yrs = year_columns(ed1)
    df = ed1.copy()

    df = df[
        (df["Fuel"] == "Electricity") &
        (df["Data item"] == "GBFES System Demand: Total") &
        (df["Peak/ Annual/ Minimum"] == "Annual [Fiscal]")
    ][["Pathway"] + yrs]

    df = df.melt(id_vars="Pathway", var_name="Year", value_name="Demand_GWh")
    df["Year"] = df["Year"].astype(int)
    df["Pathway"] = df["Pathway"].astype(str)
    return df.dropna(subset=["Demand_GWh"])

@st.cache_data
def tidy_ed1_peak_demand(ed1: pd.DataFrame) -> pd.DataFrame:
    yrs = year_columns(ed1)
    df = ed1.copy()
    df["Data item"] = df["Data item"].astype(str).str.strip()

    df = df[
        (df["Data item"] == "GBFES Peak Customer Demand: Total Consumption plus Losses") &
        (df["Peak/ Annual/ Minimum"] == "Peak")
    ][["Pathway"] + yrs]

    df = df.melt(id_vars="Pathway", var_name="Year", value_name="Peak_GW")
    df["Year"] = df["Year"].astype(int)
    df["Peak_GW"] = pd.to_numeric(df["Peak_GW"], errors="coerce")
    df["Pathway"] = df["Pathway"].astype(str)
    return df.dropna(subset=["Peak_GW"])

@st.cache_data
def tidy_es1_capacity(es1: pd.DataFrame) -> pd.DataFrame:
    yrs = year_columns(es1)
    df = es1.copy()

    df = df[df["Variable"] == "Capacity (MW)"][["Pathway", "Connection", "Category", "Type", "SubType"] + yrs]
    df = df.melt(
        id_vars=["Pathway", "Connection", "Category", "Type", "SubType"],
        var_name="Year",
        value_name="Capacity_MW"
    )
    df["Year"] = df["Year"].astype(int)
    return df.dropna(subset=["Capacity_MW"])

@st.cache_data
def tidy_es1_generation(es1: pd.DataFrame) -> pd.DataFrame:
    yrs = year_columns(es1)
    df = es1.copy()

    df = df[df["Variable"] == "Generation (TWh)"][["Pathway", "Connection", "Category", "Type", "SubType"] + yrs]
    df = df.melt(
        id_vars=["Pathway", "Connection", "Category", "Type", "SubType"],
        var_name="Year",
        value_name="Generation_TWh"
    )
    df["Year"] = df["Year"].astype(int)
    return df.dropna(subset=["Generation_TWh"])



demand_tidy = tidy_ed1_total_demand(ed1_df)
peak_tidy = tidy_ed1_peak_demand(ed1_df)
capacity_tidy = tidy_es1_capacity(es1_df)
generation_tidy = tidy_es1_generation(es1_df)


# =========================
# TABS
# =========================
tab1, tab2, = st.tabs(
    [
        "📈 Use Case 1: Demand & Peak",
        "⚡ Use Case 2: Generation & Capacity",
    ]
)

# =========================
# TAB 1 - DEMAND & PEAK
# =========================
with tab1:
    st.subheader("Use Case 1 — Electricity Demand and Peak Demand Assessment")

    st.markdown(
        """
        <div class="use-case-box">
            <div class="use-case-block">
                <div class="use-case-label">User</div>
                <div class="use-case-text">Energy system planners and network operators</div>
            </div>
            <div class="use-case-block">
                <div class="use-case-label">Scenario</div>
                <div class="use-case-text">Compare future electricity demand and peak stress across FES pathways to identify infrastructure planning pressure.</div>
            </div>
            <div class="use-case-block">
                <div class="use-case-label">Insight</div>
                <div class="use-case-text">Identifies which pathways drive the highest system pressure and quantifies planning uncertainty to inform grid reinforcement decisions.</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        "<p style='font-size:0.85rem;color:#94a3b8;margin-top:-8px;margin-bottom:12px;'>"
        "System stress is evaluated using the peak-to-average ratio and load factor, which quantify the relationship between typical and extreme demand conditions across FES pathways."
        "</p>",
        unsafe_allow_html=True
    )
    FES_PATHWAYS = ["Holistic Transition", "Electric Engagement", "Hydrogen Evolution", "Falling Behind"]

    demand_fes = demand_tidy[demand_tidy["Pathway"].isin(FES_PATHWAYS)].copy()
    peak_fes = peak_tidy[peak_tidy["Pathway"].isin(FES_PATHWAYS)].copy()

    # FES 2025 projections start from 2025 — exclude historical years
    demand_fes = demand_fes[demand_fes["Year"] >= 2025].copy()
    peak_fes = peak_fes[peak_fes["Year"] >= 2025].copy()

    # Convert GWh → average GW globally
    demand_fes["Avg_GW"] = demand_fes["Demand_GWh"] / 8760

    years_available = sorted(demand_fes["Year"].dropna().unique().tolist())
    BASE_YEAR = 2025

    c1, c2 = st.columns([1.3, 1])

    with c1:
        selected_pathways = st.multiselect(
            "Select pathways",
            FES_PATHWAYS,
            default=FES_PATHWAYS,
            key="tab1_pathways"
        )

    with c2:
        y1, y2 = st.columns(2)
        with y1:
            start_year = st.selectbox(
                "Start year",
                years_available,
                index=0,
                key="tab1_start_year"
            )
        with y2:
            end_year = st.selectbox(
                "End year",
                years_available,
                index=len(years_available) - 1,
                key="tab1_end_year"
            )

    if not selected_pathways:
        st.warning("Select at least one pathway.")
        st.stop()

    if start_year > end_year:
        st.warning("Start year must be earlier than or equal to end year.")
        st.stop()

    demand_plot = demand_fes[
        (demand_fes["Pathway"].isin(selected_pathways)) &
        (demand_fes["Year"] >= start_year) &
        (demand_fes["Year"] <= end_year)
    ].copy()
    peak_plot = peak_fes[
        (peak_fes["Pathway"].isin(selected_pathways)) &
        (peak_fes["Year"] >= start_year) &
        (peak_fes["Year"] <= end_year)
    ].copy()

    kpi_demand_end = demand_plot[demand_plot["Year"] == end_year]
    kpi_peak_end = peak_plot[peak_plot["Year"] == end_year]
    kpi_demand_base = demand_fes[demand_fes["Year"] == BASE_YEAR]
    kpi_peak_base = peak_fes[peak_fes["Year"] == BASE_YEAR]

    # ---- KPI ROW 1 ----
    k1, k2, k3 = st.columns(3)

    if not kpi_demand_end.empty:
        max_d = kpi_demand_end.loc[kpi_demand_end["Avg_GW"].idxmax()]
        min_d = kpi_demand_end.loc[kpi_demand_end["Avg_GW"].idxmin()]
        with k1:
            st.markdown(
                f"""<div class="kpi-card">
                    <div class="kpi-label">Highest Avg Demand ({end_year})</div>
                    <div class="kpi-value">{max_d['Avg_GW']:,.1f}<span class="kpi-unit"> GW</span></div>
                    <div class="chip-lilac">{max_d['Pathway']}</div>
                </div>""", unsafe_allow_html=True)
        with k2:
            st.markdown(
                f"""<div class="kpi-card">
                    <div class="kpi-label">Lowest Avg Demand ({end_year})</div>
                    <div class="kpi-value">{min_d['Avg_GW']:,.1f}<span class="kpi-unit"> GW</span></div>
                    <div class="chip-blue">{min_d['Pathway']}</div>
                </div>""", unsafe_allow_html=True)

    if not kpi_peak_end.empty:
        max_p = kpi_peak_end.loc[kpi_peak_end["Peak_GW"].idxmax()]
        with k3:
            st.markdown(
                f"""<div class="kpi-card">
                    <div class="kpi-label">Highest Peak Demand ({end_year})</div>
                    <div class="kpi-value">{max_p['Peak_GW']:,.1f}<span class="kpi-unit"> GW</span></div>
                    <div class="chip-pink">{max_p['Pathway']}</div>
                </div>""", unsafe_allow_html=True)

    st.markdown("<div style='margin-top:10px'></div>", unsafe_allow_html=True)

    # ---- KPI ROW 2 ----
    k4, k5, k6 = st.columns(3)

    if not kpi_demand_end.empty and not kpi_demand_base.empty:
        max_pathway = max_d["Pathway"]
        base_val = kpi_demand_base[kpi_demand_base["Pathway"] == max_pathway]["Avg_GW"]
        end_val = kpi_demand_end[kpi_demand_end["Pathway"] == max_pathway]["Avg_GW"]
        if not base_val.empty and not end_val.empty and base_val.values[0] > 0:
            demand_growth_pct = ((end_val.values[0] - base_val.values[0]) / base_val.values[0]) * 100

            # Find pathway with smallest ratio decline — most peaky character retained
            ratio_changes = []
            for pw in selected_pathways:
                bv = kpi_demand_base[kpi_demand_base["Pathway"] == pw]["Avg_GW"]
                ev = kpi_demand_end[kpi_demand_end["Pathway"] == pw]["Avg_GW"]
                bp = kpi_peak_base[kpi_peak_base["Pathway"] == pw]["Peak_GW"]
                ep = kpi_peak_end[kpi_peak_end["Pathway"] == pw]["Peak_GW"]
                if not bv.empty and not ev.empty and not bp.empty and not ep.empty:
                    r_start = bp.values[0] / bv.values[0]
                    r_end = ep.values[0] / ev.values[0]
                    ratio_changes.append({"Pathway": pw, "ratio_start": r_start, "ratio_end": r_end, "delta": r_end - r_start})

            if ratio_changes:
                rc_df = pd.DataFrame(ratio_changes)
                # Smallest decline = most stress retained
                most_stressed = rc_df.loc[rc_df["delta"].idxmax()]
                delta_ratio = most_stressed["delta"]
                delta_str = f"{delta_ratio:+.3f}"
                stress_label = "Smallest ratio decline — highest peaking stress retained" if delta_ratio == rc_df["delta"].max() else ""
                with k4:
                    st.markdown(
                        f"""<div class="kpi-card">
                            <div class="kpi-label">Ratio Change ({BASE_YEAR}→{end_year})</div>
                            <div class="kpi-value">{delta_str}<span class="kpi-unit"> Δ ratio</span></div>
                            <div class="chip-lilac">{most_stressed['Pathway']}</div>
                            <div style="font-size:0.72rem;color:#94a3b8;margin-top:6px;">⚠ {stress_label}</div>
                        </div>""", unsafe_allow_html=True)

    if not kpi_demand_end.empty and len(kpi_demand_end) > 1:
        delta_gw = kpi_demand_end["Avg_GW"].max() - kpi_demand_end["Avg_GW"].min()
        with k5:
            st.markdown(
                f"""<div class="kpi-card">
                    <div class="kpi-label">Pathway Uncertainty Range ({end_year})</div>
                    <div class="kpi-value">{delta_gw:,.1f}<span class="kpi-unit"> GW</span></div>
                    <div class="chip-blue">Spread across selected pathways</div>
                </div>""", unsafe_allow_html=True)

    if not kpi_peak_end.empty and not kpi_demand_end.empty:
        peak_pathway = max_p["Pathway"]
        annual_val = kpi_demand_end[kpi_demand_end["Pathway"] == peak_pathway]["Avg_GW"]
        if not annual_val.empty and annual_val.values[0] > 0:
            load_factor = (annual_val.values[0] / max_p["Peak_GW"]) * 100
            ratio_val = max_p["Peak_GW"] / annual_val.values[0]
            with k6:
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Peak-to-Average Ratio ({end_year})</div>
                        <div class="kpi-value">{ratio_val:.3f}<span class="kpi-unit"> ×</span></div>
                        <div class="chip-pink">{peak_pathway} — load factor {load_factor:.1f}%</div>
                    </div>""", unsafe_allow_html=True)

    st.markdown("<div style='margin-top:6px'></div>", unsafe_allow_html=True)

    # Unit note — academically defensible
    st.caption("ℹ️ Average demand is expressed as equivalent continuous power (GW), derived from annual energy values (GWh ÷ 8,760 hours).")

    import plotly.graph_objects as go

    # Fixed colour map — same pathway always same colour across all charts
    PATHWAY_COLORS = {
        pathway: DEMAND_COLORS[i % len(DEMAND_COLORS)]
        for i, pathway in enumerate(FES_PATHWAYS)
    }

    ref_avg = kpi_demand_base[kpi_demand_base["Pathway"] == selected_pathways[0]]["Avg_GW"]
    ref_peak = kpi_peak_base[kpi_peak_base["Pathway"] == selected_pathways[0]]["Peak_GW"]
    ref_avg = ref_avg.values[0] if not ref_avg.empty else None
    ref_peak = ref_peak.values[0] if not ref_peak.empty else None

    # Build merged df with ratio for all pathways across years
    ratio_rows = []
    for pathway in selected_pathways:
        d = demand_plot[demand_plot["Pathway"] == pathway][["Year", "Avg_GW"]].copy()
        p = peak_plot[peak_plot["Pathway"] == pathway][["Year", "Peak_GW"]].copy()
        merged = d.merge(p, on="Year")
        merged["Ratio"] = merged["Peak_GW"] / merged["Avg_GW"]
        merged["Load_Factor"] = (merged["Avg_GW"] / merged["Peak_GW"]) * 100
        merged["Pathway"] = pathway
        ratio_rows.append(merged)
    ratio_df = pd.concat(ratio_rows, ignore_index=True) if ratio_rows else pd.DataFrame()

    # =================== ROW 1 ===================
    row1c1, row1c2 = st.columns(2)

    # --- TOP LEFT: Trajectory + per-pathway shaded gap ---
    with row1c1:
        st.markdown(
            """<div class="panel-card">
                <div class="panel-title">Demand Trajectories with Peak–Average Gap</div>
                <div class="panel-sub">Solid = average GW &nbsp;|&nbsp; Dashed = peak GW &nbsp;|&nbsp; Shaded zone = peak–average gap (indicative of additional capacity requirement)</div>""",
            unsafe_allow_html=True)

        fig_traj = go.Figure()

        for i, pathway in enumerate(selected_pathways):
            color = PATHWAY_COLORS[pathway]
            d = demand_plot[demand_plot["Pathway"] == pathway].sort_values("Year")
            p = peak_plot[peak_plot["Pathway"] == pathway].sort_values("Year")

            # Shaded gap between avg and peak per pathway
            fig_traj.add_trace(go.Scatter(
                x=pd.concat([d["Year"], p["Year"][::-1]]),
                y=pd.concat([d["Avg_GW"], p["Peak_GW"][::-1]]),
                fill="toself",
                fillcolor=f"rgba({','.join(str(int(c*255)) for c in __import__('matplotlib.colors', fromlist=['to_rgb']).to_rgb(color))},0.08)" if False else f"rgba(196,181,253,0.07)" if i == 0 else f"rgba(147,197,253,0.07)" if i == 1 else f"rgba(249,168,212,0.07)" if i == 2 else f"rgba(165,180,252,0.07)",
                line=dict(color="rgba(0,0,0,0)"),
                name=f"{pathway} gap", showlegend=False, hoverinfo="skip"
            ))

            fig_traj.add_trace(go.Scatter(
                x=d["Year"], y=d["Avg_GW"], mode="lines",
                name=f"{pathway} (avg)", line=dict(color=color, width=2.5),
                hovertemplate="%{y:.1f} GW<extra>" + pathway + " avg</extra>"
            ))
            fig_traj.add_trace(go.Scatter(
                x=p["Year"], y=p["Peak_GW"], mode="lines",
                name=f"{pathway} (peak)", line=dict(color=color, width=2, dash="dash"),
                hovertemplate="%{y:.1f} GW<extra>" + pathway + " peak</extra>"
            ))

        fig_traj.update_layout(
            height=380, yaxis_title="Power (GW)", xaxis_title="Year",
            legend=dict(font=dict(size=9)), hovermode="x unified"
        )
        fig_traj = apply_dashboard_theme(fig_traj)
        st.plotly_chart(fig_traj, use_container_width=True)
        st.markdown(
            "<p style='font-size:0.78rem;color:#94a3b8;margin-top:-8px;'>⚙️ <b>Insight:</b> Increasing separation between average and peak demand is indicative of increased requirement for dispatchable or flexible capacity to cover peak conditions above typical system load.</p>",
            unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

    # --- TOP RIGHT: Peak/Average ratio over time ---
    with row1c2:
        st.markdown(
            """<div class="panel-card">
                <div class="panel-title">Peak-to-Average Ratio Over Time</div>
                <div class="panel-sub">Dimensionless ratio — higher value = more volatile system = greater reliance on flexible or dispatchable capacity</div>""",
            unsafe_allow_html=True)

        fig_ratio = go.Figure()

        if not ratio_df.empty:
            # Reference line at median ratio for context
            median_ratio = ratio_df["Ratio"].median()
            fig_ratio.add_hline(
                y=median_ratio, line_dash="dot", line_color="#64748b", line_width=1.2,
                annotation_text=f"Median across pathways ({median_ratio:.2f})",
                annotation_font_color="#64748b", annotation_position="top left",
                annotation_font_size=10
            )

            for i, pathway in enumerate(selected_pathways):
                pdata = ratio_df[ratio_df["Pathway"] == pathway]
                color = PATHWAY_COLORS[pathway]
                fig_ratio.add_trace(go.Scatter(
                    x=pdata["Year"], y=pdata["Ratio"], mode="lines",
                    name=pathway, line=dict(color=color, width=2.5),
                    hovertemplate="%{y:.3f}<extra>" + pathway + "</extra>"
                ))

        fig_ratio.update_layout(
            height=380, yaxis_title="Peak / Average Ratio", xaxis_title="Year",
            legend=dict(font=dict(size=9)), hovermode="x unified"
        )
        fig_ratio = apply_dashboard_theme(fig_ratio)
        st.plotly_chart(fig_ratio, use_container_width=True)
        st.markdown(
            "<p style='font-size:0.78rem;color:#94a3b8;margin-top:-8px;'>⚙️ <b>Insight:</b> All FES pathways show a declining ratio over time, indicating that average demand grows faster than peak demand as electrification progresses. Pathways retaining a higher ratio indicate greater variability between typical and extreme demand conditions, remaining indicative of increased requirement for dispatchable or flexible capacity.</p>",
            unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

    # =================== ROW 2 ===================
    row2c1, row2c2 = st.columns(2)

    # --- BOTTOM LEFT: Ranked ratio at target year (standout chart) ---
    with row2c1:
        st.markdown(
            f"""<div class="panel-card">
                <div class="panel-title">Scenario Stress Ranking — Peak-to-Average Ratio ({end_year})</div>
                <div class="panel-sub">Higher ratio = greater reliance on dispatchable or flexible capacity &nbsp;|&nbsp; Sorted by system stress</div>""",
            unsafe_allow_html=True)

        if not ratio_df.empty:
            ranked = ratio_df[ratio_df["Year"] == end_year][["Pathway", "Ratio"]].copy()
            ranked = ranked.sort_values("Ratio", ascending=True)

            # Highlight highest ratio
            bar_colors = [PATHWAY_COLORS[p] if p != ranked.iloc[-1]["Pathway"] else "#f9a8d4"
                          for p in ranked["Pathway"]]

            fig_ranked = go.Figure(go.Bar(
                y=ranked["Pathway"], x=ranked["Ratio"],
                orientation="h",
                marker_color=bar_colors,
                text=ranked["Ratio"].apply(lambda v: f"{v:.3f}"),
                textposition="outside",
                textfont=dict(color="#dbe4ee", size=11),
                hovertemplate="%{x:.3f}<extra>%{y}</extra>"
            ))
            fig_ranked.update_layout(
                height=380, xaxis_title="Peak / Average Ratio", yaxis_title="",
                showlegend=False,
                xaxis=dict(range=[0, ranked["Ratio"].max() * 1.15])
            )
            fig_ranked = apply_dashboard_theme(fig_ranked)
            st.plotly_chart(fig_ranked, use_container_width=True)

        st.markdown(
            "<p style='font-size:0.78rem;color:#94a3b8;margin-top:-8px;'>⚙️ <b>Insight:</b> The pathway with the highest ratio at the target year exhibits the greatest variability between typical and extreme demand conditions. Although all pathways show declining ratios over time, the highest-ranked pathway retains the most peaking character, remaining indicative of greater planning complexity and flexibility requirements.</p>",
            unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

    # --- BOTTOM RIGHT: Load Factor evolution ---
    with row2c2:
        st.markdown(
            """<div class="panel-card">
                <div class="panel-title">System Load Factor Evolution</div>
                <div class="panel-sub">Load factor = average GW / peak GW × 100 &nbsp;|&nbsp; Lower value = more peaky system = reduced utilisation efficiency</div>""",
            unsafe_allow_html=True)

        fig_lf = go.Figure()

        if not ratio_df.empty:
            for i, pathway in enumerate(selected_pathways):
                pdata = ratio_df[ratio_df["Pathway"] == pathway]
                color = PATHWAY_COLORS[pathway]
                fig_lf.add_trace(go.Scatter(
                    x=pdata["Year"], y=pdata["Load_Factor"], mode="lines",
                    name=pathway, line=dict(color=color, width=2.5),
                    hovertemplate="%{y:.1f}%<extra>" + pathway + "</extra>"
                ))

        fig_lf.update_layout(
            height=380, yaxis_title="Load Factor (%)", xaxis_title="Year",
            legend=dict(font=dict(size=9)), hovermode="x unified"
        )
        fig_lf = apply_dashboard_theme(fig_lf)
        st.plotly_chart(fig_lf, use_container_width=True)
        st.markdown(
            "<p style='font-size:0.78rem;color:#94a3b8;margin-top:-8px;'>⚙️ <b>Insight:</b> A rising load factor across FES pathways indicates that average demand grows faster than peak demand as electrification progresses, improving system utilisation efficiency over time. Pathways with a lower load factor at the target year retain greater peaking character and remain indicative of increased reliance on flexible generation assets.</p>",
            unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

# =========================
# TAB 2 - GENERATION & CAPACITY
# =========================
with tab2:
    st.subheader("Use Case 2 — Generation Mix and Capacity Comparison")


    st.markdown(
        """
        <div class="use-case-box">
            <div class="use-case-block">
                <div class="use-case-label">User</div>
                <div class="use-case-text">Power system planners and infrastructure analysts</div>
            </div>
            <div class="use-case-block">
                <div class="use-case-label">Scenario</div>
                <div class="use-case-text">Compare how installed generation capacity and technology mix evolve across FES pathways to 2050, assessing the scale and structural transformation of the UK electricity system.</div>
            </div>
            <div class="use-case-block">
                <div class="use-case-label">Insight</div>
                <div class="use-case-text">Quantifies the pace and scale of renewable transition, cross-pathway capacity divergence, and the evolving balance between renewable, dispatchable, and storage technologies.</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        "<p style='font-size:0.85rem;color:#94a3b8;margin-top:-8px;margin-bottom:12px;'>"
        "Core metrics: installed capacity by technology group (GW), generation output by technology group (GW), and renewable share of installed capacity (%). Source: ES1."
        "</p>",
        unsafe_allow_html=True
    )

    # =========================
    # TECHNOLOGY GROUPINGS
    # =========================
    RENEWABLE_TYPES    = ["Offshore Wind", "Onshore Wind", "Solar PV", "Hydro", "Other Renewable"]
    DISPATCHABLE_TYPES = ["Gas", "CCS Gas", "Hydrogen", "Other Thermal"]
    BASELOAD_TYPES     = ["Nuclear", "Biomass", "CCS Biomass", "Waste"]
    STORAGE_TYPES      = ["Battery", "Long Duration Energy Storage"]
    INTERCON_TYPES     = ["Interconnectors"]

    TECH_GROUP_MAP = {}
    for t in RENEWABLE_TYPES:    TECH_GROUP_MAP[t] = "Renewables"
    for t in DISPATCHABLE_TYPES: TECH_GROUP_MAP[t] = "Dispatchable / Thermal"
    for t in BASELOAD_TYPES:     TECH_GROUP_MAP[t] = "Low Carbon Baseload"
    for t in STORAGE_TYPES:      TECH_GROUP_MAP[t] = "Storage"
    for t in INTERCON_TYPES:     TECH_GROUP_MAP[t] = "Interconnectors"

    GROUP_COLORS = {
        "Renewables":             "#a7f3d0",
        "Dispatchable / Thermal": "#fca5a5",
        "Low Carbon Baseload":    "#93c5fd",
        "Storage":                "#fde68a",
        "Interconnectors":        "#c4b5fd",
    }

    GROUP_ORDER = ["Renewables", "Low Carbon Baseload", "Storage", "Dispatchable / Thermal", "Interconnectors"]

    FES_PATHWAYS_2 = ["Holistic Transition", "Electric Engagement", "Hydrogen Evolution", "Falling Behind"]

    cap2 = capacity_tidy[capacity_tidy["Pathway"].isin(FES_PATHWAYS_2)].copy()
    gen2 = generation_tidy[generation_tidy["Pathway"].isin(FES_PATHWAYS_2)].copy()
    cap2 = cap2[cap2["Year"] >= 2025].copy()
    gen2 = gen2[gen2["Year"] >= 2025].copy()
    cap2["Group"] = cap2["Type"].map(TECH_GROUP_MAP).fillna("Other")
    gen2["Group"] = gen2["Type"].map(TECH_GROUP_MAP).fillna("Other")

    years2 = sorted(cap2["Year"].dropna().unique().tolist())

    # =========================
    # CONTROLS
    # =========================
    c1, c2 = st.columns([1.5, 0.8])
    with c1:
        selected_pathways2 = st.multiselect(
            "Pathways",
            FES_PATHWAYS_2,
            default=FES_PATHWAYS_2,
            key="tab2_pathways"
        )
    with c2:
        target_year2 = st.selectbox(
            "Select Year",
            years2,
            index=years2.index(2050) if 2050 in years2 else len(years2)-1,
            key="tab2_year"
        )

    if not selected_pathways2:
        st.warning("Select at least one pathway.")
        st.stop()

    # =========================
    # DATA PREP
    # =========================
    # Per-pathway stacked data for Section 3 (one area chart per pathway)
    cap_grp_by_pw = {}
    gen_grp_by_pw = {}
    for pw in selected_pathways2:
        cap_sel = cap2[cap2["Pathway"] == pw].copy()
        gen_sel = gen2[gen2["Pathway"] == pw].copy()
        cg = cap_sel.groupby(["Year", "Group"], as_index=False)["Capacity_MW"].sum()
        gg = gen_sel.groupby(["Year", "Group"], as_index=False)["Generation_TWh"].sum()
        gg["Gen_GW"] = gg["Generation_TWh"] * 1000 / 8760
        cap_grp_by_pw[pw] = cg
        gen_grp_by_pw[pw] = gg

    # Renewable share across all pathways over time
    renew_share_rows = []
    for pw in FES_PATHWAYS_2:
        pdata = cap2[cap2["Pathway"] == pw]
        for yr in years2:
            yr_data = pdata[pdata["Year"] == yr]
            total   = yr_data["Capacity_MW"].sum()
            renew   = yr_data[yr_data["Type"].isin(RENEWABLE_TYPES)]["Capacity_MW"].sum()
            share   = (renew / total * 100) if total > 0 else 0
            renew_share_rows.append({
                "Pathway": pw, "Year": yr,
                "Renewable_Share": share,
                "Renew_GW": renew / 1000,
                "Total_GW": total / 1000
            })
    renew_df = pd.DataFrame(renew_share_rows)

    snap2 = renew_df[(renew_df["Year"] == target_year2) & (renew_df["Pathway"].isin(selected_pathways2))]

    # Cross-pathway totals at target year — filtered to selected pathways
    cap_all = cap2[(cap2["Year"] == target_year2) & (cap2["Pathway"].isin(selected_pathways2))].groupby("Pathway")["Capacity_MW"].sum().reset_index()
    cap_all["Total_GW"] = cap_all["Capacity_MW"] / 1000

    gen_all = gen2[(gen2["Year"] == target_year2) & (gen2["Pathway"].isin(selected_pathways2))].groupby("Pathway")["Generation_TWh"].sum().reset_index()
    gen_all["Total_GW"] = gen_all["Generation_TWh"] * 1000 / 8760

    import plotly.graph_objects as go

    PATHWAY_COLORS_2 = {
        pw: DEMAND_COLORS[i % len(DEMAND_COLORS)]
        for i, pw in enumerate(FES_PATHWAYS_2)
    }

    # =========================
    # SECTION 1 — CROSS-PATHWAY SNAPSHOT
    # =========================
    st.markdown(
        """<div style='border-top:2px solid #3b4f63;margin:18px 0 4px 0;padding-top:12px;'>
            <span style='font-size:0.8rem;text-transform:uppercase;letter-spacing:0.12em;color:#a7f3d0;font-weight:700;'>
            📊 Cross-Pathway Snapshot — Selected Year
            </span>
            <span style='font-size:0.78rem;color:#94a3b8;margin-left:12px;'>How selected pathways evolve over time</span>
        </div>""",
        unsafe_allow_html=True)

    row1c1, row1c2 = st.columns(2)

    # --- LEFT: CAPACITY KPIs + CHART ---
    with row1c1:
        # Capacity KPIs
        if not cap_all.empty:
            max_cap = cap_all.loc[cap_all["Total_GW"].idxmax()]
            min_cap = cap_all.loc[cap_all["Total_GW"].idxmin()]
            cap_range = cap_all["Total_GW"].max() - cap_all["Total_GW"].min()
            k1, k2, k3 = st.columns(3)
            with k1:
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Highest Capacity (Selected Year)</div>
                        <div class="kpi-value">{max_cap['Total_GW']:.1f}<span class="kpi-unit"> GW</span></div>
                        <div class="chip-lilac">{max_cap['Pathway']}</div>
                    </div>""", unsafe_allow_html=True)
            with k2:
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Lowest Capacity (Selected Year)</div>
                        <div class="kpi-value">{min_cap['Total_GW']:.1f}<span class="kpi-unit"> GW</span></div>
                        <div class="chip-blue">{min_cap['Pathway']}</div>
                    </div>""", unsafe_allow_html=True)
            with k3:
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Capacity Spread (Selected Year)</div>
                        <div class="kpi-value">{cap_range:.1f}<span class="kpi-unit"> GW</span></div>
                    </div>""", unsafe_allow_html=True)

        st.markdown("<div style='margin-top:8px'></div>", unsafe_allow_html=True)
        st.markdown(
            """<div class="panel-card">
                <div class="panel-title">Total Installed Capacity Over Time</div>""",
            unsafe_allow_html=True)

        fig_cap2 = go.Figure()
        for pw in selected_pathways2:
            cg = cap_grp_by_pw[pw]
            total_by_year = cg.groupby("Year")["Capacity_MW"].sum().reset_index()
            total_by_year["Capacity_GW"] = total_by_year["Capacity_MW"] / 1000
            color = PATHWAY_COLORS_2[pw]
            fig_cap2.add_trace(go.Scatter(
                x=total_by_year["Year"], y=total_by_year["Capacity_GW"],
                mode="lines", name=pw,
                line=dict(color=color, width=2.5),
                hovertemplate="%{y:.1f} GW<extra>" + pw + "</extra>"
            ))
        fig_cap2.update_layout(
            height=360, yaxis_title="Total Installed Capacity (GW)", xaxis_title="Year",
            legend=dict(font=dict(size=9)), hovermode="x unified"
        )
        fig_cap2 = apply_dashboard_theme(fig_cap2)
        st.plotly_chart(fig_cap2, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    # --- RIGHT: GENERATION KPIs + CHART ---
    with row1c2:
        # Generation KPIs
        if not gen_all.empty:
            max_gen = gen_all.loc[gen_all["Total_GW"].idxmax()]
            min_gen = gen_all.loc[gen_all["Total_GW"].idxmin()]
            gen_range = gen_all["Total_GW"].max() - gen_all["Total_GW"].min()
            g1, g2, g3 = st.columns(3)
            with g1:
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Highest Generation (Selected Year)</div>
                        <div class="kpi-value">{max_gen['Total_GW']:.1f}<span class="kpi-unit"> GW</span></div>
                        <div class="chip-lilac">{max_gen['Pathway']}</div>
                    </div>""", unsafe_allow_html=True)
            with g2:
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Lowest Generation (Selected Year)</div>
                        <div class="kpi-value">{min_gen['Total_GW']:.1f}<span class="kpi-unit"> GW</span></div>
                        <div class="chip-blue">{min_gen['Pathway']}</div>
                    </div>""", unsafe_allow_html=True)
            with g3:
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Generation Spread (Selected Year)</div>
                        <div class="kpi-value">{gen_range:.1f}<span class="kpi-unit"> GW</span></div>
                    </div>""", unsafe_allow_html=True)

        st.markdown("<div style='margin-top:8px'></div>", unsafe_allow_html=True)
        st.markdown(
            """<div class="panel-card">
                <div class="panel-title">Total Generation Output Over Time</div>""",
            unsafe_allow_html=True)

        gen_view = st.radio(
            "View", ["Generation Output (GW)", "Renewable Share of Generation (%)"],
            horizontal=True, key="tab2_genview"
        )

        fig_gen2 = go.Figure()
        for pw in selected_pathways2:
            gg = gen_grp_by_pw[pw]
            color = PATHWAY_COLORS_2[pw]
            if gen_view == "Renewable Share of Generation (%)":
                total_by_year = gg.groupby("Year")["Gen_GW"].sum().reset_index()
                renew_by_year = gg[gg["Group"] == "Renewables"].groupby("Year")["Gen_GW"].sum().reset_index()
                merged = total_by_year.merge(renew_by_year, on="Year", suffixes=("_total", "_renew"))
                merged["Share"] = (merged["Gen_GW_renew"] / merged["Gen_GW_total"] * 100).fillna(0)
                fig_gen2.add_trace(go.Scatter(
                    x=merged["Year"], y=merged["Share"],
                    mode="lines", name=pw,
                    line=dict(color=color, width=2.5),
                    hovertemplate="%{y:.1f}%<extra>" + pw + "</extra>"
                ))
            else:
                total_by_year = gg.groupby("Year")["Gen_GW"].sum().reset_index()
                fig_gen2.add_trace(go.Scatter(
                    x=total_by_year["Year"], y=total_by_year["Gen_GW"],
                    mode="lines", name=pw,
                    line=dict(color=color, width=2.5),
                    hovertemplate="%{y:.1f} GW<extra>" + pw + "</extra>"
                ))

        y_label = "Renewable Share of Generation (%)" if gen_view == "Renewable Share of Generation (%)" else "Average Generation (GW)"
        fig_gen2.update_layout(
            height=360, yaxis_title=y_label, xaxis_title="Year",
            legend=dict(font=dict(size=9)), hovermode="x unified"
        )
        fig_gen2 = apply_dashboard_theme(fig_gen2)
        st.plotly_chart(fig_gen2, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    st.markdown(
        """<div style='border-top:2px solid #3b4f63;margin:18px 0 4px 0;padding-top:12px;'>
            <span style='font-size:0.8rem;text-transform:uppercase;letter-spacing:0.12em;color:#a7f3d0;font-weight:700;'>
            🌱 Renewable Share Comparison Across Pathways
            </span>
            <span style='font-size:0.78rem;color:#94a3b8;margin-left:12px;'>Compares renewable transition across pathways</span>
        </div>""",
        unsafe_allow_html=True)

    # Local KPIs — renewable share of capacity
    if not snap2.empty:
        best_rs  = snap2.loc[snap2["Renewable_Share"].idxmax()]
        worst_rs = snap2.loc[snap2["Renewable_Share"].idxmin()]
        rs_spread = snap2["Renewable_Share"].max() - snap2["Renewable_Share"].min()
        r1, r2, r3 = st.columns(3)
        with r1:
            st.markdown(
                f"""<div class="kpi-card">
                    <div class="kpi-label">Highest Renewable Share (Selected Year)</div>
                    <div class="kpi-value">{best_rs['Renewable_Share']:.1f}<span class="kpi-unit"> %</span></div>
                    <div class="chip-lilac">{best_rs['Pathway']}</div>
                    <div style="font-size:0.70rem;color:#94a3b8;margin-top:6px;">Highest renewable share of installed capacity</div>
                </div>""", unsafe_allow_html=True)
        with r2:
            st.markdown(
                f"""<div class="kpi-card">
                    <div class="kpi-label">Lowest Renewable Share (Selected Year)</div>
                    <div class="kpi-value">{worst_rs['Renewable_Share']:.1f}<span class="kpi-unit"> %</span></div>
                    <div class="chip-blue">{worst_rs['Pathway']}</div>
                    <div style="font-size:0.70rem;color:#94a3b8;margin-top:6px;">Lowest renewable share of installed capacity</div>
                </div>""", unsafe_allow_html=True)
        with r3:
            st.markdown(
                f"""<div class="kpi-card">
                    <div class="kpi-label">Renewable Share Spread (Selected Year)</div>
                    <div class="kpi-value">{rs_spread:.1f}<span class="kpi-unit"> %</span></div>
                    <div style="font-size:0.70rem;color:#94a3b8;margin-top:6px;">Percentage point spread across selected pathways</div>
                </div>""", unsafe_allow_html=True)

    st.markdown("<div style='margin-top:10px'></div>", unsafe_allow_html=True)

    row2c1, row2c2 = st.columns(2)

    with row2c1:
        st.markdown(
            """<div class="panel-card">
                <div class="panel-title">Renewable Share Over Time</div>""",
            unsafe_allow_html=True)

        fig_rs = go.Figure()
        rs_at_target = renew_df[renew_df["Year"] == target_year2]
        best_pw = rs_at_target.loc[rs_at_target["Renewable_Share"].idxmax(), "Pathway"] if not rs_at_target.empty else None

        for pw in selected_pathways2:
            pdata = renew_df[renew_df["Pathway"] == pw].sort_values("Year")
            color = DEMAND_COLORS[FES_PATHWAYS_2.index(pw) % len(DEMAND_COLORS)]
            fig_rs.add_trace(go.Scatter(
                x=pdata["Year"], y=pdata["Renewable_Share"],
                mode="lines", name=pw,
                line=dict(color=color, width=3 if pw == best_pw else 2),
                hovertemplate="%{y:.1f}%<extra>" + pw + "</extra>"
            ))

        if not rs_at_target.empty:
            lo = rs_at_target["Renewable_Share"].min()
            hi = rs_at_target["Renewable_Share"].max()
            fig_rs.add_annotation(
                x=target_year2, y=(lo + hi) / 2,
                text=f"{lo:.0f}–{hi:.0f}% at {target_year2}",
                showarrow=False,
                font=dict(color="#94a3b8", size=10),
                xanchor="right"
            )

        fig_rs.update_layout(
            height=380, yaxis_title="Renewable Share of Installed Capacity (%)", xaxis_title="Year",
            legend=dict(font=dict(size=9)), hovermode="x unified",
            yaxis=dict(range=[20, 80])
        )
        fig_rs = apply_dashboard_theme(fig_rs)
        st.plotly_chart(fig_rs, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with row2c2:
        st.markdown(
            f"""<div class="panel-card">
                <div class="panel-title">Renewable Share at Selected Year ({target_year2})</div>""",
            unsafe_allow_html=True)

        snap_all = renew_df[(renew_df["Year"] == target_year2) & (renew_df["Pathway"].isin(selected_pathways2))].sort_values("Renewable_Share", ascending=False)
        fig_snap = go.Figure(go.Bar(
            x=snap_all["Pathway"],
            y=snap_all["Renewable_Share"],
            marker_color=[DEMAND_COLORS[FES_PATHWAYS_2.index(p) % len(DEMAND_COLORS)] for p in snap_all["Pathway"]],
            text=snap_all["Renewable_Share"].apply(lambda v: f"{v:.1f}%"),
            textposition="outside",
            textfont=dict(color="#dbe4ee", size=11),
            hovertemplate="%{y:.1f}%<extra>%{x}</extra>"
        ))
        fig_snap.update_layout(
            height=380, yaxis_title="Renewable Share of Installed Capacity (%)",
            showlegend=False,
            yaxis=dict(range=[0, snap_all["Renewable_Share"].max() * 1.18])
        )
        fig_snap = apply_dashboard_theme(fig_snap)
        st.plotly_chart(fig_snap, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    # =========================
    # SECTION 3 — END-STATE COMPARISON
    # =========================
    st.markdown(
        f"""<div style='border-top:2px solid #3b4f63;margin:18px 0 4px 0;padding-top:12px;'>
            <span style='font-size:0.8rem;text-transform:uppercase;letter-spacing:0.12em;color:#a7f3d0;font-weight:700;'>
            ⚡ End-State Comparison ({target_year2})
            </span>
            <span style='font-size:0.78rem;color:#94a3b8;margin-left:12px;'>System scale and structure at the selected year</span>
        </div>""",
        unsafe_allow_html=True)

    # Local KPIs — 2 only
    if not cap_all.empty:
        e1, e2 = st.columns(2)
        with e1:
            st.markdown(
                f"""<div class="kpi-card">
                    <div class="kpi-label">Largest System at Selected Year</div>
                    <div class="kpi-value">{cap_all['Total_GW'].max():.1f}<span class="kpi-unit"> GW</span></div>
                    <div class="chip-lilac">{cap_all.loc[cap_all['Total_GW'].idxmax(), 'Pathway']}</div>
                    <div style="font-size:0.70rem;color:#94a3b8;margin-top:6px;">Largest total installed capacity at selected year</div>
                </div>""", unsafe_allow_html=True)
        with e2:
            st.markdown(
                f"""<div class="kpi-card">
                    <div class="kpi-label">System Size Spread at Selected Year</div>
                    <div class="kpi-value">{cap_all['Total_GW'].max() - cap_all['Total_GW'].min():.1f}<span class="kpi-unit"> GW</span></div>
                    <div style="font-size:0.70rem;color:#94a3b8;margin-top:6px;">Difference between largest and smallest selected pathway</div>
                </div>""", unsafe_allow_html=True)

    st.markdown("<div style='margin-top:10px'></div>", unsafe_allow_html=True)

    row3c1, row3c2 = st.columns(2)

    with row3c1:
        st.markdown(
            f"""<div class="panel-card">
                <div class="panel-title">Total Installed Capacity ({target_year2})</div>""",
            unsafe_allow_html=True)

        cap_bar_data = cap_all.sort_values("Total_GW", ascending=False)
        fig_capbar = go.Figure(go.Bar(
            x=cap_bar_data["Pathway"],
            y=cap_bar_data["Total_GW"],
            marker_color=[DEMAND_COLORS[FES_PATHWAYS_2.index(p) % len(DEMAND_COLORS)] for p in cap_bar_data["Pathway"]],
            text=cap_bar_data["Total_GW"].apply(lambda v: f"{v:.1f} GW"),
            textposition="outside",
            textfont=dict(color="#dbe4ee", size=11),
            hovertemplate="%{y:.1f} GW<extra>%{x}</extra>"
        ))
        fig_capbar.update_layout(
            height=360, yaxis_title="Total Installed Capacity (GW)",
            showlegend=False,
            yaxis=dict(range=[0, cap_bar_data["Total_GW"].max() * 1.18])
        )
        fig_capbar = apply_dashboard_theme(fig_capbar)
        st.plotly_chart(fig_capbar, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with row3c2:
        st.markdown(
            f"""<div class="panel-card">
                <div class="panel-title">Technology Mix ({target_year2})</div>""",
            unsafe_allow_html=True)

        mix_rows = []
        for pw in selected_pathways2:
            yr_data = cap2[(cap2["Pathway"] == pw) & (cap2["Year"] == target_year2)]
            for grp_name, grp_types in [
                ("Renewables", RENEWABLE_TYPES),
                ("Low Carbon Baseload", BASELOAD_TYPES),
                ("Storage", STORAGE_TYPES),
                ("Dispatchable / Thermal", DISPATCHABLE_TYPES),
                ("Interconnectors", INTERCON_TYPES)
            ]:
                val = yr_data[yr_data["Type"].isin(grp_types)]["Capacity_MW"].sum() / 1000
                mix_rows.append({"Pathway": pw, "Group": grp_name, "Capacity_GW": val})
        mix_df = pd.DataFrame(mix_rows)

        fig_mix = go.Figure()
        for grp in GROUP_ORDER:
            gdata = mix_df[mix_df["Group"] == grp]
            fig_mix.add_trace(go.Bar(
                x=gdata["Pathway"], y=gdata["Capacity_GW"],
                name=grp,
                marker_color=GROUP_COLORS.get(grp, "#cbd5e1"),
                hovertemplate="%{y:.1f} GW<extra>" + grp + "</extra>"
            ))
        fig_mix.update_layout(
            barmode="stack", height=360,
            yaxis_title="Installed Capacity (GW)",
            legend=dict(font=dict(size=9))
        )
        fig_mix = apply_dashboard_theme(fig_mix)
        st.plotly_chart(fig_mix, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

