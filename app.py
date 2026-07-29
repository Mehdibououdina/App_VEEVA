"""
VYNDAQEL Competitor Impact Forecaster
A sleek, no-code Streamlit app: upload history, set competitor scenarios, forecast.

Run:  streamlit run app.py
"""
from __future__ import annotations

import io

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from model import load_history, run_forecast, backtest_accuracy, run_model

HOST = "Vyndaqel"

# ------------------------------------------------------------------
# PAGE CONFIG + THEME
# ------------------------------------------------------------------
st.set_page_config(
    page_title="Vyndaqel Forecaster",
    page_icon="▲",
    layout="wide",
    initial_sidebar_state="expanded",
)


PALETTE = ["fuchsia", "mediumseagreen", "red", "gold", "#00d4ff", "#ff8c42", "#b06cff"]

DEFAULT_TREATMENTS = [
    {"name": "Beyonttra", "max_share": 0.33, "k": 0.40, "t0_ratio": 0.45,
     "start_date": "2026-09-01", "initial_share": 0.0025, "pre_launch_ramp": 0,
     "cannibalization": ""},
    {"name": "AMVUTTRA", "max_share": 0.05, "k": 0.50, "t0_ratio": 0.20,
     "start_date": "2027-01-01", "initial_share": 0.0, "pre_launch_ramp": 0,
     "cannibalization": ""},
    {"name": "Generique", "max_share": 0.16, "k": 0.90, "t0_ratio": 0.15,
     "start_date": "2026-11-01", "initial_share": 0.01, "pre_launch_ramp": 2,
     "cannibalization": "Vyndaqel:0.90, Beyonttra:0.10"},
    {"name": "Extension AMM Generique", "max_share": 0.65, "k": 0.80, "t0_ratio": 0.65,
     "start_date": "2028-01-01", "initial_share": 0.01, "pre_launch_ramp": 4,
     "cannibalization": "Vyndaqel:0.90, Beyonttra:0.10"},
]


def _style(fig, ytitle):
    fig.update_layout(
        template="plotly_dark",
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color="#e8eaf0"),
        margin=dict(l=10, r=10, t=10, b=10),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0),
        height=430,
    )
    fig.update_xaxes(gridcolor="#1f2430", zeroline=False)
    fig.update_yaxes(gridcolor="#1f2430", zeroline=False, title=ytitle)


def build_excel(fo, metrics, treatments) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        fo.to_excel(writer, sheet_name="Forecast", index=False)
        pd.DataFrame([metrics]).to_excel(writer, sheet_name="Accuracy", index=False)
        share_cols = ["ds", f"share_{HOST}"] + [f"share_{t['name']}" for t in treatments]
        fo[share_cols].to_excel(writer, sheet_name="Market Shares", index=False)
    buf.seek(0)
    return buf.getvalue()


def parse_cannib(text: str) -> dict | None:
    """'Vyndaqel:0.9, Beyonttra:0.1' -> {'Vyndaqel':0.9,'Beyonttra':0.1}; '' -> None."""
    text = (text or "").strip()
    if not text:
        return None
    out = {}
    for part in text.split(","):
        if ":" not in part:
            continue
        name, w = part.split(":", 1)
        try:
            out[name.strip()] = float(w)
        except ValueError:
            continue
    return out or None


def cannib_to_text(c) -> str:
    if not c:
        return ""
    return ", ".join(f"{k}:{v}" for k, v in c.items())


# ------------------------------------------------------------------
# HEADER
# ------------------------------------------------------------------
st.markdown('<div class="app-title">Vyndaqel Competitor Impact Forecaster</div>', unsafe_allow_html=True)
st.markdown('<div class="app-sub">Upload patient history, model competitor entry, project the impact.</div>',
            unsafe_allow_html=True)
st.markdown("<hr>", unsafe_allow_html=True)

# ------------------------------------------------------------------
# SIDEBAR : INPUTS
# ------------------------------------------------------------------
with st.sidebar:
    st.subheader("1 · Data")
    upload = st.file_uploader("Historic Excel (Periode, Effectifs)", type=["xlsx", "xls"])

    st.subheader("2 · Forecast")
    horizon = st.number_input("Horizon (months)", 6, 120, 36, step=6)
    holdout = st.number_input("Backtest holdout (months)", 3, 24, 6, step=1)
    yearly = st.checkbox("Yearly seasonality", value=True)
    cps = st.slider("Trend flexibility", 0.01, 0.50, 0.05, 0.01,
                    help="Prophet changepoint_prior_scale. Higher = trend bends more.")

    st.subheader("3 · Options")
    show_warn = st.checkbox("Warn if shares exceed 100%", value=True)

# ------------------------------------------------------------------
# TREATMENTS EDITOR
# ------------------------------------------------------------------
st.subheader("Competitor scenarios")
st.caption(
    "Edit, add or remove competitors. `initial_share`/`max_share` are fractions (0.33 = 33%). "
    "Cannibalization: who each competitor takes share FROM, e.g. `Vyndaqel:0.9, Beyonttra:0.1`. "
    "Leave blank to take 100% from Vyndaqel."
)

if "treat_df" not in st.session_state:
    st.session_state.treat_df = pd.DataFrame(DEFAULT_TREATMENTS)

edited = st.data_editor(
    st.session_state.treat_df,
    num_rows="dynamic",
    use_container_width=True,
    column_config={
        "name": st.column_config.TextColumn("Name", width="medium"),
        "max_share": st.column_config.NumberColumn("Max share", min_value=0.0, max_value=1.0, step=0.01, format="%.4f"),
        "k": st.column_config.NumberColumn("Speed k", min_value=0.05, max_value=2.0, step=0.05, format="%.2f"),
        "t0_ratio": st.column_config.NumberColumn("Inflection ratio", min_value=0.0, max_value=1.0, step=0.05, format="%.2f"),
        "start_date": st.column_config.TextColumn("Launch (YYYY-MM-DD)"),
        "initial_share": st.column_config.NumberColumn("Initial share", min_value=0.0, max_value=1.0, step=0.001, format="%.4f"),
        "pre_launch_ramp": st.column_config.NumberColumn("Ramp (months)", min_value=0, max_value=24, step=1),
        "cannibalization": st.column_config.TextColumn("Takes from (name:weight, ...)", width="large"),
    },
    key="editor",
)
st.session_state.treat_df = edited

run = st.button("Run forecast", type="primary", use_container_width=True)

# ------------------------------------------------------------------
# RUN
# ------------------------------------------------------------------
def build_treatments(df: pd.DataFrame) -> list[dict]:
    treats = []
    for i, (_, r) in enumerate(df.iterrows()):
        name = str(r["name"]).strip()
        if not name or name.lower() == "nan":
            continue
        treats.append({
            "name": name,
            "max_share": float(r["max_share"]),
            "k": float(r["k"]),
            "t0_ratio": float(r["t0_ratio"]),
            "start_date": (str(r["start_date"]).strip() or None) if pd.notna(r["start_date"]) else None,
            "initial_share": float(r["initial_share"]) if pd.notna(r["initial_share"]) else 0.0,
            "pre_launch_ramp": int(r["pre_launch_ramp"]) if pd.notna(r["pre_launch_ramp"]) else 3,
            "cannibalization": parse_cannib(str(r["cannibalization"]) if pd.notna(r["cannibalization"]) else ""),
            "color": PALETTE[i % len(PALETTE)],
        })
    return treats


if run:
    if upload is None:
        st.error("Please upload the historic Excel file first.")
        st.stop()

    try:
        df_prophet = load_history(upload)
    except Exception as e:
        st.error(f"Could not read the file: {e}")
        st.stop()

    if len(df_prophet) < 12:
        st.warning("Less than 12 months of history — Prophet may be unreliable.")

    with st.spinner("Fitting Prophet and projecting competitors..."):
        treatments = build_treatments(st.session_state.treat_df)
        future_only = run_forecast(df_prophet, int(horizon), yearly, float(cps))
        metrics = backtest_accuracy(df_prophet, int(holdout), yearly, float(cps))
        fo, summary = run_model(future_only, treatments, host=HOST)

    st.session_state.update(
        dict(df_prophet=df_prophet, fo=fo, summary=summary, metrics=metrics, treatments=treatments)
    )

# ------------------------------------------------------------------
# RESULTS
# ------------------------------------------------------------------
if "fo" in st.session_state:
    df_prophet = st.session_state.df_prophet
    fo = st.session_state.fo
    summary = st.session_state.summary
    metrics = st.session_state.metrics
    treatments = st.session_state.treatments

    st.markdown("<hr>", unsafe_allow_html=True)

    # metric cards
    c1, c2, c3, c4 = st.columns(4)
    cards = [
        ("Base forecast", f"{summary['total_base']:,.0f}"),
        ("After competitors", f"{summary['total_adjusted']:,.0f}"),
        ("Patients lost", f"{summary['total_loss']:,.0f}"),
        ("Overall impact", f"-{summary['pct_loss']:.1f}%"),
    ]
    for col, (label, val) in zip([c1, c2, c3, c4], cards):
        col.markdown(f'<div class="metric-card"><div class="label">{label}</div>'
                     f'<div class="value">{val}</div></div>', unsafe_allow_html=True)

    if show_warn:
        comp_sum = sum(fo[f"share_{t['name']}"] for t in treatments)
        max_total = float((comp_sum + fo[f"share_{HOST}"]).max() * 100)
        if max_total > 101:
            st.warning(f"Combined shares peak at {max_total:.0f}% (>100%). "
                       "Consider lowering max_share values or adjusting cannibalization.")

    # ---- chart 1: effectifs ----
    st.markdown("### Effectifs")
    fig1 = go.Figure()
    fig1.add_trace(go.Scatter(x=df_prophet["ds"], y=df_prophet["y"], name="Actual",
                              line=dict(color="#e8eaf0", width=2)))
    fig1.add_trace(go.Scatter(x=fo["ds"], y=fo["yhat"], name="Forecast (no competitor)",
                              line=dict(color="#6c8cff", width=2, dash="dash")))
    fig1.add_trace(go.Scatter(x=fo["ds"], y=fo["yhat_upper"], line=dict(width=0),
                              showlegend=False, hoverinfo="skip"))
    fig1.add_trace(go.Scatter(x=fo["ds"], y=fo["yhat_lower"], fill="tonexty",
                              fillcolor="rgba(108,140,255,0.12)", line=dict(width=0),
                              showlegend=False, hoverinfo="skip"))
    fig1.add_trace(go.Scatter(x=fo["ds"], y=fo["yhat_adjusted"], name="Vyndaqel (after competitors)",
                              line=dict(color="#b06cff", width=3)))
    _style(fig1, "Effectifs")
    st.plotly_chart(fig1, use_container_width=True)

    # ---- chart 2: market shares ----
    st.markdown("### Market shares")
    fig2 = go.Figure()
    for t in treatments:
        fig2.add_trace(go.Scatter(x=fo["ds"], y=fo[f"share_{t['name']}"] * 100,
                                  name=t["name"], line=dict(color=t["color"], width=2.5)))
    fig2.add_trace(go.Scatter(x=fo["ds"], y=fo[f"share_{HOST}"] * 100, name=HOST,
                              line=dict(color="#6c8cff", width=3)))
    fig2.add_hline(y=50, line=dict(color="#8a92a6", dash="dash", width=1))
    _style(fig2, "Market share (%)")
    fig2.update_yaxes(range=[0, 105])
    st.plotly_chart(fig2, use_container_width=True)

    # ---- tables ----
    cL, cR = st.columns([3, 2])
    with cL:
        st.markdown("### Per-competitor impact")
        st.dataframe(pd.DataFrame(summary["per_competitor"]), use_container_width=True, hide_index=True)
    with cR:
        st.markdown("### Backtest accuracy")
        st.dataframe(pd.DataFrame([metrics]), use_container_width=True, hide_index=True)

    # ---- export ----
    st.markdown("### Export")
    xlsx = build_excel(fo, metrics, treatments)
    st.download_button("Download Excel report", data=xlsx,
                       file_name="VYNDAQ_Results.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
else:
    st.info("Upload a file, review the competitor scenarios, then press **Run forecast**.")
