"""
Core forecasting + market-share model for the Vyndaqel competitor app.

Kept deliberately UI-free so it can be unit-tested or reused.
"""
from __future__ import annotations

import numpy as np
import pandas as pd


# ------------------------------------------------------------------
# DATA LOADING
# ------------------------------------------------------------------
def load_history(file, date_col: str = "Periode", value_col: str = "Effectifs") -> pd.DataFrame:
    """
    Read the uploaded Excel and return a clean Prophet-ready frame: columns ds, y.

    Accepts 'Periode' or 'Période' for the date column.
    """
    raw = pd.read_excel(file)
    raw.columns = [str(c).strip() for c in raw.columns]

    # resolve date column (tolerate accent / casing)
    dcol = _resolve_col(raw, [date_col, "Période", "Periode", "Date", "ds"])
    vcol = _resolve_col(raw, [value_col, "Effectifs", "y", "Value"])
    if dcol is None or vcol is None:
        raise ValueError(
            f"Could not find date/value columns. Found: {list(raw.columns)}. "
            "Expected something like 'Période' and 'Effectifs'."
        )

    df = raw[[dcol, vcol]].copy()
    df.columns = ["ds", "y"]
    df["ds"] = pd.to_datetime(df["ds"])
    df["y"] = pd.to_numeric(df["y"], errors="coerce")
    df = df.dropna().sort_values("ds").reset_index(drop=True)
    return df


def _resolve_col(df: pd.DataFrame, candidates) -> str | None:
    lower = {c.lower(): c for c in df.columns}
    for cand in candidates:
        if cand.lower() in lower:
            return lower[cand.lower()]
    return None


# ------------------------------------------------------------------
# FORECAST (Prophet)
# ------------------------------------------------------------------
def run_forecast(
    df_prophet: pd.DataFrame,
    horizon_months: int,
    yearly_seasonality: bool = True,
    changepoint_prior_scale: float = 0.05,
) -> pd.DataFrame:
    """Fit Prophet and return the future-only forecast frame (ds, yhat, lower, upper)."""
    from prophet import Prophet
    m = Prophet(
        yearly_seasonality=yearly_seasonality,
        weekly_seasonality=False,
        daily_seasonality=False,
        changepoint_prior_scale=changepoint_prior_scale,
    )
    m.fit(df_prophet)
    future = m.make_future_dataframe(periods=horizon_months, freq="MS")
    forecast = m.predict(future)

    future_only = forecast[forecast["ds"] > df_prophet["ds"].max()].copy()
    future_only = future_only[["ds", "yhat", "yhat_lower", "yhat_upper"]].reset_index(drop=True)
    # patient counts can't be negative
    for c in ["yhat", "yhat_lower", "yhat_upper"]:
        future_only[c] = future_only[c].clip(lower=0)
    return future_only


def backtest_accuracy(
    df_prophet: pd.DataFrame,
    holdout_months: int = 6,
    yearly_seasonality: bool = True,
    changepoint_prior_scale: float = 0.05,
) -> dict:
    """Train on all but the last `holdout_months`, score on the holdout."""
    if len(df_prophet) <= holdout_months + 3:
        return {"MAE": np.nan, "RMSE": np.nan, "MAPE (%)": np.nan, "Accuracy (%)": np.nan}

    from prophet import Prophet
    train = df_prophet.iloc[:-holdout_months]
    test = df_prophet.iloc[-holdout_months:]

    m = Prophet(
        yearly_seasonality=yearly_seasonality,
        weekly_seasonality=False,
        daily_seasonality=False,
        changepoint_prior_scale=changepoint_prior_scale,
    )
    m.fit(train)
    future = m.make_future_dataframe(periods=holdout_months, freq="MS")
    pred = m.predict(future).set_index("ds")["yhat"]

    y_true = test.set_index("ds")["y"]
    y_pred = pred.reindex(y_true.index)

    err = y_true - y_pred
    mae = float(np.mean(np.abs(err)))
    rmse = float(np.sqrt(np.mean(err ** 2)))
    nonzero = y_true != 0
    mape = float(np.mean(np.abs(err[nonzero] / y_true[nonzero])) * 100) if nonzero.any() else np.nan
    accuracy = 100 - mape if not np.isnan(mape) else np.nan
    return {
        "MAE": round(mae, 2),
        "RMSE": round(rmse, 2),
        "MAPE (%)": round(mape, 2),
        "Accuracy (%)": round(accuracy, 2),
    }


# ------------------------------------------------------------------
# S-CURVE
# ------------------------------------------------------------------
def compute_scurve(
    n_periods,
    max_share,
    k,
    t0_ratio,
    start_date,
    dates,
    initial_share=0.0,
    pre_launch_ramp=3,
):
    """Logistic adoption curve with optional back-shift and pre-launch ramp."""
    t0 = t0_ratio * n_periods

    if initial_share is not None and initial_share > 0:
        ratio = max_share / initial_share - 1
        t_shift = t0 - (1 / k) * np.log(ratio) if ratio > 0 else 0
    else:
        t_shift = 0

    t = np.arange(n_periods) + t_shift
    market_share = max_share / (1 + np.exp(-k * (t - t0)))

    if start_date is not None:
        cutoff = pd.Timestamp(start_date)
        for idx, date in enumerate(dates):
            months_before = (cutoff - date) / pd.Timedelta(days=30)
            if pre_launch_ramp and months_before > pre_launch_ramp:
                market_share[idx] = 0.0
            elif pre_launch_ramp == 0 and months_before > 0:
                market_share[idx] = 0.0
            elif months_before > 0:
                ramp_factor = 1 - (months_before / pre_launch_ramp)
                market_share[idx] *= max(ramp_factor, 0.0)
    return market_share


# ------------------------------------------------------------------
# FULL MODEL
# ------------------------------------------------------------------
def run_model(future_only: pd.DataFrame, treatments: list[dict], host: str = "Vyndaqel"):
    """
    Apply S-curves + generalized cannibalization to the base forecast.

    `host` is the reference product (Vyndaqel) whose remaining share scales yhat.
    Cannibalization can target ANY treatment name OR the host.
    Returns (future_only, summary_dict). future_only is mutated in place too.
    """
    fo = future_only.copy()
    n_periods = len(fo)
    names = [t["name"] for t in treatments]

    # 1) S-curve per treatment
    for treat in treatments:
        col = f"share_{treat['name']}"
        fo[col] = compute_scurve(
            n_periods=n_periods,
            max_share=treat["max_share"],
            k=treat["k"],
            t0_ratio=treat["t0_ratio"],
            start_date=treat.get("start_date") or None,
            dates=fo["ds"],
            initial_share=treat.get("initial_share", 0.0),
            pre_launch_ramp=treat.get("pre_launch_ramp", 3),
        )

    # 2) cannibalization: build impact on host + impact on each competitor
    impact_host = pd.Series(0.0, index=fo.index)
    impact_on = {name: pd.Series(0.0, index=fo.index) for name in names}

    for treat in treatments:
        col = f"share_{treat['name']}"
        cannib = treat.get("cannibalization")
        if not cannib:  # None or empty -> 100% from host
            impact_host += fo[col]
        else:
            for target, weight in cannib.items():
                if target == host:
                    impact_host += fo[col] * weight
                elif target in impact_on:
                    impact_on[target] += fo[col] * weight
                # unknown targets are ignored

    fo["impact_on_host"] = impact_host.clip(upper=0.99)
    fo[f"share_{host}"] = (1 - fo["impact_on_host"]).clip(lower=0.01)

    # 3) subtract competitor-on-competitor cannibalization
    for name in names:
        col = f"share_{name}"
        fo[col] = (fo[col] - impact_on[name]).clip(lower=0.0)
        fo[f"impact_on_{name}"] = impact_on[name]

    # 4) apply host remaining share to the base forecast
    share_host = fo[f"share_{host}"]
    fo["yhat_adjusted"] = fo["yhat"] * share_host
    fo["yhat_lower_adjusted"] = fo["yhat_lower"] * share_host
    fo["yhat_upper_adjusted"] = fo["yhat_upper"] * share_host

    # 5) summary
    total_base = float(fo["yhat"].sum())
    total_adjusted = float(fo["yhat_adjusted"].sum())
    total_loss = total_base - total_adjusted
    pct_loss = (total_loss / total_base * 100) if total_base else 0.0

    per_competitor = []
    for treat in treatments:
        col = f"share_{treat['name']}"
        cannib = treat.get("cannibalization")
        split = (
            ", ".join(f"{k}: {v*100:.0f}%" for k, v in cannib.items())
            if cannib else f"100% from {host}"
        )
        per_competitor.append({
            "Treatment": treat["name"],
            "Avg share %": round(float(fo[col].mean()) * 100, 1),
            "Patients taken": round(float((fo["yhat"] * fo[col]).sum())),
            "Cannibalization split": split,
        })

    summary = {
        "total_base": total_base,
        "total_adjusted": total_adjusted,
        "total_loss": total_loss,
        "pct_loss": pct_loss,
        "per_competitor": per_competitor,
        "host": host,
    }
    return fo, summary
