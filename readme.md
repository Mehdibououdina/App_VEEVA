# Vyndaqel Competitor Impact Forecaster

A no-code Streamlit app for your BI manager. Upload patient history, model competitor
launches, and project Vyndaqel's adjusted patient volume.

## Files
- `app.py` — the Streamlit UI
- `model.py` — forecasting + S-curve + cannibalization logic (no UI, testable)
- `requirements.txt` — dependencies
- `sample_history.xlsx` — example input (columns: `Période`, `Effectifs`)

## Install & run
```bash
pip install -r requirements.txt
streamlit run app.py
```
Then open the URL it prints (usually http://localhost:8501).

> Prophet needs a C++ build toolchain. On a clean machine:
> `pip install prophet` usually works; if it fails, install via conda
> (`conda install -c conda-forge prophet`).

## How to use
1. **Upload** the history Excel (one sheet, columns `Période` and `Effectifs`, monthly).
2. **Set the forecast** horizon, backtest holdout, seasonality and trend flexibility in the sidebar.
3. **Edit competitor scenarios** in the table. Add/remove rows freely.
   - `max_share`, `initial_share` are fractions: `0.33` = 33%.
   - `k` = adoption speed, `t0_ratio` = inflection point (0–1 of the horizon).
   - `start_date` = launch date `YYYY-MM-DD`; `pre_launch_ramp` = smooth ramp months (0 = hard launch).
   - **Takes from** (cannibalization): `Name:weight, Name:weight`. Can target **any**
     treatment in the list or `Vyndaqel`. Blank = takes 100% from Vyndaqel.
     Example: `Vyndaqel:0.9, Beyonttra:0.1`.
4. **Run forecast.** Review the metric cards, two charts, impact table and accuracy.
5. **Download** the Excel report (Forecast / Accuracy / Market Shares sheets).

## Model notes
- Forecast: Prophet (monthly, `freq="MS"`), negatives clipped to 0.
- Accuracy: backtest on the last *holdout* months (train/predict/compare).
- Each competitor follows a logistic S-curve; `initial_share` back-shifts the curve.
- Vyndaqel's remaining share = `1 − sum(impacts on Vyndaqel)` (floored at 1%),
  then multiplies the base forecast.
- Shares are **not** force-normalized to 100%; the app warns if the combined total exceeds 100%.
- Default cannibalization weights use the **code values (0.90 / 0.10)**, not the
  inline comments in the original script (60/40), which were inconsistent.



