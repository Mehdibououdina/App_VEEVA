"""
Streamlit wrapper around VEEVA_app.py matching logic.

This file imports all functions from VEEVA_app.py (unchanged) and provides:
  - A Streamlit UI to upload a doctor list (CSV / Excel / PDF)
  - Runs the matching against Snowflake
  - Outputs an Excel file with two sheets: "Matched" and "Non-Matched"
  - The Excel file is timestamped so a new file is created on every run
  - The user can download the result directly from the browser
"""

import os
import sys
import io
import datetime

# Fix Windows console encoding for Unicode characters used in VEEVA_app.py print statements
if sys.stdout.encoding != 'utf-8':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
if sys.stderr.encoding != 'utf-8':
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

import pandas as pd
import streamlit as st

# ---------------------------------------------------------------------------
# Import everything we need from VEEVA_app (without modifying it)
# ---------------------------------------------------------------------------
from VEEVA_app import (
    load_data_snowflake_sso,
    parser_fichier,
    matcher,
    COL_EMAIL_1,
    COL_EMAIL_2,
    SCORE_MIN,
)

# ---------------------------------------------------------------------------
# HELPER: Build the Excel bytes from matching results
# ---------------------------------------------------------------------------

def build_excel(df_resultats: pd.DataFrame) -> bytes:
    """
    Takes the full matching DataFrame and returns an in-memory Excel file (bytes)
    with two sheets:
      - "Matched": doctors above the matching threshold (best candidate per doctor)
      - "Non-Matched": doctors below the threshold
    """
    df_best = df_resultats[df_resultats["rang_candidat"] == 1].copy()
    df_matched = df_best[df_best["au_dessus_seuil"]].sort_values("match_score_%", ascending=False)
    df_unmatched = df_best[~df_best["au_dessus_seuil"]].sort_values("match_score_%", ascending=False)

    # Columns to include in each sheet
    matched_cols = [
        "csv_nom_brut", "csv_email", "match_type", "match_score_%",
        "sf_nom", "sf_prenom", "sf_email", "cd_med_vee", "cd_rpps"
    ]
    unmatched_cols = [
        "csv_nom_brut", "csv_email", "match_score_%",
        "sf_nom", "sf_prenom", "sf_email"
    ]

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_matched[matched_cols].to_excel(writer, sheet_name="Matched", index=False)
        df_unmatched[unmatched_cols].to_excel(writer, sheet_name="Non-Matched", index=False)
    buffer.seek(0)
    return buffer.getvalue()


def save_excel_to_disk(excel_bytes: bytes, output_dir: str) -> str:
    """
    Saves the Excel bytes to disk with a timestamped filename.
    Returns the full path of the saved file.
    """
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"matching_results_{timestamp}.xlsx"
    filepath = os.path.join(output_dir, filename)
    with open(filepath, "wb") as f:
        f.write(excel_bytes)
    return filepath


# ---------------------------------------------------------------------------
# SNOWFLAKE DATA LOADING (cached so we don't reconnect on every rerun)
# ---------------------------------------------------------------------------

@st.cache_data(show_spinner="Connecting to Snowflake and loading DIM_MEDECIN...")
def load_snowflake_data() -> pd.DataFrame:
    """Load the Snowflake medecin table (cached across reruns)."""
    query = f"""
        SELECT NOM, PRENOM, CD_MED_VEE, CD_RPPS,
               {COL_EMAIL_1}, {COL_EMAIL_2}
        FROM AZ_FR_PROD.CRM_PH.DIM_MEDECIN
    """
    try:
        df_sf = load_data_snowflake_sso(query)
    except Exception:
        # Fallback if email columns don't exist
        df_sf = load_data_snowflake_sso(
            "SELECT NOM, PRENOM, CD_MED_VEE, CD_RPPS FROM AZ_FR_PROD.CRM_PH.DIM_MEDECIN"
        )
    return df_sf


# ---------------------------------------------------------------------------
# STREAMLIT APP
# ---------------------------------------------------------------------------

def main():
    st.set_page_config(page_title="VEEVA Doctor Matching", page_icon=None, layout="wide")

    # --- Futurist / sleek theme (CSS) ---
    st.markdown(
        """
        <style>
          :root {
            /* Lighter, cleaner blue base */
            --bg0: #07182a;
            --bg1: #0a2340;
            --card: rgba(12, 36, 62, 0.62);
            --stroke: rgba(130, 210, 255, 0.20);
            --text: rgba(245, 250, 255, 0.94);
            --muted: rgba(245, 250, 255, 0.74);
            --blue: #4bb6ff;
            --blue2:#2f86ff;
            --good: #2ee6a6;
            --bad:  #ff5a7a;
          }

          /* App background */
          .stApp {
            background: radial-gradient(1200px 700px at 15% 10%, rgba(75,182,255,0.24), transparent 55%),
                        radial-gradient(900px 600px at 80% 20%, rgba(47,134,255,0.20), transparent 60%),
                        linear-gradient(180deg, var(--bg0), var(--bg1));
            color: var(--text);
          }

          /* Default text */
          html, body, [class*="css"], .stMarkdown, .stText, .stCaption {
            font-family: ui-sans-serif, system-ui, -apple-system, Segoe UI, Roboto, Inter, Arial, "Noto Sans", "Liberation Sans", sans-serif;
          }

          /* Headings */
          h1, h2, h3 {
            letter-spacing: 0.4px;
          }

          /* Cards / containers */
          [data-testid="stVerticalBlock"] > [data-testid="stVerticalBlock"] {
            gap: 0.75rem;
          }

          div[data-testid="stFileUploader"],
          div[data-testid="stMetric"],
          div[data-testid="stDataFrame"],
          div[data-testid="stDownloadButton"],
          div[data-testid="stAlert"] {
            background: var(--card);
            border: 1px solid var(--stroke);
            border-radius: 16px;
            box-shadow: 0 10px 30px rgba(0,0,0,0.25);
          }

          /* Buttons */
          .stButton > button, .stDownloadButton > button {
            background: linear-gradient(135deg, var(--blue), var(--blue2));
            border: 1px solid rgba(255,255,255,0.12);
            border-radius: 14px;
            color: white;
            padding: 0.6rem 1rem;
            font-weight: 600;
          }

          /* File uploader label → white */
          div[data-testid="stFileUploader"] > label,
          div[data-testid="stFileUploader"] > label * {
            color: white !important;
          }
          /* File uploader: make text dark inside the white dropzone/button */
          div[data-testid="stFileUploader"] section * {
            color: rgba(10, 20, 34, 0.85) !important;
          }
          div[data-testid="stFileUploader"] section {
            background: rgba(255, 255, 255, 0.92) !important;
            border: 1px solid rgba(110, 190, 255, 0.35) !important;
            border-radius: 14px !important;
          }
          div[data-testid="stFileUploader"] section:hover {
            border-color: rgba(75, 182, 255, 0.55) !important;
          }
          div[data-testid="stFileUploader"] button {
            background: rgba(255, 255, 255, 0.95) !important;
            color: rgba(10, 20, 34, 0.88) !important;
            border: 1px solid rgba(10, 20, 34, 0.15) !important;
            border-radius: 12px !important;
            font-weight: 600 !important;
          }
          div[data-testid="stFileUploader"] button:hover {
            background: rgba(255, 255, 255, 0.98) !important;
          }
          .stButton > button:hover, .stDownloadButton > button:hover {
            filter: brightness(1.05);
            border-color: rgba(110,190,255,0.35);
          }

          /* Input labels */
          label, .stMarkdown p { color: var(--muted); }

          /* Alert / success / info / warning messages text → white */
          div[data-testid="stAlert"] p,
          div[data-testid="stAlert"] span,
          div[data-testid="stAlert"] div,
          .stAlert p, .stAlert span, .stAlert div {
            color: white !important;
          }

          /* Metric labels and values → white */
          div[data-testid="stMetric"] label,
          div[data-testid="stMetric"] div,
          div[data-testid="stMetric"] p,
          div[data-testid="stMetric"] span,
          [data-testid="stMetricLabel"],
          [data-testid="stMetricValue"],
          [data-testid="stMetricDelta"] {
            color: white !important;
          }

          /* Spinner text */
          .stSpinner > div { color: white !important; }

          /* General small text, captions */
          .stCaption, small, .stText { color: white !important; }

          /* Tabs */
          button[data-baseweb="tab"] {
            color: var(--muted) !important;
          }
          button[data-baseweb="tab"][aria-selected="true"] {
            color: var(--text) !important;
          }

          /* Dataframe */
          .stDataFrame {
            border-radius: 16px;
            overflow: hidden;
          }

          /* Hide Streamlit footer/menu for a cleaner look */
          MainMenu { visibility: hidden; }
          footer { visibility: hidden; }
        </style>
        """,
        unsafe_allow_html=True,
    )

    # --- Header with logo (blended) ---
    header_left, header_right = st.columns([0.10, 0.90], vertical_alignment="center")
    with header_left:
        # Smaller logo + subtle blend so it matches the background.
        st.image("image.png", width=56)
        st.markdown(
            """
            <style>
              /* Slightly blend/soften the logo */
              [data-testid="stImage"] img {
                opacity: 0.88;
                filter: saturate(0.92) brightness(0.98) contrast(0.98);
              }
            </style>
            """,
            unsafe_allow_html=True,
        )
    with header_right:
        st.markdown(
            """
            <div style="padding-top: 0.2rem;">
              <div style="font-size: 2.0rem; font-weight: 800; color: rgba(245,250,255,0.94);">
                VEEVA Doctor Matching
              </div>
              <div style="font-size: 1.0rem; color: rgba(245,250,255,0.72);">
                Upload a doctor list and match it against Snowflake DIM_MEDECIN. Export results to Excel.
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # --- File upload ---
    uploaded_file = st.file_uploader(
        "Upload your doctor list",
        type=["csv", "xlsx", "xls", "xlsm", "pdf"],
        help="Supported formats: CSV, Excel (.xlsx/.xls/.xlsm), PDF"
    )

    if uploaded_file is not None:
        # Save uploaded file to a temp location so parsers can read it
        temp_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_temp_uploads")
        os.makedirs(temp_dir, exist_ok=True)
        temp_path = os.path.join(temp_dir, uploaded_file.name)
        with open(temp_path, "wb") as f:
            f.write(uploaded_file.getbuffer())

        st.success(f"File uploaded: {uploaded_file.name}")

        # --- Parse the uploaded file ---
        with st.spinner("Parsing the uploaded file..."):
            medecins = parser_fichier(temp_path)
        st.info(f"{len(medecins)} doctors parsed from the file.")

        # --- Run matching ---
        if st.button("Run matching", type="primary"):
            # Load Snowflake data
            df_sf = load_snowflake_data()
            st.info(f"{len(df_sf):,} doctors loaded from Snowflake.")

            # Perform matching
            with st.spinner("Matching in progress... This may take a moment."):
                df_resultats = matcher(df_sf, medecins)

            # Build Excel
            excel_bytes = build_excel(df_resultats)

            # Save to disk (timestamped)
            output_dir = os.path.dirname(os.path.abspath(__file__))
            saved_path = save_excel_to_disk(excel_bytes, output_dir)
            st.success(f"Results saved to: {saved_path}")

            # --- Display results ---
            df_best = df_resultats[df_resultats["rang_candidat"] == 1].copy()
            df_matched = df_best[df_best["au_dessus_seuil"]].sort_values("match_score_%", ascending=False)
            df_unmatched = df_best[~df_best["au_dessus_seuil"]].sort_values("match_score_%", ascending=False)

            # Statistics
            total = len(medecins)
            n_matched = len(df_matched)
            n_unmatched = len(df_unmatched)

            col1, col2, col3 = st.columns(3)
            col1.metric("Total Doctors", total)
            col2.metric("Matched", n_matched)
            col3.metric("Non-Matched", n_unmatched)

            # Tabs for matched / non-matched
            tab1, tab2 = st.tabs(["Matched", "Non-Matched"])
            with tab1:
                if df_matched.empty:
                    st.warning("No matches found.")
                else:
                    st.dataframe(
                        df_matched[[
                            "csv_nom_brut", "csv_email", "match_type", "match_score_%",
                            "sf_nom", "sf_prenom", "sf_email", "cd_med_vee", "cd_rpps"
                        ]].reset_index(drop=True),
                        use_container_width=True,
                        height=400,
                    )
            with tab2:
                if df_unmatched.empty:
                    st.success("All doctors were matched.")
                else:
                    st.dataframe(
                        df_unmatched[[
                            "csv_nom_brut", "csv_email", "match_score_%",
                            "sf_nom", "sf_prenom", "sf_email"
                        ]].reset_index(drop=True),
                        use_container_width=True,
                        height=400,
                    )

            # Download button
            st.download_button(
                label="Download Excel report",
                data=excel_bytes,
                file_name=os.path.basename(saved_path),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

            # Cleanup temp file
            try:
                os.remove(temp_path)
            except OSError:
                pass


if __name__ == "__main__":
    main()
