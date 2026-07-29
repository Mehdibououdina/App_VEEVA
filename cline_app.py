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
# EXTRA DIM_MEDECIN COLUMNS (optional, user-selectable in the UI)
#   key   = column name in Snowflake (upper case)
#   value = column name used in the output (lower case)
# ---------------------------------------------------------------------------
EXTRA_COLUMNS = [
    "SPEC_VEE_PRIM",
    "TITRE",
    "NOM_ETB_PRINC",
    "CP_ETB_PRINC",
    "VILLE_ETB_PRINC",
    "UGA_ETB_PRINC",
    "CD_ETB_PARENT_PRINC_VEE",
]

# Base columns always present in the output
BASE_MATCHED_COLS = [
    "csv_nom_brut", "csv_email", "match_type", "match_score_%",
    "sf_nom", "sf_prenom", "sf_email", "cd_med_vee", "cd_rpps",
]
BASE_UNMATCHED_COLS = [
    "csv_nom_brut", "csv_email", "match_score_%",
    "sf_nom", "sf_prenom", "sf_email",
]


# ---------------------------------------------------------------------------
# HELPER: Enrich the matching results with extra DIM_MEDECIN columns
# ---------------------------------------------------------------------------

def enrich_results(df_resultats: pd.DataFrame, df_sf: pd.DataFrame) -> pd.DataFrame:
    """
    Adds the extra DIM_MEDECIN columns (EXTRA_COLUMNS) next to each matched
    doctor, by joining the matching results back on CD_MED_VEE.
    Columns that are not available in the loaded Snowflake data are skipped.
    """
    df_res = df_resultats.copy()

    df_lookup = df_sf.copy()
    df_lookup.columns = df_lookup.columns.str.lower()
    if "cd_med_vee" not in df_lookup.columns:
        return df_res

    available = [c.lower() for c in EXTRA_COLUMNS if c.lower() in df_lookup.columns]
    if not available:
        return df_res

    df_lookup = df_lookup[["cd_med_vee"] + available].copy()
    df_lookup["cd_med_vee"] = df_lookup["cd_med_vee"].astype(str)
    df_lookup = df_lookup.drop_duplicates(subset="cd_med_vee")
    df_lookup = df_lookup.rename(columns={"cd_med_vee": "_join_key"})

    # Drop clashing placeholder columns produced by matcher() (e.g. nom_etb_princ)
    df_res = df_res.drop(columns=[c for c in available if c in df_res.columns])

    df_res["_join_key"] = df_res["cd_med_vee"].astype(str)
    df_res = df_res.merge(df_lookup, on="_join_key", how="left")
    df_res = df_res.drop(columns=["_join_key"])
    for col in available:
        df_res[col] = df_res[col].fillna("")

    return df_res


def get_available_extra_columns(df: pd.DataFrame) -> list:
    """Returns the EXTRA_COLUMNS (original upper-case names) present in df."""
    return [c for c in EXTRA_COLUMNS if c.lower() in df.columns]


# ---------------------------------------------------------------------------
# REVERSE LOOKUP  (CD_MED_VEE  ->  doctor details)
# Fully independent from the matching section above.
# CD_MED_VEE is unique, so a simple left join is enough - no fuzzy matching.
# ---------------------------------------------------------------------------

# The two unique identifiers usable as input for the reverse lookup
#   CD_MED_VEE     -> nouveaux identifiants  (ex: V4TZ00001H8RQAJ)
#   CD_MED_LEGACY  -> anciens identifiants   (ex: 001Ty00000AiH7xIAF)
ID_COLUMNS = ["CD_MED_VEE", "CD_MED_LEGACY"]

# Candidate output columns for the reverse lookup, in display order
REVERSE_COLUMNS = (
    ["NOM", "PRENOM", "CD_MED_VEE", "CD_MED_LEGACY", "CD_RPPS", COL_EMAIL_1, COL_EMAIL_2]
    + EXTRA_COLUMNS
)


def detect_id_type(ids: pd.Series) -> str:
    """
    Guesses the identifier type from the values themselves:
      - new VEEVA ids start with 'V'      (ex: V4TZ00001H8RQAJ)
      - legacy ids start with '00'        (ex: 001Ty00000AiH7xIAF)
    Falls back to CD_MED_VEE when undecided.
    """
    sample = ids.dropna().astype(str).str.strip()
    sample = sample[sample != ""].head(50)
    if sample.empty:
        return "CD_MED_VEE"
    n_legacy = sample.str.startswith("00").sum()
    n_new = sample.str.upper().str.startswith("V").sum()
    return "CD_MED_LEGACY" if n_legacy > n_new else "CD_MED_VEE"



def read_id_file(path: str) -> pd.DataFrame:
    """Reads a CSV/Excel file containing CD_MED_VEE identifiers."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xls", ".xlsm"):
        return pd.read_excel(path, dtype=str)
    # CSV: try to auto-detect the separator, fall back to ';'
    try:
        return pd.read_csv(path, dtype=str, sep=None, engine="python")
    except Exception:
        return pd.read_csv(path, dtype=str, sep=";")


def normalize_ids(series: pd.Series) -> pd.Series:
    """Normalises CD_MED_VEE values (strip, remove trailing '.0' from Excel floats)."""
    return (
        series.astype(str)
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
    )


def reverse_lookup(
    df_sf: pd.DataFrame,
    ids: pd.Series,
    output_cols: list,
    id_type: str = "CD_MED_VEE",
) -> pd.DataFrame:
    """
    For each provided identifier (CD_MED_VEE or CD_MED_LEGACY, both unique),
    returns the requested DIM_MEDECIN columns.
    IDs that are not found are kept with empty values and flagged via 'trouve',
    so the output always has the same rows (and order) as the input list.
    """
    key = id_type.lower()

    df_lookup = df_sf.copy()
    df_lookup.columns = df_lookup.columns.str.lower()

    ids_clean = normalize_ids(ids)
    df_in = pd.DataFrame({key: ids_clean.values})

    if key not in df_lookup.columns:
        df_in["trouve"] = False
        return df_in

    # Never duplicate the key column in the output
    cols = [c.lower() for c in output_cols
            if c.lower() in df_lookup.columns and c.lower() != key]
    df_lookup = df_lookup[[key] + cols].copy()
    df_lookup[key] = normalize_ids(df_lookup[key])
    # Both IDs are unique, but guard against duplicated rows in the source anyway
    df_lookup = df_lookup.drop_duplicates(subset=key)

    df_out = df_in.merge(df_lookup, on=key, how="left", indicator=True)
    df_out["trouve"] = df_out["_merge"] == "both"
    df_out = df_out.drop(columns=["_merge"])
    for c in cols:
        df_out[c] = df_out[c].fillna("")

    return df_out[[key, "trouve"] + cols]



def build_lookup_excel(df_result: pd.DataFrame) -> bytes:
    """Builds an in-memory Excel file for the reverse lookup results."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_result[df_result["trouve"]].to_excel(writer, sheet_name="Trouves", index=False)
        df_result[~df_result["trouve"]].to_excel(writer, sheet_name="Non-Trouves", index=False)
    buffer.seek(0)
    return buffer.getvalue()



# ---------------------------------------------------------------------------
# HELPER: Build the Excel bytes from matching results
# ---------------------------------------------------------------------------

def build_excel(df_resultats: pd.DataFrame, extra_cols: list | None = None) -> bytes:
    """
    Takes the full matching DataFrame and returns an in-memory Excel file (bytes)
    with two sheets:
      - "Matched": doctors above the matching threshold (best candidate per doctor)
      - "Non-Matched": doctors below the threshold

    `extra_cols` is the list of additional DIM_MEDECIN columns (upper-case names)
    selected by the user; they are appended after the base columns.
    """
    extra_cols = extra_cols or []
    extra_lower = [c.lower() for c in extra_cols if c.lower() in df_resultats.columns]

    df_best = df_resultats[df_resultats["rang_candidat"] == 1].copy()
    df_matched = df_best[df_best["au_dessus_seuil"]].sort_values("match_score_%", ascending=False)
    df_unmatched = df_best[~df_best["au_dessus_seuil"]].sort_values("match_score_%", ascending=False)

    # Columns to include in each sheet
    matched_cols = BASE_MATCHED_COLS + extra_lower
    unmatched_cols = BASE_UNMATCHED_COLS + extra_lower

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
    extra = ", ".join(EXTRA_COLUMNS)

    # Preferred query: everything, including the legacy id
    try:
        return load_data_snowflake_sso(f"""
            SELECT NOM, PRENOM, CD_MED_VEE, CD_MED_LEGACY, CD_RPPS,
                   {COL_EMAIL_1}, {COL_EMAIL_2},
                   {extra}
            FROM AZ_FR_PROD.CRM_PH.DIM_MEDECIN
        """)
    except Exception:
        pass

    # Fallback 0: everything except the legacy id
    try:
        return load_data_snowflake_sso(f"""
            SELECT NOM, PRENOM, CD_MED_VEE, CD_RPPS,
                   {COL_EMAIL_1}, {COL_EMAIL_2},
                   {extra}
            FROM AZ_FR_PROD.CRM_PH.DIM_MEDECIN
        """)
    except Exception:
        pass

    # Fallback 1: extra columns exist but email columns don't
    try:
        return load_data_snowflake_sso(
            f"SELECT NOM, PRENOM, CD_MED_VEE, CD_RPPS, {extra} "
            "FROM AZ_FR_PROD.CRM_PH.DIM_MEDECIN"
        )
    except Exception:
        pass


    # Fallback 2: email columns exist but extra columns don't
    try:
        return load_data_snowflake_sso(
            f"SELECT NOM, PRENOM, CD_MED_VEE, CD_RPPS, {COL_EMAIL_1}, {COL_EMAIL_2} "
            "FROM AZ_FR_PROD.CRM_PH.DIM_MEDECIN"
        )
    except Exception:
        pass

    # Fallback 3: base columns only
    return load_data_snowflake_sso(
        "SELECT NOM, PRENOM, CD_MED_VEE, CD_RPPS FROM AZ_FR_PROD.CRM_PH.DIM_MEDECIN"
    )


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

    # --- Visual warning about the expected file structure ---
    st.markdown(
        """
        <div style="
            display: flex;
            align-items: center;
            gap: 0.75rem;
            margin: 1.0rem 0 1.0rem 0;
            padding: 0.9rem 1.1rem;
            background: linear-gradient(135deg, rgba(255,176,32,0.18), rgba(255,90,122,0.12));
            border: 1px solid rgba(255,190,80,0.45);
            border-left: 5px solid #ffb020;
            border-radius: 14px;
            box-shadow: 0 10px 30px rgba(0,0,0,0.25);
        ">
          <div style="font-size: 1.6rem; line-height: 1;">&#9888;&#65039;</div>
          <div style="color: #ffffff; font-size: 1.0rem; font-weight: 600; line-height: 1.45;">
            Pour le bon fonctionnement de l'application, assurez-vous de ne garder que les colonnes
            contenant <span style="color:#ffd479;">nom / pr&eacute;nom</span> et
            <span style="color:#ffd479;">email</span>.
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

            # Add the extra DIM_MEDECIN columns next to each doctor
            df_resultats = enrich_results(df_resultats, df_sf)

            # Keep the results in session so changing the column selection
            # does not require a new matching run
            st.session_state["df_resultats"] = df_resultats
            st.session_state["total_medecins"] = len(medecins)
            st.session_state["saved_path"] = None

            # Cleanup temp file
            try:
                os.remove(temp_path)
            except OSError:
                pass

        # --- Results (persisted across reruns) ---
        if "df_resultats" in st.session_state:
            df_resultats = st.session_state["df_resultats"]
            available_extra = get_available_extra_columns(df_resultats)

            # --- Column selection menu ---
            selected_extra = st.multiselect(
                "Additional columns to include",
                options=available_extra,
                default=available_extra,
                help="Choose which DIM_MEDECIN columns to show next to each doctor.",
            )

            # Build Excel with the selected columns
            excel_bytes = build_excel(df_resultats, selected_extra)

            # Save to disk (timestamped) once per matching run
            output_dir = os.path.dirname(os.path.abspath(__file__))
            if not st.session_state.get("saved_path"):
                st.session_state["saved_path"] = save_excel_to_disk(excel_bytes, output_dir)
            saved_path = st.session_state["saved_path"]
            st.success(f"Results saved to: {saved_path}")

            # --- Display results ---
            df_best = df_resultats[df_resultats["rang_candidat"] == 1].copy()
            df_matched = df_best[df_best["au_dessus_seuil"]].sort_values("match_score_%", ascending=False)
            df_unmatched = df_best[~df_best["au_dessus_seuil"]].sort_values("match_score_%", ascending=False)

            extra_lower = [c.lower() for c in selected_extra if c.lower() in df_resultats.columns]
            matched_cols = BASE_MATCHED_COLS + extra_lower
            unmatched_cols = BASE_UNMATCHED_COLS + extra_lower

            # Statistics
            total = st.session_state.get("total_medecins", len(medecins))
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
                        df_matched[matched_cols].reset_index(drop=True),
                        use_container_width=True,
                        height=400,
                    )
            with tab2:
                if df_unmatched.empty:
                    st.success("All doctors were matched.")
                else:
                    st.dataframe(
                        df_unmatched[unmatched_cols].reset_index(drop=True),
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

    # =======================================================================
    # SECTION 2 - REVERSE LOOKUP : CD_MED_VEE -> doctor details
    # Independent from the matching section above (own state keys, own widgets)
    # =======================================================================
    render_reverse_section()


def render_reverse_section():
    """
    Separate section: the user uploads a file containing CD_MED_VEE identifiers
    and gets back all the requested DIM_MEDECIN information for each of them.
    Since CD_MED_VEE is unique, this is a direct lookup (no fuzzy matching).
    """
    st.markdown("<div style='height: 2.5rem;'></div>", unsafe_allow_html=True)
    st.markdown(
        """
        <hr style="border: none; height: 1px;
                   background: linear-gradient(90deg, transparent, rgba(130,210,255,0.45), transparent);
                   margin-bottom: 1.4rem;">
        <div style="
            padding: 1.0rem 1.2rem;
            background: linear-gradient(135deg, rgba(46,230,166,0.14), rgba(75,182,255,0.10));
            border: 1px solid rgba(120,235,200,0.35);
            border-left: 5px solid #2ee6a6;
            border-radius: 16px;
            box-shadow: 0 10px 30px rgba(0,0,0,0.25);
        ">
          <div style="font-size: 1.45rem; font-weight: 800; color: rgba(245,250,255,0.95);">
            &#128260; Recherche inverse &mdash; ID VEEVA &rarr; informations
          </div>
          <div style="font-size: 0.98rem; color: rgba(245,250,255,0.78); margin-top: 0.25rem;">
            Importez un fichier contenant une colonne d'identifiants
            (<span style="color:#8ff0cd;">CD_MED_VEE</span> ou
            <span style="color:#8ff0cd;">CD_MED_LEGACY</span>)
            et r&eacute;cup&eacute;rez le nom, le pr&eacute;nom et toutes les autres informations associ&eacute;es.
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # --- Which identifier type is being uploaded? (choice made before upload) ---
    id_type = st.radio(
        "Type d'identifiant fourni",
        options=ID_COLUMNS,
        index=0,
        horizontal=True,
        key="rev_id_type",
        format_func=lambda c: (
            "CD_MED_VEE  \u2014  nouveaux ID (ex: V4TZ00001H8RQAJ)"
            if c == "CD_MED_VEE"
            else "CD_MED_LEGACY  \u2014  anciens ID (ex: 001Ty00000AiH7xIAF)"
        ),
        help="Les deux identifiants sont uniques : la recherche est directe.",
    )

    rev_file = st.file_uploader(
        f"Importer une liste d'ID ({id_type})",
        type=["csv", "xlsx", "xls", "xlsm"],
        key="rev_uploader",
        help="Formats support\u00e9s : CSV, Excel (.xlsx/.xls/.xlsm)",
    )


    if rev_file is None:
        return

    # Save to a temp file so pandas can read it
    temp_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_temp_uploads")
    os.makedirs(temp_dir, exist_ok=True)
    rev_path = os.path.join(temp_dir, f"rev_{rev_file.name}")
    with open(rev_path, "wb") as f:
        f.write(rev_file.getbuffer())

    try:
        df_ids = read_id_file(rev_path)
    except Exception as e:
        st.error(f"Impossible de lire le fichier : {e}")
        return

    if df_ids.empty or len(df_ids.columns) == 0:
        st.error("Le fichier est vide.")
        return

    st.success(f"Fichier import\u00e9 : {rev_file.name}  \u2014  {len(df_ids)} lignes")

    # --- Which column holds the identifiers ? (auto-detected, user can change) ---
    cols = list(df_ids.columns)
    known_names = {
        "CD_MED_VEE": ("cd_med_vee", "id_veeva", "veeva_id", "cdmedvee"),
        "CD_MED_LEGACY": ("cd_med_legacy", "id_legacy", "legacy_id", "ancien_id", "cdmedlegacy"),
    }
    guess = next(
        (c for c in cols if str(c).strip().lower().replace(" ", "_") in known_names[id_type]),
        cols[0],
    )
    id_col = st.selectbox(
        f"Colonne contenant les {id_type}",
        options=cols,
        index=cols.index(guess),
        key="rev_id_col",
    )

    # --- Sanity check: do the values look like the selected identifier type? ---
    detected = detect_id_type(df_ids[id_col])
    if detected != id_type:
        st.warning(
            f"Les valeurs de la colonne \u00ab {id_col} \u00bb ressemblent plut\u00f4t "
            f"\u00e0 des **{detected}**. V\u00e9rifiez le type d'identifiant s\u00e9lectionn\u00e9 ci-dessus."
        )


    # --- Which columns to return ? ---
    selected_cols = st.multiselect(
        "Informations \u00e0 r\u00e9cup\u00e9rer",
        options=REVERSE_COLUMNS,
        default=REVERSE_COLUMNS,
        key="rev_out_cols",
        help="Choisissez les colonnes DIM_MEDECIN \u00e0 ajouter \u00e0 c\u00f4t\u00e9 de chaque ID VEEVA.",
    )

    if st.button("Lancer la recherche inverse", type="primary", key="rev_run"):
        df_sf = load_snowflake_data()   # cached, same data as the matching section
        if id_type.lower() not in [c.lower() for c in df_sf.columns]:
            st.error(
                f"La colonne {id_type} n'est pas disponible dans DIM_MEDECIN "
                "(ou n'a pas pu \u00eatre charg\u00e9e)."
            )
        else:
            with st.spinner("Recherche en cours..."):
                df_rev = reverse_lookup(df_sf, df_ids[id_col], selected_cols, id_type)
            st.session_state["rev_result"] = df_rev
            st.session_state["rev_key"] = id_type.lower()

    if "rev_result" not in st.session_state:
        return

    df_rev = st.session_state["rev_result"]
    rev_key = st.session_state.get("rev_key", "cd_med_vee")

    n_found = int(df_rev["trouve"].sum())
    n_missing = len(df_rev) - n_found

    c1, c2, c3 = st.columns(3)
    c1.metric("ID fournis", len(df_rev))
    c2.metric("Trouv\u00e9s", n_found)
    c3.metric("Non trouv\u00e9s", n_missing)

    t1, t2 = st.tabs(["Trouv\u00e9s", "Non trouv\u00e9s"])
    with t1:
        df_ok = df_rev[df_rev["trouve"]].drop(columns=["trouve"]).reset_index(drop=True)
        if df_ok.empty:
            st.warning("Aucun ID VEEVA trouv\u00e9 dans DIM_MEDECIN.")
        else:
            st.dataframe(df_ok, use_container_width=True, height=400)
    with t2:
        df_ko = df_rev[~df_rev["trouve"]][[rev_key]].reset_index(drop=True)
        if df_ko.empty:
            st.success("Tous les ID ont \u00e9t\u00e9 trouv\u00e9s.")

        else:
            st.dataframe(df_ko, use_container_width=True, height=400)

    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    st.download_button(
        label="T\u00e9l\u00e9charger le r\u00e9sultat (Excel)",
        data=build_lookup_excel(df_rev),
        file_name=f"veeva_id_lookup_{timestamp}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="rev_download",
    )


if __name__ == "__main__":
    main()


