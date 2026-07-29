import os
import re
import unicodedata
import numpy as np
import pandas as pd
import pdfplumber
import snowflake.connector
from collections import defaultdict
from tkinter import Tk, filedialog
from sqlalchemy import text
from rapidfuzz import fuzz
from rapidfuzz.process import cdist
from dotenv import load_dotenv

# ============================================================================
# CONFIGURATION (reprise depuis ident_med.py)
# ============================================================================

load_dotenv(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), ".env"))

USER              = "mehdi.bououdina@bayer.com"
SNOWFLAKE_ACCOUNT = "bayer_cphcdp_prod.eu-central-1"
DATABASE          = "AZ_FR_PROD"
ROLE              = "AZ_PROD_LCR_EMEA_KJCRV"
WAREHOUSE         = "AZ_FR_WH_XS"

# ============================================================================
# PARAMÈTRES DE MATCHING
# ============================================================================

# Répertoire de travail (utilisé comme dossier de départ du sélecteur de fichier)
WORKDIR         = os.path.dirname(os.path.abspath(__file__))
SCORE_MIN       = 90          # Seuil de correspondance minimum (%)
TOP_N           = 3           # Nombre de meilleurs candidats retournés par médecin
OUTPUT_CSV      = os.path.join(os.path.dirname(os.path.abspath(__file__)), "resultats_matching.csv")
OUTPUT_NON_MATCHES = os.path.join(os.path.dirname(os.path.abspath(__file__)), "non_matches.csv")

# Colonnes email dans DIM_MEDECIN (laisser None si absentes)
COL_EMAIL_1     = "OPT_TYPE_EMAIL"
COL_EMAIL_2     = "OPT_TYPE_NL"

# ============================================================================
# CONNEXION SNOWFLAKE
# ============================================================================

def connecter_snowflake():
    ctx = snowflake.connector.connect(
        user=USER,
        account=SNOWFLAKE_ACCOUNT,
        authenticator="externalbrowser",
        role=ROLE,
        warehouse=WAREHOUSE,
        database=DATABASE,
        client_session_keep_alive=True
    )
    print("Connexion Snowflake SSO etablie avec succes")
    return ctx


def load_data_snowflake_sso(req: str) -> pd.DataFrame:
    ctx = snowflake.connector.connect(
        user=USER,
        account=SNOWFLAKE_ACCOUNT,
        authenticator="externalbrowser",
        role=ROLE,
        warehouse=WAREHOUSE,
        database=DATABASE,
        client_session_keep_alive=True
    )

    cur = ctx.cursor()
    try:
        cur.execute(req)
        df = pd.DataFrame(cur.fetchall(), columns=[desc[0] for desc in cur.description])
    finally:
        cur.close()
        ctx.close()

    return df

# ============================================================================
# NORMALISATION DES NOMS
# ============================================================================

def normaliser(texte: str) -> str:
    """Minuscules, suppression des accents et caractères spéciaux."""
    if not isinstance(texte, str):
        return ""
    texte = texte.strip().lower()
    # Suppression des accents (NFD decompose les accents, encode ASCII ignore)
    texte = unicodedata.normalize("NFD", texte)
    texte = texte.encode("ascii", "ignore").decode("ascii")
    # Suppression des tirets et apostrophes (remplacement par espace)
    texte = re.sub(r"[-'']", " ", texte)
    # Suppression des caractères non alphabétiques sauf espaces
    texte = re.sub(r"[^a-z ]", "", texte)
    # Réduction des espaces multiples
    return re.sub(r"\\s+", " ", texte).strip()

def score_match(ref: str, nom_sf: str, prenom_sf: str) -> float:
    """
    Calcule le meilleur score de similarité entre un nom de référence (CSV)
    et un enregistrement Snowflake (nom + prenom), dans les deux ordres.
    Utilise token_sort_ratio pour être insensible à l'ordre des mots.
    """
    sf_np = normaliser(f"{nom_sf} {prenom_sf}")   # Nom Prenom
    sf_pn = normaliser(f"{prenom_sf} {nom_sf}")   # Prenom Nom
    ref_n = normaliser(ref)

    score = max(
        fuzz.token_sort_ratio(ref_n, sf_np),
        fuzz.token_sort_ratio(ref_n, sf_pn),
        fuzz.partial_ratio(ref_n, sf_np),
        fuzz.partial_ratio(ref_n, sf_pn),
    )
    return score

# ============================================================================
# SÉLECTION DU FICHIER D'ENTRÉE
# ============================================================================

def choisir_fichier() -> str:
    """
    Ouvre une boîte de dialogue pour sélectionner un fichier CSV, Excel ou PDF.
    Retourne le chemin absolu sélectionné.
    """
    root = Tk()
    root.withdraw()          # cache la fenêtre principale
    root.attributes("-topmost", True)
    path = filedialog.askopenfilename(
        title="Sélectionner la liste des médecins",
        initialdir=WORKDIR,
        filetypes=[
            ("Fichiers supportés", "*.csv *.xlsx *.xls *.xlsm *.pdf"),
            ("CSV",   "*.csv"),
            ("Excel", "*.xlsx *.xls *.xlsm"),
            ("PDF",   "*.pdf"),
            ("Tous",  "*.*"),
        ],
    )
    root.destroy()
    if not path:
        raise SystemExit("Aucun fichier sélectionné. Arrêt.")
    return path


# ============================================================================
# PARSING DU FICHIER CSV
# ============================================================================

def parser_csv(path: str) -> list[dict]:
    """
    Parse list_med.csv dont le format est :
      {numéro}.\\t{Nom Prenom} - {email}   (tiret optionnel)
    Retourne une liste de dicts avec 'ligne_originale', 'nom_brut', 'email'.
    """
    medecins = []
    with open(path, encoding="utf-8", errors="replace") as f:
        for ligne in f:
            ligne = ligne.strip()
            if not ligne:
                continue
            # Supprime le numéro en début de ligne (ex: "14.\\t" ou "14. ")
            ligne_sans_num = re.sub(r"^\\d+[.\\)]\\s*", "", ligne)

            # Extraction de l'email
            email_match = re.search(r"[\\w.+%-]+@[\\w.-]+\\.[a-z]{2,}", ligne_sans_num, re.IGNORECASE)
            email = email_match.group(0) if email_match else ""

            # Extraction du nom : tout ce qui précède " - " ou l'email
            if " - " in ligne_sans_num:
                nom_brut = ligne_sans_num.split(" - ")[0].strip()
            elif email:
                nom_brut = ligne_sans_num[:email_match.start()].strip()
            else:
                nom_brut = ligne_sans_num.strip()

            if nom_brut:
                medecins.append({
                    "ligne_originale": ligne,
                    "nom_brut": nom_brut,
                    "email": email,
                })
    return medecins


def parser_excel(path: str) -> list[dict]:
    """
    Charge un fichier Excel.
    Détection automatique des colonnes :
      - Cherche des colonnes dont le nom contient "nom", "prénom"/"prenom", "email", "mail"
      - Si non trouvé : traite la 1ère colonne comme nom brut ligne par ligne
        (même logique que parser_csv)
    """
    df = pd.read_excel(path, dtype=str).fillna("")
    df.columns = df.columns.str.strip()
    cols_lower = {c.lower(): c for c in df.columns}

    col_nom    = next((cols_lower[k] for k in cols_lower if "nom"    in k and "pr" not in k), None)
    col_prenom = next((cols_lower[k] for k in cols_lower if any(p in k for p in ("prénom", "prenom", "firstname", "first"))), None)
    col_email  = next((cols_lower[k] for k in cols_lower if any(p in k for p in ("email", "mail", "courriel"))), None)

    medecins = []
    for _, row in df.iterrows():
        if col_nom and col_prenom:
            nom_brut = f"{row[col_nom]} {row[col_prenom]}".strip()
        elif col_nom:
            nom_brut = row[col_nom].strip()
        else:
            # Fallback : 1ère colonne, même parsing texte que parser_csv
            raw = str(row.iloc[0]).strip()
            raw = re.sub(r"^\\d+[.)\\s]+", "", raw)
            email_m = re.search(r"[\\w.+%-]+@[\\w.-]+\\.[a-z]{2,}", raw, re.IGNORECASE)
            email   = email_m.group(0) if email_m else ""
            nom_brut = raw.split(" - ")[0].strip() if " - " in raw else (
                       raw[:email_m.start()].strip() if email_m else raw)
            if nom_brut:
                medecins.append({"ligne_originale": raw, "nom_brut": nom_brut, "email": email})
            continue

        email = row[col_email].strip() if col_email else ""
        # Extraire email depuis le champ nom_brut si aucune colonne dédiée
        if not email:
            em = re.search(r"[\\w.+%-]+@[\\w.-]+\\.[a-z]{2,}", nom_brut, re.IGNORECASE)
            if em:
                email    = em.group(0)
                nom_brut = nom_brut[:em.start()].strip()

        if nom_brut:
            medecins.append({"ligne_originale": nom_brut, "nom_brut": nom_brut, "email": email})
    return medecins


def parser_pdf(path: str) -> list[dict]:
    """
    Extrait les médecins depuis un PDF.
      - découpage ligne par ligne
      - extraction d'un email si présent
      - extraction du nom avant " - " ou avant l'email
      - retourne une liste de dicts avec 'ligne_originale', 'nom_brut', 'email'

    Cette méthode est pensée pour des PDFs texte.
    """
    medecins = []

    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            texte = page.extract_text()
            if not texte:
                continue

            for ligne in texte.splitlines():
                ligne = ligne.strip()
                if not ligne:
                    continue

                # Supprime le numéro en début de ligne (ex: "14.\\t" ou "14. ")
                ligne_sans_num = re.sub(r"^\\d+[.\\)]\\s*", "", ligne)

                # Extraction de l'email
                email_match = re.search(
                    r"[\\w.+%-]+@[\\w.-]+\\.[a-z]{2,}",
                    ligne_sans_num,
                    re.IGNORECASE
                )
                email = email_match.group(0) if email_match else ""

                # Extraction du nom : tout ce qui précède " - " ou l'email
                if " - " in ligne_sans_num:
                    nom_brut = ligne_sans_num.split(" - ")[0].strip()
                elif email:
                    nom_brut = ligne_sans_num[:email_match.start()].strip()
                else:
                    nom_brut = ligne_sans_num.strip()

                # Petit nettoyage des séparateurs fréquents dans les PDFs
                nom_brut = re.sub(r"\\s+[|•]\\s+", " ", nom_brut).strip()

                if nom_brut:
                    medecins.append({
                        "ligne_originale": ligne,
                        "nom_brut": nom_brut,
                        "email": email,
                    })

    return medecins


def parser_fichier(path: str) -> list[dict]:
    """Délègue vers parser_csv, parser_excel ou parser_pdf selon l'extension."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xls", ".xlsm"):
        return parser_excel(path)
    if ext == ".pdf":
        return parser_pdf(path)
    return parser_csv(path)

# MATCHING PRINCIPAL
# ============================================================================

def _build_block_index(df_sf: pd.DataFrame) -> defaultdict:
    """
    Index inversé multi-niveaux :
      - préfixe 2 lettres  → filet large
      - préfixe 3 lettres  → filet principal
      - token complet      → correspondance exacte de mot
    Construit sur _full_np ; couvre _full_pn (mêmes tokens).
    """
    index = defaultdict(set)
    for pos, full in enumerate(df_sf["_full_np"]):
        for token in full.split():
            if len(token) >= 2:
                index[token[:2]].add(pos)
            if len(token) >= 3:
                index[token[:3]].add(pos)
            index[token].add(pos)   # token entier
    return index


def _candidats_bloques(query_norm: str, index: defaultdict, max_cands: int = 10000) -> list[int]:
    """
    Retourne les positions candidates triées par pertinence :
      1. Intersection  (records matchant TOUS les tokens) — priorité maximale,
         toujours inclus entièrement (pas de cap aléatoire).
      2. Complément union (records matchant AU MOINS UN token), triés par
         nombre de tokens matchés décroissant — jam de coupure aléatoire.
      3. Fallback 1ère lettre si vide.
    """
    tokens = query_norm.split()
    if not tokens:
        return []

    # Ensemble de candidats par token (préfixe-2, préfixe-3, token entier)
    sets_par_token: list[set[int]] = []
    for token in tokens:
        s: set[int] = set()
        if len(token) >= 3:
            s |= index.get(token[:3], set())
        if len(token) >= 2:
            s |= index.get(token[:2], set())
        s |= index.get(token, set())
        if s:
            sets_par_token.append(s)

    if not sets_par_token:
        # Fallback 1ère lettre
        t0 = tokens[0]
        fallback: set[int] = set()
        for key, positions in index.items():
            if t0 and key[0] == t0[0]:
                fallback |= positions
        return list(fallback)[:max_cands]

    # Intersection = records matchant TOUS les tokens → toujours inclus en priorité
    intersection = set.intersection(*sets_par_token)

    # Union complète pour filet de sécurité
    union = set.union(*sets_par_token)
    complement = union - intersection

    if not complement:
        return list(intersection)[:max_cands]

    # Trier le complément par nombre de token-sets où il apparaît (DESC)
    # Garantit que les meilleurs candidats ne sont jamais coupés aléatoirement
    hit_count: dict[int, int] = {}
    for s in sets_par_token:
        for pos in s:
            if pos in complement:
                hit_count[pos] = hit_count.get(pos, 0) + 1
    sorted_complement = sorted(complement, key=lambda p: hit_count.get(p, 0), reverse=True)

    # Intersection d'abord, puis complément trié, plafonné à max_cands
    result = list(intersection)
    remaining_slots = max_cands - len(result)
    if remaining_slots > 0:
        result.extend(sorted_complement[:remaining_slots])
    return result


def _scores_4(query: str,
              cand_np: list[str],
              cand_pn: list[str]) -> np.ndarray:
    """
    Combine 4 scorers rapidfuzz (C++, multi-cœurs) et retourne le meilleur
    score élément par élément :
      - token_sort_ratio  NP + PN  (insensible à l'ordre des mots)
      - token_set_ratio   NP + PN  (insensible aux sous-ensembles de tokens)
    """
    m1 = cdist([query], cand_np, scorer=fuzz.token_sort_ratio, workers=-1, score_cutoff=0)[0]
    m2 = cdist([query], cand_pn, scorer=fuzz.token_sort_ratio, workers=-1, score_cutoff=0)[0]
    m3 = cdist([query], cand_np, scorer=fuzz.token_set_ratio,  workers=-1, score_cutoff=0)[0]
    m4 = cdist([query], cand_pn, scorer=fuzz.token_set_ratio,  workers=-1, score_cutoff=0)[0]
    return np.maximum(np.maximum(m1, m2), np.maximum(m3, m4))


def matcher(df_sf: pd.DataFrame, medecins_csv: list[dict]) -> pd.DataFrame:
    """
    Matching pointilleux PAR MÉDECIN :
      1. Nom fuzzy   — 4 scorers combinés, blocage élargi
         → Si score = 100 %   : match définitif NOM, email non vérifié
         → Si score < 100 %   : on vérifie TOUJOURS l'email en plus
      2. Email exact (O(1)) — vérifié si nom < 100 %
         → Même personne (cd_med_vee identique) → match_type = "NOM+EMAIL"
         → Personne différente                  → ligne supplémentaire "EMAIL"
      3. Si nom < SCORE_MIN et aucun email      → non-matché
    """
    df_sf = df_sf.copy()
    df_sf.columns = df_sf.columns.str.lower()

    # Ensure extra info columns exist (blank if not available)
    for col in ("spec_bi", "cd_par_etb_vee", "nom_etb_princ"):
        if col not in df_sf.columns:
            df_sf[col] = ""

    # --- Normalisation noms ---
    df_sf["_nom_norm"]    = df_sf["nom"].apply(normaliser)
    df_sf["_prenom_norm"] = df_sf["prenom"].apply(normaliser)
    df_sf["_full_np"]     = (df_sf["_nom_norm"] + " " + df_sf["_prenom_norm"]).str.strip()
    df_sf["_full_pn"]     = (df_sf["_prenom_norm"] + " " + df_sf["_nom_norm"]).str.strip()
    full_np_arr = df_sf["_full_np"].to_numpy()
    full_pn_arr = df_sf["_full_pn"].to_numpy()
    vee_arr     = df_sf["cd_med_vee"].to_numpy()

    # --- Index de blocage multi-niveaux ---
    print("  Construction de l'index de blocage...")
    block_index = _build_block_index(df_sf)
    print(f"  Index construit : {len(block_index):,} clés")

    # --- Index email → positions ---
    col_e1 = COL_EMAIL_1.lower()
    col_e2 = COL_EMAIL_2.lower()
    df_sf["_e1"] = df_sf[col_e1].fillna("").str.lower().str.strip() if col_e1 in df_sf.columns else ""
    df_sf["_e2"] = df_sf[col_e2].fillna("").str.lower().str.strip() if col_e2 in df_sf.columns else ""
    email_index: dict[str, list[int]] = {}
    for pos, (e1, e2) in enumerate(zip(df_sf["_e1"], df_sf["_e2"])):
        for e in (e1, e2):
            if e:
                email_index.setdefault(e, []).append(pos)

    e1_arr = df_sf["_e1"].to_numpy()
    e2_arr = df_sf["_e2"].to_numpy()

    # Priorité de tri : plus haut = meilleur
    MTYPE_PRIORITY = {"NOM+EMAIL": 3, "EMAIL": 2, "NOM": 1, "AUCUN": 0}

    def _row(med, mtype, score, sf_pos, above):
        row_sf   = df_sf.iloc[sf_pos]
        sf_email = str(e1_arr[sf_pos]) if e1_arr[sf_pos] else str(e2_arr[sf_pos])
        return {
            "csv_nom_brut":    med["nom_brut"],
            "csv_email":       med["email"],
            "match_type":      mtype,
            "match_score_%":   round(float(score), 1),
            "sf_nom":          row_sf["nom"],
            "sf_prenom":       row_sf["prenom"],
            "sf_email":        sf_email,
            "cd_med_vee":      row_sf["cd_med_vee"],
            "cd_rpps":         row_sf.get("cd_rpps", ""),
            "spec_bi":         row_sf.get("spec_bi", ""),
            "cd_par_etb_vee":  row_sf.get("cd_par_etb_vee", ""),
            "nom_etb_princ":   row_sf.get("nom_etb_princ", ""),
            "au_dessus_seuil": above,
        }

    def _rank_and_extend(per_doc: list[dict]) -> list[dict]:
        """Trie par (score DESC, priorité type DESC) puis assigne les rangs."""
        per_doc.sort(
            key=lambda r: (r["match_score_%"], MTYPE_PRIORITY.get(r["match_type"], 0)),
            reverse=True,
        )
        for rank, r in enumerate(per_doc, start=1):
            r["rang_candidat"] = rank
        return per_doc

    resultats = []
    total = len(medecins_csv)

    for i, med in enumerate(medecins_csv, start=1):
        query_norm = normaliser(med["nom_brut"])
        email      = med["email"].lower().strip()
        per_doc: list[dict] = []

        # ── Fuzzy nom (4 scorers) ────────────────────────────────────────────
        name_cands: list[tuple[float, int]] = []   # (score, sf_pos)
        if query_norm:
            cand_pos = _candidats_bloques(query_norm, block_index)
            if cand_pos:
                scores = _scores_4(
                    query_norm,
                    full_np_arr[cand_pos].tolist(),
                    full_pn_arr[cand_pos].tolist(),
                )
                top_local = np.argsort(scores)[::-1][:TOP_N]
                for local_idx in top_local:
                    sc = float(scores[local_idx])
                    if sc < SCORE_MIN and name_cands:
                        break
                    name_cands.append((sc, cand_pos[local_idx]))

        best_name = name_cands[0][0] if name_cands else 0.0

        # ── Email lookup (toujours si nom < 100%) ────────────────────────────
        email_pos: list[int] = []
        if email and best_name < 100.0:
            email_pos = email_index.get(email, [])

        email_vees = {str(vee_arr[p]) for p in email_pos}

        print(f"  [{i}/{total}] '{med['nom_brut']}'"
              f" → nom:{best_name:.0f}%"
              f" | email:{'✓' if email_pos else '✗'}", end="")

        # ── Cas 1 : nom 100% ─────────────────────────────────────────────────
        if best_name == 100.0:
            print("  ✓✓ NOM 100%")
            for sc, sf_pos in name_cands:
                per_doc.append(_row(med, "NOM", sc, sf_pos, True))
            resultats.extend(_rank_and_extend(per_doc))
            continue

        # ── Cas 2 : nom >= seuil < 100% ──────────────────────────────────────
        if best_name >= SCORE_MIN:
            print("  ✓ NOM", end="")
            name_vees_used: set[str] = set()
            for sc, sf_pos in name_cands:
                vee = str(vee_arr[sf_pos])
                name_vees_used.add(vee)
                mtype = "NOM+EMAIL" if vee in email_vees else "NOM"
                per_doc.append(_row(med, mtype,
                                    100.0 if mtype == "NOM+EMAIL" else sc,
                                    sf_pos, True))
            for ep in email_pos:
                vee = str(vee_arr[ep])
                if vee not in name_vees_used:
                    per_doc.append(_row(med, "EMAIL", 100.0, ep, True))
                    print(" +EMAIL-DIFFÉRENT", end="")
            print()
            resultats.extend(_rank_and_extend(per_doc))
            continue

        # ── Cas 3 : nom < seuil, email trouvé ────────────────────────────────
        if email_pos:
            print("  ✓ EMAIL (nom insuffisant)")
            name_vees_used = set()
            if name_cands:
                sc, sf_pos = name_cands[0]
                vee = str(vee_arr[sf_pos])
                name_vees_used.add(vee)
                mtype = "NOM+EMAIL" if vee in email_vees else "NOM"
                per_doc.append(_row(med, mtype,
                                    100.0 if mtype == "NOM+EMAIL" else sc,
                                    sf_pos, mtype == "NOM+EMAIL"))
            for ep in email_pos:
                vee = str(vee_arr[ep])
                if vee not in name_vees_used:
                    per_doc.append(_row(med, "EMAIL", 100.0, ep, True))
                    name_vees_used.add(vee)
            resultats.extend(_rank_and_extend(per_doc))
            continue

        # ── Cas 4 : non-matché ───────────────────────────────────────────────
        print("  ✗ NON MATCHÉ")
        if name_cands:
            sc, sf_pos = name_cands[0]
            r = _row(med, "NOM", sc, sf_pos, False)
            r["rang_candidat"] = 1
            resultats.append(r)
        else:
            resultats.append({
                "csv_nom_brut":    med["nom_brut"],
                "csv_email":       med["email"],
                "match_type":      "AUCUN",
                "match_score_%":   0.0,
                "sf_nom":          "", "sf_prenom":  "",
                "sf_email":        "",
                "cd_med_vee":      "", "cd_rpps":    "",
                "spec_bi":         "", "cd_par_etb_vee": "",
                "nom_etb_princ":   "",
                "rang_candidat":   1,
                "au_dessus_seuil": False,
            })

    return pd.DataFrame(resultats)

if __name__ == "__main__":
    # 1. Connexion et récupération de la table Snowflake
    query = f"""
        SELECT NOM, PRENOM, CD_MED_VEE, CD_RPPS,
               {COL_EMAIL_1}, {COL_EMAIL_2},
               SPEC_BI, CD_PAR_ETB_VEE, NOM_ETB_PRINC
        FROM AZ_FR_PROD.CRM_PH.DIM_MEDECIN
    """
    print("Chargement de la table Snowflake...")
    try:
        df_sf = load_data_snowflake_sso(query)
    except Exception:
        # Fallback si les colonnes email n'existent pas
        print(f"  Colonnes {COL_EMAIL_1}/{COL_EMAIL_2} absentes, chargement sans email.")
        df_sf = load_data_snowflake_sso(
            "SELECT NOM, PRENOM, CD_MED_VEE, CD_RPPS, SPEC_BI, CD_PAR_ETB_VEE, NOM_ETB_PRINC FROM AZ_FR_PROD.CRM_PH.DIM_MEDECIN"
        )
    print(f"  → {len(df_sf):,} médecins chargés depuis Snowflake")

    # Ensure extra info columns exist (blank if not available in Snowflake)
    for col in ("SPEC_BI", "CD_PAR_ETB_VEE", "NOM_ETB_PRINC"):
        if col not in df_sf.columns:
            df_sf[col] = ""

    # 2. Sélection et parsing du fichier local
    print("\nSélection du fichier de la liste des médecins...")
    fichier_path = choisir_fichier()
    print(f"  Fichier sélectionné : {fichier_path}")
    medecins = parser_fichier(fichier_path)
    print(f"  → {len(medecins)} médecins lus dans {os.path.basename(fichier_path)}")

    # 3. Matching
    print("Matching en cours...")
    df_resultats = matcher(df_sf, medecins)

    # 4. Affichage synthétique
    df_best    = df_resultats[df_resultats["rang_candidat"] == 1].copy()
    df_matched = df_best[df_best["au_dessus_seuil"]].sort_values("match_score_%", ascending=False)
    df_unmatched = df_best[~df_best["au_dessus_seuil"]].sort_values("match_score_%", ascending=False)

    pd.set_option("display.max_rows", None)
    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 200)

    print("\n=== MÉDECINS MATCHÉS ===")
    print(df_matched[[
        "csv_nom_brut", "csv_email", "match_type", "match_score_%",
        "sf_nom", "sf_prenom", "sf_email", "cd_med_vee", "cd_rpps",
        "spec_bi", "cd_par_etb_vee", "nom_etb_princ"
    ]].to_string(index=False))

    print("\n=== MÉDECINS NON MATCHÉS ===")
    if df_unmatched.empty:
        print("  Aucun — tous les médecins ont été matchés !")
    else:
        print(df_unmatched[[
            "csv_nom_brut", "csv_email", "match_score_%",R
            "sf_nom", "sf_prenom", "sf_email"
        ]].to_string(index=False))

    # 5. Export CSV (séparateur ;)
    df_resultats.to_csv(OUTPUT_CSV, index=False, encoding="utf-8-sig", sep=";")
    print(f"\nRésultats complets exportés      → {OUTPUT_CSV}")

    if not df_unmatched.empty:
        df_unmatched[["csv_nom_brut", "csv_email", "match_score_%",
                      "sf_nom", "sf_prenom", "sf_email"]].to_csv(
            OUTPUT_NON_MATCHES, index=False, encoding="utf-8-sig", sep=";")
        print(f"Liste des non-matchés exportée   → {OUTPUT_NON_MATCHES}")

    # 6. Statistiques
    total        = len(medecins)
    n_matched    = len(df_matched)
    n_unmatched  = len(df_unmatched)
    n_email      = (df_matched["match_type"] == "EMAIL").sum()
    n_nom        = (df_matched["match_type"] == "NOM").sum()
    print(f"\nSTATISTIQUES :")
    print(f"  {n_matched}/{total} matchés  "
          f"(dont {n_nom} par nom fuzzy | {n_email} par email)")
    print(f"  {n_unmatched}/{total} non matchés  (seuil {SCORE_MIN}%)")