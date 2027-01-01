# app_clean_geo_canada.py
# Streamlit app — Nettoyage: Ville / Région-Province / Code postal / Pays + Statistiques

import re
from html import escape
from zipfile import ZipFile, BadZipFile
import unicodedata
import pandas as pd
import streamlit as st
from io import BytesIO, StringIO

MAX_UPLOAD_BYTES = 10 * 1024 * 1024
MAX_EXCEL_UNCOMPRESSED_BYTES = 50 * 1024 * 1024


# ----------------------------
# UI
# ----------------------------
st.set_page_config(
    page_title="Nettoyage Ville/Province/CP/Pays",
    page_icon="🧹",
    layout="centered"
)

st.markdown("""
<style>
.main .block-container {max-width: 1280px; padding-top: 1.2rem; padding-bottom: 2.5rem;}
div[data-testid="stFileUploader"] > section {border:1px dashed #d1d5db; border-radius:14px; padding:18px 16px;}
.stButton>button, .stDownloadButton>button {border-radius:12px; padding:.6rem 1rem; font-weight:600;}
.badge {display:inline-block;background:#eef2ff;color:#4338ca;border:1px solid #c7d2fe;
        padding:2px 8px;border-radius:999px;font-size:12px;margin-right:6px;}
footer, #MainMenu {visibility:hidden;}
</style>
""", unsafe_allow_html=True)

st.markdown("""
<h1>🧹 Abdel_Clean Data SPCA V2 </h1>
<p style="color:#6b7280;margin-top:-6px;">
Importez un CSV/XLSX, nettoyez <b>Ville</b>, <b>Région/Province</b>, <b>Code postal</b>, <b>Pays</b>, puis téléchargez.
</p>
""", unsafe_allow_html=True)


# ----------------------------
# Lecture robuste (CSV/XLSX)
# ----------------------------
def read_any(uploaded_file) -> pd.DataFrame:
    name = uploaded_file.name.lower()
    if uploaded_file.size > MAX_UPLOAD_BYTES:
        raise ValueError("Fichier supérieur à 10 Mo.")
    if not name.endswith((".csv", ".xlsx")):
        raise ValueError("Format de fichier non pris en charge.")

    if name.endswith(".xlsx"):
        uploaded_file.seek(0)
        try:
            with ZipFile(uploaded_file) as archive:
                if sum(item.file_size for item in archive.infolist()) > MAX_EXCEL_UNCOMPRESSED_BYTES:
                    raise ValueError("Fichier Excel décompressé supérieur à 50 Mo.")
        except BadZipFile as exc:
            raise ValueError("Fichier Excel invalide.") from exc
        uploaded_file.seek(0)
        return pd.read_excel(uploaded_file)

    uploaded_file.seek(0)
    try:
        df = pd.read_csv(uploaded_file)
        if df.shape[1] == 1:
            uploaded_file.seek(0)
            df = pd.read_csv(uploaded_file, sep=';', engine='python')
        return df
    except Exception:
        pass

    uploaded_file.seek(0)
    try:
        df = pd.read_csv(uploaded_file, encoding='utf-8-sig')
        if df.shape[1] == 1:
            uploaded_file.seek(0)
            df = pd.read_csv(uploaded_file, encoding='utf-8-sig', sep=';', engine='python')
        return df
    except Exception:
        pass

    uploaded_file.seek(0)
    try:
        df = pd.read_csv(uploaded_file, encoding='latin-1')
        if df.shape[1] == 1:
            uploaded_file.seek(0)
            df = pd.read_csv(uploaded_file, encoding='latin-1', sep=';', engine='python')
        return df
    except Exception:
        pass

    uploaded_file.seek(0)
    data = uploaded_file.read()
    if not data:
        raise pd.errors.EmptyDataError("Fichier vide.")
    text = data.decode('utf-8', errors='ignore')
    sep = ';' if text.count(';') > text.count(',') else ','
    return pd.read_csv(StringIO(text), sep=sep, engine='python')


# ----------------------------
# Utilitaires cleaning
# ----------------------------
def _clean_basic_simple(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    s = re.sub(r"\s+", " ", s).strip()
    return s if s else None

def _strip_accents(s: str) -> str:
    s = unicodedata.normalize("NFD", s)
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


# ----------------------------
# Province -> Code
# ----------------------------
PROVINCE_TO_CODE = {
    "quebec": "QC", "québec": "QC", "qc": "QC",
    "ontario": "ON", "on": "ON",
    "british columbia": "BC", "colombie-britannique": "BC", "colombie britannique": "BC", "bc": "BC",
    "alberta": "AB", "ab": "AB",
    "manitoba": "MB", "mb": "MB",
    "saskatchewan": "SK", "sk": "SK",
    "nova scotia": "NS", "nouvelle-écosse": "NS", "nouvelle ecosse": "NS", "ns": "NS",
    "new brunswick": "NB", "nouveau-brunswick": "NB", "nb": "NB",
    "newfoundland and labrador": "NL", "terre-neuve-et-labrador": "NL", "terre neuve et labrador": "NL", "nl": "NL", "nf": "NL",
    "prince edward island": "PE", "île-du-prince-édouard": "PE", "ile-du-prince-edouard": "PE", "pei": "PE", "pe": "PE",
    "yukon": "YT", "yt": "YT",
    "northwest territories": "NT", "territoires du nord-ouest": "NT", "territoires du nord ouest": "NT", "nt": "NT", "nwt": "NT",
    "nunavut": "NU", "nu": "NU",
}

def clean_province_code(p):
    p = _clean_basic_simple(p)
    if not p:
        return None

    raw = p.lower().strip()
    raw = re.sub(r"[.,;/\\-]", " ", raw)
    raw = re.sub(r"\s+", " ", raw).strip()

    raw_noacc = _strip_accents(raw)
    raw_compact = raw.replace(" ", "")
    raw_noacc_compact = raw_noacc.replace(" ", "")

    for key in (raw, raw_noacc, raw_compact, raw_noacc_compact):
        if key in PROVINCE_TO_CODE:
            return PROVINCE_TO_CODE[key]

    if len(raw_compact) == 2 and raw_compact.isalpha():
        return raw_compact.upper()

    return None


# ----------------------------
# Ville -> Normalisation + Province inférée
# ----------------------------
CITY_TO_PROVINCE = {
    'Montréal': 'QC', 'Québec': 'QC', 'Châteauguay': 'QC', 'Dollard-Des-Ormeaux': 'QC',
    'Saint-Léonard': 'QC', 'Côte Saint-Luc': 'QC', 'Montréal-Ouest': 'QC', 'Rosemère': 'QC',
    'Lasalle': 'QC', 'Laval': 'QC', 'Longueuil': 'QC', 'Gatineau': 'QC', 'Sherbrooke': 'QC',
    'Saguenay': 'QC', 'Trois-Rivières': 'QC', 'Terrebonne': 'QC', 'Victoriaville': 'QC',
    'Brossard': 'QC', 'Greenfield Park': 'QC', 'Verdun': 'QC',

    'Toronto': 'ON', 'Ottawa': 'ON', 'Mississauga': 'ON', 'Brampton': 'ON', 'Hamilton': 'ON',
    'London': 'ON', 'Markham': 'ON', 'Vaughan': 'ON', 'Kitchener': 'ON', 'Windsor': 'ON',
    'Oshawa': 'ON', 'Kingston': 'ON', 'Sudbury': 'ON', 'Thunder Bay': 'ON',
    'St Catharines': 'ON', 'Cambridge': 'ON', 'Guelph': 'ON',

    'Vancouver': 'BC', 'Surrey': 'BC', 'Burnaby': 'BC', 'Richmond': 'BC', 'Abbotsford': 'BC',
    'Kelowna': 'BC', 'Victoria': 'BC', 'Ladysmith': 'BC',

    'Calgary': 'AB', 'Edmonton': 'AB', 'Red Deer': 'AB', 'Lethbridge': 'AB', 'Sundre': 'AB',

    'Winnipeg': 'MB',

    'Saskatoon': 'SK', 'Regina': 'SK',

    'Halifax': 'NS',

    'Fredericton': 'NB', 'Moncton': 'NB', 'Saint John': 'NB',

    'St Johns': 'NL',

    'Charlottetown': 'PE',

    'Yellowknife': 'NT', 'Whitehorse': 'YT', 'Iqaluit': 'NU',
}

def clean_city_name(city_name):
    if not isinstance(city_name, str):
        return city_name

    cleaned_name = city_name.title()
    # enlever ponctuation demandée: ", ; . :"
    cleaned_name = re.sub(r'[,;.:#]', '', cleaned_name)
    cleaned_name = re.sub(r'\s+', ' ', cleaned_name).strip()

    normalization_rules = {
        'Chateauguay': 'Châteauguay',
        'Dollard Des Ormeaux': 'Dollard-Des-Ormeaux',
        'Quebec': 'Québec',
        'Rosemere': 'Rosemère',
        'La Salle': 'Lasalle',
        'Montreal': 'Montréal',
        'Montreal-Ouest': 'Montréal-Ouest',
        'Montreal Ouest': 'Montréal-Ouest',
        'Cote Saint-Luc': 'Côte Saint-Luc',
        'Cote Saint Luc': 'Côte Saint-Luc',
        'Saint Leonard': 'Saint-Léonard',
        'St Leonard': 'Saint-Léonard',
        'St. Leonard': 'Saint-Léonard',
        'St': 'Saint',
        'Ste': 'Sainte',
    }

    if cleaned_name in normalization_rules:
        cleaned_name = normalization_rules[cleaned_name]

    return cleaned_name


# ----------------------------
# Code postal / Pays
# ----------------------------
def clean_code_postal(pc):
    pc = _clean_basic_simple(pc)
    if not pc:
        return None

    s = str(pc).strip().upper()
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"[^A-Z0-9]", "", s)

    if len(s) >= 6:
        return s[:3] + " " + s[3:6]
    return s

def clean_pays(country):
    country = _clean_basic_simple(country)
    if not country:
        return None
    country = re.sub(r'[^a-zA-ZÀ-ÿ\s]', '', country)
    return str(country).strip().title()


# ----------------------------
# Province finale (garde si déjà valide, sinon infère)
# ----------------------------
def enhance_province_code(corrected_province, cleaned_city, country, original_city):
    # 1) Si province nettoyée existe -> on la garde
    if corrected_province and pd.notna(corrected_province):
        return corrected_province

    # 2) Si pays != Canada -> on n’infère pas
    if pd.isna(country) or country != 'Canada':
        return None

    # 3) Inférer via ville nettoyée
    if cleaned_city and pd.notna(cleaned_city) and cleaned_city in CITY_TO_PROVINCE:
        return CITY_TO_PROVINCE[cleaned_city]

    # 4) fallback sur ville originale re-nettoyée
    if original_city and pd.notna(original_city):
        re_cleaned = clean_city_name(original_city)
        if re_cleaned in CITY_TO_PROVINCE:
            return CITY_TO_PROVINCE[re_cleaned]

    return None


# ----------------------------
# Pipeline principal DataFrame
# ----------------------------
def apply_full_cleaning_pipeline(df, col_ville, col_prov, col_cp, col_pays):
    out = df.copy()

    out['Ville_cleaned'] = out[col_ville].apply(clean_city_name)
    out['Pays_corrige'] = out[col_pays].apply(clean_pays)

    out['Region_Province_corrigee'] = out[col_prov].apply(clean_province_code)
    out['Region_Province_corrigee'] = out.apply(
        lambda row: enhance_province_code(
            row['Region_Province_corrigee'],
            row['Ville_cleaned'],
            row['Pays_corrige'],
            row[col_ville]
        ),
        axis=1
    )

    out['Code_postal_corrigee'] = out[col_cp].apply(clean_code_postal)

    return out


# ----------------------------
# Stats
# ----------------------------
def compute_stats(before: pd.Series, after: pd.Series) -> dict:
    """
    Statistiques avant/après.
    - modified: nb de lignes où la valeur change (string trim)
    - pct_modified: % modifié
    - null_before / null_after: nb de valeurs vides (NaN ou "")
    """
    b = before.fillna("").astype(str).str.strip()
    a = after.fillna("").astype(str).str.strip()

    modified = (b != a).sum()
    total = len(before)
    pct = (modified / total * 100) if total else 0.0

    null_before = before.apply(lambda x: pd.isna(x) or str(x).strip() == "").sum()
    null_after  = after.apply(lambda x: pd.isna(x) or str(x).strip() == "").sum()

    return {
        "total": int(total),
        "modified": int(modified),
        "pct_modified": float(pct),
        "null_before": int(null_before),
        "null_after": int(null_after),
    }


# ----------------------------
# App flow
# ----------------------------
st.caption("Formats supportés : CSV / XLSX")

uploaded = st.file_uploader("Importer un fichier", type=["csv", "xlsx"], label_visibility="collapsed")
if not uploaded:
    st.info("👆 Déposez un fichier pour commencer.")
    st.stop()

try:
    df = read_any(uploaded)
except Exception as e:
    st.error(f"Impossible de lire le fichier : {e}")
    st.stop()

cols = list(df.columns)
st.markdown("Colonnes détectées : " + " ".join([f'<span class="badge">{escape(str(c))}</span>' for c in cols]), unsafe_allow_html=True)

st.subheader("1) Choisir les colonnes")
c1, c2 = st.columns(2)
with c1:
    col_ville = st.selectbox("Ville", options=cols, index=cols.index("Ville") if "Ville" in cols else 0)
    col_prov  = st.selectbox("Région/Province", options=cols, index=cols.index("Région/Province") if "Région/Province" in cols else 0)
with c2:
    col_cp    = st.selectbox("Code postal", options=cols, index=cols.index("Code postal") if "Code postal" in cols else 0)
    col_pays  = st.selectbox("Pays", options=cols, index=cols.index("Pays") if "Pays" in cols else 0)

st.subheader("2) Aperçu")
st.dataframe(df.head(20), use_container_width=True)

if st.button("🚀 Lancer le nettoyage", type="primary"):
    with st.spinner("Nettoyage en cours…"):
        df_clean = apply_full_cleaning_pipeline(df, col_ville, col_prov, col_cp, col_pays)

    st.success("Terminé ✅")

    # ----------------------------
    # STATISTIQUES DE CORRECTION
    # ----------------------------
    st.subheader("📊 Statistiques de correction")

    stats_ville = compute_stats(df[col_ville], df_clean["Ville_cleaned"])
    stats_prov  = compute_stats(df[col_prov],  df_clean["Region_Province_corrigee"])
    stats_cp    = compute_stats(df[col_cp],    df_clean["Code_postal_corrigee"])
    stats_pays  = compute_stats(df[col_pays],  df_clean["Pays_corrige"])

    # Province inférée (Canada seulement): province nettoyée était vide mais après a une valeur
    prov_clean_before = df[col_prov].apply(clean_province_code)
    pays_corr = df_clean["Pays_corrige"].fillna("").astype(str).str.strip()
    inferred_mask = (
        prov_clean_before.fillna("").eq("") &
        df_clean["Region_Province_corrigee"].fillna("").ne("") &
        pays_corr.eq("Canada")
    )
    inferred_count = int(inferred_mask.sum())

    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.metric("Ville modifiées", f'{stats_ville["modified"]:,}', delta=f'{stats_ville["pct_modified"]:.1f}%')
    with m2:
        st.metric("Province modifiées", f'{stats_prov["modified"]:,}', delta=f'{stats_prov["pct_modified"]:.1f}%')
    with m3:
        st.metric("Code postal modifiés", f'{stats_cp["modified"]:,}', delta=f'{stats_cp["pct_modified"]:.1f}%')
    with m4:
        st.metric("Pays modifiés", f'{stats_pays["modified"]:,}', delta=f'{stats_pays["pct_modified"]:.1f}%')

    st.caption(f"Province inférées depuis la ville (Canada seulement) : **{inferred_count:,}**")

    stats_table = pd.DataFrame([
        {"Champ": "Ville", "Total": stats_ville["total"], "Modifiées": stats_ville["modified"], "%": round(stats_ville["pct_modified"], 1),
         "Vides avant": stats_ville["null_before"], "Vides après": stats_ville["null_after"]},
        {"Champ": "Région/Province", "Total": stats_prov["total"], "Modifiées": stats_prov["modified"], "%": round(stats_prov["pct_modified"], 1),
         "Vides avant": stats_prov["null_before"], "Vides après": stats_prov["null_after"]},
        {"Champ": "Code postal", "Total": stats_cp["total"], "Modifiées": stats_cp["modified"], "%": round(stats_cp["pct_modified"], 1),
         "Vides avant": stats_cp["null_before"], "Vides après": stats_cp["null_after"]},
        {"Champ": "Pays", "Total": stats_pays["total"], "Modifiées": stats_pays["modified"], "%": round(stats_pays["pct_modified"], 1),
         "Vides avant": stats_pays["null_before"], "Vides après": stats_pays["null_after"]},
    ])
    st.dataframe(stats_table, use_container_width=True)

    # ----------------------------
    # Aperçu avant / après
    # ----------------------------
    st.subheader("🔎 Vérification (avant / après)")
    preview_cols = [
        col_ville, "Ville_cleaned",
        col_prov, "Region_Province_corrigee",
        col_cp, "Code_postal_corrigee",
        col_pays, "Pays_corrige"
    ]
    preview_cols = [c for c in preview_cols if c in df_clean.columns]
    st.dataframe(df_clean[preview_cols].head(50), use_container_width=True)

    # ----------------------------
    # Télécharger
    # ----------------------------
    st.subheader("⬇️ Télécharger")
    d1, d2 = st.columns(2)

    with d1:
        csv_bytes = df_clean.to_csv(index=False, encoding="utf-8-sig")
        st.download_button(
            "⬇️ Télécharger CSV",
            data=csv_bytes,
            file_name="cleaned_geo_canada.csv",
            mime="text/csv"
        )

    with d2:
        buf = BytesIO()
        with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
            df_clean.to_excel(writer, index=False, sheet_name="Cleaned")
        st.download_button(
            "⬇️ Télécharger Excel",
            data=buf.getvalue(),
            file_name="cleaned_geo_canada.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

