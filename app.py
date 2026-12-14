import streamlit as st
import pandas as pd
import numpy as np
import re
import io
import json
import math
import urllib.parse
from typing import Tuple, Dict, Any, List, Optional

# Attempt optional library imports with safe fallbacks
try:
    from rapidfuzz import fuzz
    HAS_RAPIDFUZZ = True
except ImportError:
    HAS_RAPIDFUZZ = False

try:
    from geopy.distance import geodesic
    HAS_GEOPY = True
except ImportError:
    HAS_GEOPY = False

try:
    from scipy.spatial import cKDTree
    HAS_SCIPY = True
except ImportError:
    HAS_SCIPY = False

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

APP_PASSWORD = st.secrets.get("APP_PASSWORD", None) if "APP_PASSWORD" in st.secrets else None

st.set_page_config(
    page_title="Sales Ops · Cambodia Lead Classifier",
    page_icon="🎯",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for foodpanda / Delivery Hero Cambodia branding
st.markdown("""
<style>
    .main-title {
        font-size: 2.2rem;
        font-weight: 800;
        color: #D70F64;
        margin-bottom: 0.1rem;
    }
    .sub-title {
        font-size: 1.05rem;
        color: #4A4A4A;
        margin-bottom: 1.5rem;
    }
    .stButton>button[kind="primary"] {
        background-color: #D70F64 !important;
        border-color: #D70F64 !important;
        color: white !important;
        font-weight: 700 !important;
        border-radius: 8px !important;
        padding: 0.6rem 1.2rem !important;
    }
    .stButton>button[kind="primary"]:hover {
        background-color: #B50B52 !important;
        border-color: #B50B52 !important;
    }
    div[data-testid="stMetricValue"] {
        font-size: 1.8rem;
        font-weight: 700;
    }
</style>
""", unsafe_allow_html=True)

GENERIC_STOPWORDS = {
    'restaurant', 'cafe', 'coffee', 'tea', 'milk', 'pizza', 'burger', 'kitchen',
    'food', 'shop', 'store', 'bakery', 'bar', 'pub', 'soup', 'noodle', 'noodles',
    'rice', 'chicken', 'bbq', 'grill', 'house', 'express', 'khmer', 'cambodia',
    'phnom', 'penh', 'siem', 'reap', 'kampot', 'battambang', 'sihanoukville',
    'koh', 'kong', 'svay', 'rieng', 'takeo', 'kandal', 'kampong', 'cham', 'thom',
    'speu', 'chhnang', 'pursat', 'banteay', 'meanchey', 'poipet', 'bavet',
    'toul', 'kork', 'kouk', 'bkk', 'bkk1', 'bkk2', 'bkk3', 'ttp', 'daun', 'doun',
    'sen', 'sok', 'chamkar', 'mon', 'chbar', 'ampov', 'russey', 'keo', 'orusey', 'orussey'
}

def normalize_cambodian_text(text: Any) -> str:
    """Normalize English/Khmer/Chinese store names, stripping brackets, hyphens, and noise words."""
    if pd.isna(text) or text is None:
        return ""
    s = str(text).strip().lower()
    if not s:
        return ""

    s = s.replace("’", "'").replace("‘", "'").replace("（", "(").replace("）", ")")

    noise_patterns = [
        r'\bco\.?,?\s*ltd\.?\b', r'\bco\.?,?\s*ltd\b', r'\binc\.?\b',
        r'\bexpress\b', r'\bcambodia\b', r'\bphnom\s*penh\b',
        r'\bkhmer\b', r'\benterprise\b', r'\bgroup\b', r'\bbranch\b'
    ]
    for pattern in noise_patterns:
        s = re.sub(pattern, ' ', s, flags=re.IGNORECASE)

    s = re.sub(r'[^\w\s\u1780-\u17ff\u4e00-\u9fff]', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()

def strip_generic_words(s: str) -> str:
    tokens = [t for t in s.split() if t not in GENERIC_STOPWORDS]
    return " ".join(tokens)


KHMER_CULINARY_MAP = [
    (r'បាយឆា', ' fried rice '),
    (r'បាយមាន់', ' chicken rice '),
    (r'បាយសាច់ជ្រូក', ' pork rice '),
    (r'បាយគោដុត', ' beef rice '),
    (r'បាយខ្ចប់', ' packed rice '),
    (r'បាយខ្លាញ់មាន់', ' chicken oil rice '),
    (r'មីឆា', ' fried noodle '),
    (r'មីហិរ|មីហឹរ', ' spicy noodle '),
    (r'គុយទាវកាត់', ' rice roll '),
    (r'គុយទាវ', ' noodle '),
    (r'លតឆា', ' lort cha '),
    (r'នំបញ្ចុក', ' nom banh chok '),
    (r'នំបុ័ង|នំប៉័ង', ' bread banh mi '),
    (r'នំគូឆាយ', ' chive cake '),
    (r'បុកល្ហុង', ' papaya salad '),
    (r'ប្រហិត', ' meatball '),
    (r'សាច់អាំង', ' bbq '),
    (r'ស៊ុប', ' soup '),
    (r'កាហ្វេ', ' coffee '),
    (r'តែគុជ', ' bubble tea '),
    (r'ភោជនីយដ្ឋាន|អាហារដ្ឋាន', ' restaurant '),
    (r'ផ្ទះបាយ', ' kitchen ')
]

def translate_khmer_culinary(text: str) -> str:
    """Translate common Khmer food/venue words into English equivalents for cross-language CRM matching."""
    if not text:
        return ""
    s = str(text)
    for k_pat, eng_rep in KHMER_CULINARY_MAP:
        s = re.sub(k_pat, eng_rep, s)
    return s

def extract_name_variants(text: Any) -> List[str]:
    """Generate clean variants: full normalized name, core name without '(Location)', and bilingual segments."""
    if pd.isna(text) or text is None:
        return []
    raw = str(text).strip()
    if not raw:
        return []

    variants = set()
    full_norm = normalize_cambodian_text(raw)
    if full_norm:
        variants.add(full_norm)

    # Strip parenthetical location suffix, e.g., "Bay Lern (National Museum)" -> "bay lern"
    no_paren = re.sub(r'\([^)]*\)|（[^）]*）', ' ', raw)
    core_norm = normalize_cambodian_text(no_paren)
    if len(core_norm) >= 3:
        variants.add(core_norm)

    # Split bilingual names separated by " - " or " / ", e.g., "Bailern - បាយលឿន" -> ["bailern", "បាយលឿន"]
    for part in re.split(r'\s+[-/|]\s+', no_paren):
        p_norm = normalize_cambodian_text(part)
        if len(p_norm) >= 3:
            variants.add(p_norm)

    # Add Khmer-to-English culinary translated variant (e.g., "បាយឆា 99" -> "fried rice 99")
    translated_core = normalize_cambodian_text(translate_khmer_culinary(no_paren))
    if len(translated_core) >= 3:
        variants.add(translated_core)

    # Only keep variants that contain at least one distinctive (non-generic) word
    clean_variants = [v for v in variants if strip_generic_words(v)]
    return clean_variants

def phonetic_khmer_latin(text: str) -> str:
    """Normalize common Khmer-to-English romanization spelling variants (ai/ay, ei/ey, ph/p, kh/k, spaces)."""
    s = text.lower().strip()
    s = re.sub(r'ai', 'ay', s)
    s = re.sub(r'ei', 'ey', s)
    s = re.sub(r'ou', 'u', s)
    s = re.sub(r'oo', 'u', s)
    s = re.sub(r'ph', 'p', s)
    s = re.sub(r'th', 't', s)
    s = re.sub(r'kh', 'k', s)
    s = re.sub(r'chh', 'ch', s)
    return re.sub(r'\s+', '', s)

def clean_phone(val: Any) -> str:
    """Normalize phone numbers to the last 8 digits for fast hash matching."""
    if pd.isna(val) or val is None:
        return ""
    s = str(val).split('.')[0].strip()
    digits = ''.join(filter(str.isdigit, s))
    return digits[-8:] if len(digits) >= 8 else digits

def extract_place_id(url: Any) -> str:
    if pd.isna(url) or url is None:
        return ""
    m = re.search(r'query_place_id=([^&]+)', str(url))
    return m.group(1).strip() if m else ""

def extract_lead_coords(lead_row: pd.Series, lead_cols: Dict[str, str]) -> Tuple[Optional[float], Optional[float]]:
    """Extract valid Cambodia coordinates from separate lat/lng columns or combined google_coordinates."""
    lat_val = lead_row.get(lead_cols.get('lat', ''))
    lng_val = lead_row.get(lead_cols.get('lng', ''))
    try:
        if pd.notnull(lat_val) and pd.notnull(lng_val):
            lat = float(lat_val)
            lng = float(lng_val)
            if 9.0 <= lat <= 15.0 and 102.0 <= lng <= 108.0:
                return lat, lng
    except Exception:
        pass

    comb_col = lead_cols.get('combined_coords')
    if comb_col and pd.notnull(lead_row.get(comb_col)):
        parts = [p.strip() for p in str(lead_row.get(comb_col)).split(',')]
        if len(parts) == 2:
            try:
                lat, lng = float(parts[0]), float(parts[1])
                if 9.0 <= lat <= 15.0 and 102.0 <= lng <= 108.0:
                    return lat, lng
            except Exception:
                pass
    return None, None

def haversine_distance(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    R = 6371000.0
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    delta_phi = math.radians(lat2 - lat1)
    delta_lambda = math.radians(lon2 - lon1)

    a = (math.sin(delta_phi / 2.0) ** 2 +
         math.cos(phi1) * math.cos(phi2) * math.sin(delta_lambda / 2.0) ** 2)
    return R * (2.0 * math.atan2(math.sqrt(a), math.sqrt(1.0 - a)))

def resolve_column(df: pd.DataFrame, possible_names: List[str]) -> Optional[str]:
    if df is None or df.empty:
        return None
    cols_lower = {str(c).lower().strip(): str(c) for c in df.columns}
    for name in possible_names:
        nl = name.lower().strip()
        if nl in cols_lower:
            return cols_lower[nl]
    return None

def filter_cambodia_crm(crm_df: pd.DataFrame, crm_cols: Dict[str, str], country_code: str = "KH") -> pd.DataFrame:
    """Filter out non-Cambodia rows (e.g., MMR-, LAO-) to save RAM and avoid false matches."""
    if crm_df.empty or not country_code or country_code.upper() != "KH":
        return crm_df
    df = crm_df.copy()
    mask = pd.Series(True, index=df.index)
    be_col = crm_cols.get('backend_id')
    if be_col and be_col in df.columns:
        be_vals = df[be_col].fillna('').astype(str).str.upper()
        mask &= ~be_vals.str.startswith(('MMR-', 'LAO-', 'MYA-'))
    lat_col = crm_cols.get('lat')
    lng_col = crm_cols.get('lng')
    if lat_col and lng_col and lat_col in df.columns and lng_col in df.columns:
        lats = pd.to_numeric(df[lat_col], errors='coerce')
        lngs = pd.to_numeric(df[lng_col], errors='coerce')
        has_geo = lats.notna() & lngs.notna()
        in_kh_box = (~has_geo) | (lats.between(9.0, 15.0) & lngs.between(102.0, 108.0))
        mask &= in_kh_box
    return df[mask].reset_index(drop=True)


BRANCH_LANDMARK_TOKENS = {
    'ifl', 'bkk', 'bkk1', 'bkk2', 'bkk3', 'tk', 'ttp', 'rupp', 'ocic',
    'aeon', 'aeon1', 'aeon2', 'aeon3', 'eden', 'bridge', 'kramuon', 'sar',
    'angkor', 'apsara', 'takhmao', 'kampot', 'bavet', 'poipet', 'olympia',
    'kbal', 'thnal', 'chbar', 'ampov', 'boeng', 'snor', 'sen', 'sok'
}

def extract_brand_branch_key(text: Any) -> str:
    """Extract a clean '(brand, branch)' signature for bilingual chains with CJK subtitles.
    Example:
      'Hero Tea - 英歌魂 IFL' -> 'hero tea|ifl'
      'Hero Tea-英歌魂潮汕功夫奶茶 (IFL)' -> 'hero tea|ifl'
    """
    if pd.isna(text) or text is None:
        return ""
    s = str(text).strip().replace("’", "'").replace("‘", "'").replace("（", "(").replace("）", ")")
    if not s:
        return ""

    paren_parts = re.findall(r'\(([^)]+)\)', s)
    no_paren = re.sub(r'\([^)]*\)', ' ', s).strip()

    # English tokens outside parentheses
    eng_tokens = [t for t in re.findall(r'[a-zA-Z0-9]+', no_paren.lower()) if t not in {'co', 'ltd', 'inc', 'cambodia', 'kh', 'branch'}]
    branch = ""
    brand_tokens = eng_tokens

    if paren_parts:
        raw_branch = normalize_cambodian_text(paren_parts[-1])
        if raw_branch:
            branch = raw_branch
    elif len(eng_tokens) >= 2 and eng_tokens[-1] in BRANCH_LANDMARK_TOKENS:
        branch = eng_tokens[-1]
        brand_tokens = eng_tokens[:-1]

    brand_clean = " ".join(brand_tokens).strip()
    if len(brand_clean) >= 4 and len(branch) >= 2:
        return f"{brand_clean}|{branch}"
    return ""

def build_crm_index(crm_df: pd.DataFrame, crm_cols: Dict[str, str]) -> Dict[str, Any]:
    """Pre-index CRM data (GRID, Phone, Normalized Name, Name Variants, Spatial KDTree)."""
    grid_col = crm_cols.get('grid')
    phone_col = crm_cols.get('phone')
    name_col = crm_cols.get('name')
    lat_col = crm_cols.get('lat')
    lng_col = crm_cols.get('lng')

    grid_map: Dict[str, int] = {}
    if grid_col and grid_col in crm_df.columns:
        for idx, val in crm_df[grid_col].items():
            if pd.notna(val):
                g = str(val).strip().upper()
                if g and g not in grid_map:
                    grid_map[g] = idx

    phone_map: Dict[str, int] = {}
    if phone_col and phone_col in crm_df.columns:
        for idx, val in crm_df[phone_col].items():
            ph = clean_phone(val)
            if len(ph) >= 8 and ph not in phone_map:
                phone_map[ph] = idx

    norm_names: List[str] = []
    name_variants_list: List[List[str]] = []
    name_map: Dict[str, int] = {}
    brand_branch_map: Dict[str, int] = {}
    if name_col and name_col in crm_df.columns:
        for idx, val in crm_df[name_col].items():
            nn = normalize_cambodian_text(val)
            norm_names.append(nn)
            name_variants_list.append(extract_name_variants(val))
            if len(nn) >= 4 and strip_generic_words(nn) and nn not in name_map:
                name_map[nn] = idx
            bb_key = extract_brand_branch_key(val)
            if bb_key and bb_key not in brand_branch_map:
                brand_branch_map[bb_key] = idx
    else:
        norm_names = [""] * len(crm_df)
        name_variants_list = [[] for _ in range(len(crm_df))]

    kd_tree = None
    geo_row_indices = np.array([], dtype=int)
    crm_lats = np.full(len(crm_df), np.nan)
    crm_lngs = np.full(len(crm_df), np.nan)

    if lat_col and lng_col and lat_col in crm_df.columns and lng_col in crm_df.columns:
        crm_lats = pd.to_numeric(crm_df[lat_col], errors='coerce').to_numpy()
        crm_lngs = pd.to_numeric(crm_df[lng_col], errors='coerce').to_numpy()
        valid_mask = (~np.isnan(crm_lats)) & (~np.isnan(crm_lngs)) & (crm_lats >= 9.0) & (crm_lats <= 15.0) & (crm_lngs >= 102.0) & (crm_lngs <= 108.0)
        geo_row_indices = np.where(valid_mask)[0]
        if HAS_SCIPY and len(geo_row_indices) > 0:
            coords_rad = np.radians(np.column_stack((crm_lats[geo_row_indices], crm_lngs[geo_row_indices])))
            kd_tree = cKDTree(coords_rad)

    return {
        "grid_map": grid_map,
        "phone_map": phone_map,
        "name_map": name_map,
        "brand_branch_map": brand_branch_map,
        "norm_names": norm_names,
        "name_variants": name_variants_list,
        "kd_tree": kd_tree,
        "geo_row_indices": geo_row_indices,
        "crm_lats": crm_lats,
        "crm_lngs": crm_lngs
    }

def build_apify_index(df_apify: Optional[pd.DataFrame], apify_cols: Dict[str, str]) -> Dict[str, Any]:
    """Pre-index Apify rows by GRID and Google Place ID for fast, accurate candidate selection."""
    if df_apify is None or df_apify.empty:
        return {"grid_map": {}, "place_map": {}}

    grid_col = apify_cols.get('grid')
    url_col = apify_cols.get('url_x')

    grid_map: Dict[str, List[int]] = {}
    if grid_col and grid_col in df_apify.columns:
        for idx, val in df_apify[grid_col].items():
            if pd.notna(val):
                g = str(val).strip()
                if g:
                    grid_map.setdefault(g, []).append(idx)

    place_map: Dict[str, int] = {}
    if url_col and url_col in df_apify.columns:
        for idx, val in df_apify[url_col].items():
            pid = extract_place_id(val)
            if pid and pid not in place_map:
                place_map[pid] = idx

    return {"grid_map": grid_map, "place_map": place_map}

def score_pair(v1: str, v2: str, allow_phonetic: bool = False) -> float:
    if not v1 or not v2:
        return 0.0
    if v1 == v2:
        return 1.0

    # Strip generic stopwords ("cafe", "coffee", "toul kork", "bkk", etc.)
    d1 = strip_generic_words(v1)
    d2 = strip_generic_words(v2)
    if not d1 or not d2:
        return 0.0

    if HAS_RAPIDFUZZ:
        base = max(
            fuzz.token_sort_ratio(d1, d2),
            fuzz.ratio(d1, d2)
        ) / 100.0
    else:
        from difflib import SequenceMatcher
        base = SequenceMatcher(None, d1, d2).ratio()

    if allow_phonetic and len(d1) >= 5 and len(d2) >= 5:
        p1 = phonetic_khmer_latin(d1)
        p2 = phonetic_khmer_latin(d2)
        if len(p1) >= 5 and len(p2) >= 5:
            if p1 == p2:
                return 1.0
            if HAS_RAPIDFUZZ:
                p_score = fuzz.ratio(p1, p2) / 100.0
            else:
                from difflib import SequenceMatcher
                p_score = SequenceMatcher(None, p1, p2).ratio()
            base = max(base, p_score)

    return base

def find_crm_matches(
    lead_row: pd.Series,
    crm_df: pd.DataFrame,
    lead_cols: Dict[str, str],
    crm_cols: Dict[str, str],
    crm_index: Dict[str, Any],
    radius_meters: float = 150.0,
    p4_threshold: float = 0.75,
    p3_threshold: float = 0.50,
    city_branch_radius_meters: float = 5000.0
) -> Tuple[str, float, Optional[pd.Series], str]:
    # 1. High-speed O(1) GRID match
    lead_grid = str(lead_row.get(lead_cols.get('grid', ''), '')).strip().upper()
    if lead_grid and lead_grid in crm_index['grid_map']:
        crm_idx = crm_index['grid_map'][lead_grid]
        return "P4 — Duplicate", 100.0, crm_df.iloc[crm_idx], f"Exact GRID match ({lead_grid})"

    # 2. High-speed O(1) Phone match
    lead_phone = clean_phone(lead_row.get(lead_cols.get('phone', '')))
    if lead_phone and lead_phone in crm_index['phone_map']:
        crm_idx = crm_index['phone_map'][lead_phone]
        return "P4 — Duplicate", 100.0, crm_df.iloc[crm_idx], f"Exact Phone match ({lead_phone})"

    # 3. High-speed O(1) Normalized Full-Name match (ignores brackets/hyphens)
    # Fixes "Coffee Plus - Angkor" vs "Coffee Plus (Angkor)"
    raw_lead_name = lead_row.get(lead_cols.get('name', ''), '')
    lead_name = normalize_cambodian_text(raw_lead_name)
    if not lead_name:
        return "P2 — Please Check", 0.0, None, "No Apify result or no category found"

    if len(lead_name) >= 5 and lead_name in crm_index['name_map']:
        crm_idx = crm_index['name_map'][lead_name]
        return "P4 — Duplicate", 100.0, crm_df.iloc[crm_idx], "Exact Normalized Name match"

    # 3b. High-speed O(1) Brand + Branch signature match
    # Catches "Hero Tea - 英歌魂 IFL" == "Hero Tea-英歌魂潮汕功夫奶茶 (IFL)"
    bb_lead_key = extract_brand_branch_key(raw_lead_name)
    if bb_lead_key and bb_lead_key in crm_index.get('brand_branch_map', {}):
        crm_idx = crm_index['brand_branch_map'][bb_lead_key]
        return "P4 — Duplicate", 100.0, crm_df.iloc[crm_idx], "Exact Brand + Branch match"

    lead_variants = extract_name_variants(raw_lead_name)
    lead_lat, lead_lng = extract_lead_coords(lead_row, lead_cols)
    has_coords = (lead_lat is not None) and (lead_lng is not None)

    best_score = 0.0
    best_crm_idx: Optional[int] = None
    match_reason = "No CRM Match"

    if has_coords:
        search_radius = max(radius_meters, city_branch_radius_meters)
        if crm_index['kd_tree'] is not None:
            rad = search_radius / 6371000.0
            tree_hits = crm_index['kd_tree'].query_ball_point(np.radians([lead_lat, lead_lng]), r=rad)
            candidate_indices = crm_index['geo_row_indices'][tree_hits]
        else:
            candidate_indices = crm_index['geo_row_indices']

        lead_nums = set(re.findall(r'\d{2,}', lead_name))

        for crm_idx in candidate_indices:
            c_lat = crm_index['crm_lats'][crm_idx]
            c_lng = crm_index['crm_lngs'][crm_idx]
            dist_m = haversine_distance(lead_lat, lead_lng, c_lat, c_lng)
            if dist_m > search_radius:
                continue

            crm_name = crm_index['norm_names'][crm_idx]
            if not crm_name:
                continue

            # Compare full names + bilingual/core brand variants
            allow_phonetic = (dist_m <= radius_meters)
            score = score_pair(lead_name, crm_name, allow_phonetic=allow_phonetic)

            if dist_m <= radius_meters:
                crm_vars = crm_index['name_variants'][crm_idx]
                for lv in lead_variants:
                    for cv in crm_vars:
                        v_score = score_pair(lv, cv, allow_phonetic=True)
                        if v_score > score:
                            score = v_score

            # Rule A: Ultra-close proximity (<= 50m) + shared brand number (e.g., "555" in Khmer vs English)
            if dist_m <= 50.0 and lead_nums:
                crm_nums = set(re.findall(r'\d{2,}', crm_name))
                if lead_nums & crm_nums:
                    score = max(score, 0.90)
                    reason_detail = f"Geo ({int(dist_m)}m) + Brand Number Match"
                else:
                    reason_detail = f"Proximity ({int(dist_m)}m)"
            else:
                reason_detail = f"Proximity ({int(dist_m)}m)"

            # Rule B: Local radius check (<= proximity_radius)
            if dist_m <= radius_meters:
                if score > best_score:
                    best_score = score
                    best_crm_idx = int(crm_idx)
                    match_reason = reason_detail
            # Rule C: City-wide branch fallback (<= 5,000m) when full name+branch OR translated core name >= 90%
            elif dist_m <= city_branch_radius_meters:
                city_score = score
                crm_vars = crm_index['name_variants'][crm_idx]
                for lv in lead_variants:
                    for cv in crm_vars:
                        v_sc = score_pair(lv, cv, allow_phonetic=False)
                        if v_sc > city_score:
                            city_score = v_sc
                if city_score >= 0.90 and city_score > best_score:
                    best_score = city_score
                    best_crm_idx = int(crm_idx)
                    match_reason = f"City-wide Branch Match ({int(dist_m)}m)"

    if best_crm_idx is not None:
        matched_row = crm_df.iloc[best_crm_idx]
        if best_score >= p4_threshold:
            return "P4 — Duplicate", best_score * 100.0, matched_row, f"Name ≥ {int(p4_threshold*100)}% ({match_reason})"
        elif best_score >= p3_threshold:
            return "P3 — Potential Match", best_score * 100.0, matched_row, f"Name {int(p3_threshold*100)}–{int(p4_threshold*100)-1}% ({match_reason})"

    return "No CRM Match", 0.0, None, "No CRM match above threshold"

def find_best_apify_row(
    lead_row: pd.Series,
    grid_val: Any,
    df_apify: Optional[pd.DataFrame],
    lead_cols: Dict[str, str],
    apify_cols: Dict[str, str],
    apify_index: Dict[str, Any]
) -> Optional[pd.Series]:
    """Match Apify result using Google Place ID first, then best name/phone match within the same GRID."""
    if df_apify is None or df_apify.empty:
        return None

    # 1. Exact Google Place ID match
    gid_col = lead_cols.get('google_id')
    if gid_col and pd.notnull(lead_row.get(gid_col)):
        g_id = str(lead_row.get(gid_col)).strip()
        if g_id and g_id in apify_index['place_map']:
            return df_apify.loc[apify_index['place_map'][g_id]]

    # 2. Match by GRID and pick best-scoring candidate (not blindly iloc[0])
    g_key = str(grid_val).strip()
    cand_indices = apify_index['grid_map'].get(g_key, [])
    if cand_indices:
        if len(cand_indices) == 1:
            return df_apify.loc[cand_indices[0]]

        lead_norm = normalize_cambodian_text(lead_row.get(lead_cols.get('name', ''), ''))
        lead_ph = clean_phone(lead_row.get(lead_cols.get('phone', '')))
        title_col = apify_cols.get('title')
        phone_col = apify_cols.get('phone')

        best_idx = cand_indices[0]
        best_sim = -1.0
        for c_idx in cand_indices:
            c_row = df_apify.loc[c_idx]
            if lead_ph and phone_col and clean_phone(c_row.get(phone_col)) == lead_ph:
                return c_row
            c_title = normalize_cambodian_text(c_row.get(title_col, '')) if title_col else ""
            sim = score_pair(lead_norm, c_title, allow_phonetic=True) if (lead_norm and c_title) else 0.0
            if sim > best_sim:
                best_sim = sim
                best_idx = c_idx
        return df_apify.loc[best_idx]

    # 3. Fallback: input_url substring match
    if apify_cols.get('input_url'):
        lead_name_str = str(lead_row.get(lead_cols.get('name', ''), '')).strip().lower()
        if len(lead_name_str) >= 4:
            matched_rows = df_apify[df_apify[apify_cols['input_url']].astype(str).str.lower().str.contains(re.escape(lead_name_str), na=False)]
            if not matched_rows.empty:
                return matched_rows.iloc[0]

    return None

def validate_apify_status(
    apify_row: Optional[pd.Series],
    apify_cols: Dict[str, str],
    valid_categories: List[str]
) -> Tuple[str, str]:
    if apify_row is None:
        return "P2 — Please Check", "No Apify result or no category found"

    cat_vals = []
    if apify_cols.get('category') and apify_cols['category'] in apify_row:
        if pd.notnull(apify_row[apify_cols['category']]):
            cat_vals.append(str(apify_row[apify_cols['category']]).lower())

    for col in apify_row.index:
        if str(col).startswith('categories/') or str(col) in ['categoryName', 'categories']:
            if pd.notnull(apify_row[col]):
                cat_vals.append(str(apify_row[col]).lower())

    combined_cats = " ".join(cat_vals).strip()

    perm_closed = str(apify_row.get(apify_cols.get('perm_closed', ''), '')).lower() in ['true', '1', 'yes']
    temp_closed = str(apify_row.get(apify_cols.get('temp_closed', ''), '')).lower() in ['true', '1', 'yes']

    if perm_closed or temp_closed:
        return "Business Closed", "Apify: Google confirms permanently/temporarily closed"

    if not combined_cats:
        return "P2 — Please Check", "No Apify result or no category found"

    is_eligible = any(cat in combined_cats for cat in valid_categories)
    if is_eligible:
        return "P1 — New", "No CRM match, Apify-confirmed restaurant"
    else:
        return "Wrong Target Group", f"Apify: category not food-delivery eligible ({combined_cats[:40]})"

def export_to_excel(df_results: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    if not HAS_OPENPYXL:
        df_results.to_csv(output, index=False)
        return output.getvalue()

    wb = Workbook()
    fill_p1 = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    fill_p4 = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    fill_p3 = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    fill_p2 = PatternFill(start_color="E0E0E0", end_color="E0E0E0", fill_type="solid")
    header_fill = PatternFill(start_color="D70F64", end_color="D70F64", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    ws_all = wb.active
    ws_all.title = "Classified Leads"
    headers = list(df_results.columns)
    ws_all.append(headers)

    for col_num in range(1, len(headers) + 1):
        cell = ws_all.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font

    for _, row in df_results.iterrows():
        ws_all.append(list(row))
        curr_row = ws_all.max_row
        lbl = str(row.get('Final Classification', ''))
        target_cell = ws_all.cell(row=curr_row, column=headers.index('Final Classification') + 1)
        if "P1" in lbl:
            target_cell.fill = fill_p1
        elif "P4" in lbl:
            target_cell.fill = fill_p4
        elif "P3" in lbl:
            target_cell.fill = fill_p3
        elif "P2" in lbl or "Closed" in lbl or "Wrong" in lbl:
            target_cell.fill = fill_p2

    sheets_config = [
        ("✅ P1 — New", df_results[df_results['Final Classification'] == "P1 — New"]),
        ("🔴 P4 — Duplicate", df_results[df_results['Final Classification'] == "P4 — Duplicate"]),
        ("🟡 P3 — Potential", df_results[df_results['Final Classification'] == "P3 — Potential Match"]),
        ("⚪ P2 — Please Check", df_results[df_results['Final Classification'] == "P2 — Please Check"]),
        ("⚠️ Closed & Wrong TG", df_results[df_results['Final Classification'].isin(["Business Closed", "Wrong Target Group"])])
    ]

    for title, sub_df in sheets_config:
        ws = wb.create_sheet(title=title)
        ws.append(headers)
        for col_num in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=col_num)
            c.fill = header_fill
            c.font = header_font
        for _, r in sub_df.iterrows():
            ws.append(list(r))

    wb.save(output)
    return output.getvalue()

# Sidebar Configuration
st.sidebar.title("⚙️ Settings")
country_filter = st.sidebar.text_input("Country Code Filter", "KH")
p3_threshold = st.sidebar.slider("P3 Potential Match starts at (%)", 40, 80, 50, 5) / 100.0
p4_threshold = st.sidebar.slider("P4 Duplicate starts at (%)", 60, 95, 75, 5) / 100.0
proximity_radius = st.sidebar.slider("Local GPS Proximity Radius (Meters)", 50, 1000, 150, 25)
city_branch_radius = st.sidebar.slider("City-Wide Branch Match Radius (Meters)", 1000, 10000, 5000, 500)

default_categories = [
    # English & General
    "restaurant", "cafe", "coffee", "bakery", "food", "noodle", "fast food",
    "bubble tea", "bistro", "pub", "canteen", "eatery", "diner", "food court",
    "food stall", "bar", "dessert", "beverage", "drink", "kitchen", "grill",
    "khmer", "asian", "chinese", "japanese", "korean", "thai", "vietnamese",
    "indian", "italian", "french", "western", "seafood", "bbq", "barbecue",
    "hot pot", "sushi", "ramen", "pizza", "burger", "steak", "chicken",
    "rice", "tea", "boba", "ice cream", "pastry", "donut", "sandwich",
    "soup", "lok lak", "nom banh chok", "prahok", "kway teow", "deli", "cake",

    # Khmer Categories
    "ភោជនីយដ្ឋាន", "ហាង​កាហ្វេ", "ហាងលក់ភេសជ្ជៈ", "អាហារដ្ឋាន",
    "កន្លែង​លក់​​អាហារ", "ផ្ទះបាយ", "អាហារ​​ពេល​ល្ងាច", "ខេធើរីង",
    "ហាង​លក់​ការ៉េម", "បា​តូច", "សេវា​ដឹកជញ្ជូន​ភីហ្សា", "ហាង​លក់​បង្អែម",

    # Chinese Categories
    "餐馆", "中餐馆", "烧烤", "火锅", "火锅店", "咖啡", "咖啡店",
    "珍珠奶茶", "珍珠奶茶店", "糕餅店", "海鲜", "烧烤吧", "猫咪咖啡馆"
]
fnb_categories_input = st.sidebar.text_area("Eligible F&B Categories", ", ".join(default_categories))
valid_categories_list = [c.strip().lower() for c in fnb_categories_input.split(",") if c.strip()]

st.markdown('<p class="main-title">🎯 Sales Ops · Lead Classifier</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-title"><b>Delivery Hero / foodpanda Cambodia</b> · Digital Sales APAC — Phnom Penh & Provinces</p>', unsafe_allow_html=True)

if APP_PASSWORD:
    pwd_input = st.sidebar.text_input("🔑 App Password", type="password")
    if pwd_input != APP_PASSWORD:
        st.info("🔒 Please enter the correct password in the sidebar to access the classifier tool.")
        st.stop()

tab1, tab2, tab3, tab4 = st.tabs([
    "📊 Classify Leads",
    "🔗 Generate Apify URLs & Add GRID",
    "🏢 SF Account Audit",
    "📖 How to Use"
])

with tab1:
    with st.expander("📎 How to get your files — click to expand", expanded=False):
        exp_col1, exp_col2 = st.columns(2)
        with exp_col1:
            st.markdown("**Step 1 · Leads file (Salesforce)**")
            st.link_button(
                "Open Leads Report →",
                "https://deliveryhero.lightning.force.com/lightning/r/Report/00ObO000008clm5UAA/view?",
                use_container_width=True
            )
        with exp_col2:
            st.markdown("**Step 2 · CRM Export (Salesforce)**")
            st.link_button(
                "Open Cambodia CRM Report →",
                "https://deliveryhero.lightning.force.com/lightning/r/Report/00ObO000008cmAHUAY/view?queryScope=userFolders",
                use_container_width=True
            )
        st.info(
            "🔗 **For Apify Results:** go to the **Generate Apify URLs** tab → "
            "Step 1 generates your URLs + paste into Apify + Step 2 adds the GRID column to your Apify export automatically."
        )

    st.subheader("1. Upload Input Files")
    col1, col2, col3 = st.columns(3)

    with col1:
        leads_file = st.file_uploader("1️⃣ SF Leads File (.xlsx / .csv)", type=["xlsx", "csv"], key="leads")
    with col2:
        apify_file = st.file_uploader("2️⃣ Apify Results File (.xlsx / .csv)", type=["xlsx", "csv"], key="apify")
        if 'enriched_apify_df' in st.session_state:
            st.success("✅ Target file auto-loaded from Tab 2!")
        elif 'generated_urls_df' in st.session_state:
            st.info("ℹ️ Generated URLs auto-loaded from Tab 2.")
    with col3:
        crm_file = st.file_uploader("3️⃣ CRM All Accounts (.xlsx / .csv)", type=["xlsx", "csv"], key="crm")

    if st.button("🚀 Run Lead Classification", type="primary", use_container_width=True):
        if not leads_file or not crm_file:
            st.error("Please upload at least the **Leads File** and the **CRM All Accounts File** to proceed.")
        else:
            with st.spinner("Classifying leads..."):
                try:
                    df_leads = pd.read_excel(leads_file) if leads_file.name.endswith('.xlsx') else pd.read_csv(leads_file, low_memory=False)
                    df_crm = pd.read_excel(crm_file) if crm_file.name.endswith('.xlsx') else pd.read_csv(crm_file, low_memory=False)

                    df_apify = None
                    if 'enriched_apify_df' in st.session_state:
                        df_apify = st.session_state['enriched_apify_df']
                    elif apify_file:
                        df_apify = pd.read_excel(apify_file) if apify_file.name.endswith('.xlsx') else pd.read_csv(apify_file, low_memory=False)
                    elif 'generated_urls_df' in st.session_state:
                        df_apify = st.session_state['generated_urls_df']

                    if df_apify is not None and 'countryCode' in df_apify.columns and country_filter:
                        df_apify = df_apify[df_apify['countryCode'].astype(str).str.upper() == country_filter.upper()].copy()

                    lead_cols = {
                        'grid': resolve_column(df_leads, ['GRID', 'Lead ID', 'Id']),
                        'name': resolve_column(df_leads, ['Company / Account', 'Company', 'Lead Name', 'Name']),
                        'phone': resolve_column(df_leads, ['Phone', 'Telephone', 'Mobile']),
                        'google_id': resolve_column(df_leads, ['google_id', 'google_platform_id', 'Place ID']),
                        'street': resolve_column(df_leads, ['Street / Street No.', 'Street', 'Address']),
                        'sangkat': resolve_column(df_leads, ['Sangkat / Khan / Province', 'Sangkat', 'District', 'City']),
                        'lat': resolve_column(df_leads, ['Coordinates (Latitude)', 'google_latitude', 'Latitude', 'Lat']),
                        'lng': resolve_column(df_leads, ['Coordinates (Longitude)', 'google_longitude', 'Longitude', 'Lng']),
                        'combined_coords': resolve_column(df_leads, ['google_coordinates', 'egets_coordinates'])
                    }

                    crm_cols = {
                        'grid': resolve_column(df_crm, ['GRID', 'Account ID', 'Id']),
                        'backend_id': resolve_column(df_crm, ['Backend ID']),
                        'name': resolve_column(df_crm, ['Account Name', 'Name']),
                        'phone': resolve_column(df_crm, ['Phone', 'Telephone', 'Mobile']),
                        'sangkat': resolve_column(df_crm, ['Sangkat / Khan', 'Sangkat', 'District']),
                        'lat': resolve_column(df_crm, ['Coordinates (Latitude)', 'Latitude', 'Lat']),
                        'lng': resolve_column(df_crm, ['Coordinates (Longitude)', 'Longitude', 'Lng'])
                    }

                    df_crm = filter_cambodia_crm(df_crm, crm_cols, country_filter)
                    crm_index = build_crm_index(df_crm, crm_cols)

                    apify_cols = {}
                    if df_apify is not None:
                        apify_cols = {
                            'grid': resolve_column(df_apify, ['GRID', 'lead_grid', 'Input_GRID']),
                            'title': resolve_column(df_apify, ['title', 'name', 'Company Name']),
                            'phone': resolve_column(df_apify, ['phone', 'Phone']),
                            'url_x': resolve_column(df_apify, ['url_x', 'url', 'google_link']),
                            'input_url': resolve_column(df_apify, ['inputStartUrl', 'inputUrl', 'searchUrl', 'url', 'input_url', 'startUrl', 'query', 'url/url', 'input/url', 'Search Query']),
                            'category': resolve_column(df_apify, ['categoryName', 'category']),
                            'perm_closed': resolve_column(df_apify, ['permanentlyClosed', 'permanently_closed']),
                            'temp_closed': resolve_column(df_apify, ['temporarilyClosed', 'temporarily_closed'])
                        }
                    apify_index = build_apify_index(df_apify, apify_cols)

                    results = []
                    for idx, lead_row in df_leads.iterrows():
                        grid_val = lead_row.get(lead_cols.get('grid', ''), f"GRID_{idx}")

                        crm_label, score, match_acc, match_reason = find_crm_matches(
                            lead_row, df_crm, lead_cols, crm_cols, crm_index,
                            radius_meters=proximity_radius,
                            p4_threshold=p4_threshold,
                            p3_threshold=p3_threshold,
                            city_branch_radius_meters=city_branch_radius
                        )

                        final_label = crm_label
                        reason = match_reason
                        matched_crm_name = match_acc.get(crm_cols.get('name', ''), '') if match_acc is not None else ""
                        matched_crm_grid = match_acc.get(crm_cols.get('grid', ''), '') if match_acc is not None else ""

                        if crm_label == "No CRM Match":
                            apify_match_row = find_best_apify_row(
                                lead_row, grid_val, df_apify, lead_cols, apify_cols, apify_index
                            )
                            apify_label, apify_reason = validate_apify_status(apify_match_row, apify_cols, valid_categories_list)
                            final_label = apify_label
                            reason = apify_reason

                        res_row = lead_row.to_dict()
                        res_row['Final Classification'] = final_label
                        res_row['Classification Reason'] = reason
                        res_row['Match Score (%)'] = round(score, 1)
                        res_row['Matched CRM Account Name'] = matched_crm_name
                        res_row['Matched CRM GRID'] = matched_crm_grid
                        results.append(res_row)

                    out_df = pd.DataFrame(results)

                    st.divider()
                    st.subheader("Classification Results Summary")

                    m1, m2, m3, m4, m5 = st.columns(5)
                    m1.metric("Total Leads", len(out_df))
                    m2.metric("✅ P1 — New", len(out_df[out_df['Final Classification'] == "P1 — New"]))
                    m3.metric("🔴 P4 — Duplicate", len(out_df[out_df['Final Classification'] == "P4 — Duplicate"]))
                    m4.metric("🟡 P3 — Potential", len(out_df[out_df['Final Classification'] == "P3 — Potential Match"]))
                    m5.metric("⚪ P2 / Closed", len(out_df[out_df['Final Classification'].isin(["P2 — Please Check", "Business Closed", "Wrong Target Group"])]))

                    st.dataframe(out_df, use_container_width=True)

                    excel_bytes = export_to_excel(out_df)
                    st.download_button(
                        label="📥 Download Excel Report",
                        data=excel_bytes,
                        file_name="Cambodia_Classified_Leads_Report.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary"
                    )

                except Exception as e:
                    st.error(f"Error during classification: {str(e)}")

with tab2:
    st.markdown("## Step 1 · Generate URLs")
    st.caption("Upload your leads file to generate search URLs for Apify.")

    step1_file = st.file_uploader("Upload leads file (.xlsx or .csv)", type=["xlsx", "csv"], key="step1_upload")

    if step1_file:
        df_step1 = pd.read_excel(step1_file) if step1_file.name.endswith('.xlsx') else pd.read_csv(step1_file)

        grid_col = resolve_column(df_step1, ['GRID', 'Lead ID', 'Id'])
        name_col = resolve_column(df_step1, ['Company / Account', 'Company', 'Lead Name', 'Name'])
        sangkat_col = resolve_column(df_step1, ['Sangkat / Khan / Province', 'Sangkat', 'District', 'City', 'Street'])

        if name_col:
            generated_data = []
            for idx, row in df_step1.iterrows():
                grid_val = row.get(grid_col, f"GRID_{idx}") if grid_col else f"GRID_{idx}"
                name_val = str(row.get(name_col, '')).strip()

                sangkat_raw = row.get(sangkat_col, '') if sangkat_col else ""
                sangkat_val = "" if pd.isna(sangkat_raw) or str(sangkat_raw).lower() == 'nan' else str(sangkat_raw).strip()

                full_query = f"{name_val} {sangkat_val} Cambodia".strip()
                full_query = re.sub(r'\s+', ' ', full_query)

                encoded_q = urllib.parse.quote(full_query)
                google_url = f"https://www.google.com/maps/search/?api=1&query={encoded_q}"

                generated_data.append({
                    "GRID": grid_val,
                    "Company Name": name_val,
                    "Search Query": full_query,
                    "url": google_url
                })

            df_generated = pd.DataFrame(generated_data)
            st.session_state['generated_urls_df'] = df_generated
            st.success(f"Generated {len(df_generated)} URLs.")
            st.dataframe(df_generated, use_container_width=True)

            generated_targets_text = "\n".join(df_generated["url"].tolist())
            st.text_area("Generated targets", value=generated_targets_text, height=200)

            csv_data = df_generated.to_csv(index=False).encode('utf-8')
            st.download_button(
                "📥 Download Generated URLs CSV (Upload to Apify)",
                data=csv_data,
                file_name="Apify_Generated_URLs.csv",
                mime="text/csv",
                type="primary"
            )

    st.divider()
    st.markdown("## Step 2 · Add GRID to your Apify Export")
    st.caption("After running Apify, upload your export here. The tool matches each row via `inputStartUrl` and adds a `GRID` column.")

    if 'generated_urls_df' in st.session_state:
        num_grids = len(st.session_state['generated_urls_df'])
        st.success(f"✅ {num_grids} GRIDs ready from Step 1 above.")

    with st.expander("📂 Upload URL CSV (if you generated URLs in a previous session)", expanded=False):
        prev_url_file = st.file_uploader("Upload URL CSV file", type=["csv", "xlsx"], key="prev_urls")
        if prev_url_file:
            st.session_state['generated_urls_df'] = pd.read_excel(prev_url_file) if prev_url_file.name.endswith('.xlsx') else pd.read_csv(prev_url_file)
            st.success("Successfully loaded reference URL CSV!")

    apify_export_file = st.file_uploader("Upload Apify export (.csv or .xlsx)", type=["csv", "xlsx"], key="apify_export")

    if apify_export_file:
        if 'generated_urls_df' in st.session_state:
            df_gen_urls = st.session_state['generated_urls_df']
            df_apify_raw = pd.read_excel(apify_export_file) if apify_export_file.name.endswith('.xlsx') else pd.read_csv(apify_export_file)

            input_url_col = resolve_column(df_apify_raw, ['inputStartUrl', 'inputUrl', 'searchUrl', 'url', 'input_url', 'startUrl', 'query', 'url/url', 'input/url', 'Search Query'])

            if input_url_col:
                gen_url_col = resolve_column(df_gen_urls, ['url', 'Google Maps Search URL', 'Search Query'])
                gen_grid_col = resolve_column(df_gen_urls, ['GRID'])

                if gen_url_col and gen_grid_col:
                    merged_df = pd.merge(
                        df_apify_raw,
                        df_gen_urls[[gen_url_col, gen_grid_col]],
                        left_on=input_url_col,
                        right_on=gen_url_col,
                        how='left'
                    )
                    st.session_state['enriched_apify_df'] = merged_df
                    st.success("Successfully matched and added GRID column!")
                    st.dataframe(merged_df, use_container_width=True)

                    enriched_csv = merged_df.to_csv(index=False).encode('utf-8')
                    st.download_button(
                        "📥 Download Enriched Apify Export with GRID",
                        data=enriched_csv,
                        file_name="Apify_Export_With_GRID.csv",
                        mime="text/csv",
                        type="primary"
                    )
                else:
                    st.error("The reference URLs dataframe is missing the 'url' or 'GRID' column.")
            else:
                st.error("Could not find `inputStartUrl` in the uploaded Apify export file.")
        else:
            st.warning("Please upload or generate URLs first before attaching GRID to Apify export.")

with tab3:
    st.subheader("🏢 Salesforce CRM Internal Duplicate Audit")
    crm_audit_file = st.file_uploader("Upload CRM Accounts File", type=["xlsx", "csv"], key="crm_audit")

    if crm_audit_file and st.button("Run Internal Audit"):
        df_audit = pd.read_excel(crm_audit_file) if crm_audit_file.name.endswith('.xlsx') else pd.read_csv(crm_audit_file)
        name_col = resolve_column(df_audit, ['Account Name', 'Name', 'Company'])

        if name_col and HAS_RAPIDFUZZ:
            duplicates = []
            records = df_audit.head(400).to_dict('records')
            for i in range(len(records)):
                for j in range(i + 1, len(records)):
                    r1, r2 = records[i], records[j]
                    n1, n2 = normalize_cambodian_text(r1.get(name_col)), normalize_cambodian_text(r2.get(name_col))
                    if n1 and n2:
                        score = fuzz.token_set_ratio(n1, n2) / 100.0
                        if score >= p4_threshold:
                            duplicates.append({
                                "Account 1": r1.get(name_col),
                                "Account 2": r2.get(name_col),
                                "Similarity Score (%)": round(score * 100.0, 1)
                            })
            if duplicates:
                st.warning(f"Found {len(duplicates)} duplicate pairs!")
                st.dataframe(pd.DataFrame(duplicates), use_container_width=True)
            else:
                st.success("No duplicates found above threshold.")

with tab4:
    st.markdown("""
    ### 📖 Cambodian Lead Classifier Guide

    #### Classification Definitions
- **P1 — New:** No CRM match, Apify-confirmed restaurant
- **P2 — Please Check:** No Apify result or no category found
- **P3 — Potential Match:** Name similarity 0.50–0.74 at same location
- **P4 — Duplicate:** Name similarity ≥ 0.75 or exact GRID/Phone/Branch match
- **Business Closed:** Google confirms permanently or temporarily closed
- **Wrong Target Group:** Google Maps category is not food-delivery eligible
    """)
