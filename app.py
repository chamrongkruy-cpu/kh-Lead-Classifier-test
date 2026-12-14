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

    return list(variants)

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

def haversine_distance(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    R = 6371000.0
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    delta_phi = math.radians(lat2 - lat1)
    delta_lambda = math.radians(lon2 - lon1)

    a = (math.sin(delta_phi / 2.0) ** 2 +
         math.cos(phi1) * math.cos(phi2) * math.sin(delta_lambda / 2.0) ** 2)
    return R * (2.0 * math.atan2(math.sqrt(a), math.sqrt(1.0 - a)))

def calculate_distance(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    try:
        if HAS_GEOPY:
            return geodesic((lat1, lon1), (lat2, lon2)).meters
        return haversine_distance(lat1, lon1, lat2, lon2)
    except Exception:
        return float('inf')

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
    if name_col and name_col in crm_df.columns:
        for idx, val in crm_df[name_col].items():
            nn = normalize_cambodian_text(val)
            norm_names.append(nn)
            name_variants_list.append(extract_name_variants(val))
            if len(nn) >= 4 and nn not in name_map:
                name_map[nn] = idx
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
        "norm_names": norm_names,
        "name_variants": name_variants_list,
        "kd_tree": kd_tree,
        "geo_row_indices": geo_row_indices,
        "crm_lats": crm_lats,
        "crm_lngs": crm_lngs
    }

GENERIC_STOPWORDS = {
    'restaurant', 'cafe', 'coffee', 'tea', 'milk', 'pizza', 'burger', 'kitchen',
    'food', 'shop', 'store', 'bakery', 'bar', 'pub', 'soup', 'noodle', 'noodles',
    'rice', 'chicken', 'bbq', 'grill', 'house', 'express', 'khmer', 'cambodia',
    'phnom', 'penh', 'siem', 'reap', 'kampot', 'battambang', 'sihanoukville'
}

def strip_generic_words(s: str) -> str:
    tokens = [t for t in s.split() if t not in GENERIC_STOPWORDS]
    return " ".join(tokens)

def score_pair(v1: str, v2: str, allow_phonetic: bool = False) -> float:
    if not v1 or not v2:
        return 0.0
    if v1 == v2:
        return 1.0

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

    if allow_phonetic:
        p1 = phonetic_khmer_latin(d1)
        p2 = phonetic_khmer_latin(d2)
        if len(p1) >= 4 and len(p2) >= 4:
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
    radius_meters: float = 300.0,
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
    raw_lead_name = lead_row.get(lead_cols.get('name', ''), '')
    lead_name = normalize_cambodian_text(raw_lead_name)
    if not lead_name:
        return "P2 — Please Check", 0.0, None, "No Apify result or no category found"

    if len(lead_name) >= 5 and lead_name in crm_index['name_map']:
        crm_idx = crm_index['name_map'][lead_name]
        return "P4 — Duplicate", 100.0, crm_df.iloc[crm_idx], "Exact Normalized Name match"

    lead_variants = extract_name_variants(raw_lead_name)

    lead_lat = lead_row.get(lead_cols.get('lat', ''))
    lead_lng = lead_row.get(lead_cols.get('lng', ''))
    has_coords = pd.notnull(lead_lat) and pd.notnull(lead_lng)
    try:
        if has_coords:
            lead_lat = float(lead_lat)
            lead_lng = float(lead_lng)
            if not (9.0 <= lead_lat <= 15.0 and 102.0 <= lead_lng <= 108.0):
                has_coords = False
    except Exception:
        has_coords = False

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
            # Rule C: City-wide branch fallback (<= 5,000m) ONLY when full name+branch similarity >= 90%
            elif dist_m <= city_branch_radius_meters and score >= 0.90:
                if score > best_score:
                    best_score = score
                    best_crm_idx = int(crm_idx)
                    match_reason = f"City-wide Branch Match ({int(dist_m)}m)"

    if best_crm_idx is not None:
        matched_row = crm_df.iloc[best_crm_idx]
        if best_score >= p4_threshold:
            return "P4 — Duplicate", best_score * 100.0, matched_row, f"Name ≥ {int(p4_threshold*100)}% ({match_reason})"
        elif best_score >= p3_threshold:
            return "P3 — Potential Match", best_score * 100.0, matched_row, f"Name {int(p3_threshold*100)}–{int(p4_threshold*100)-1}% ({match_reason})"

    return "No CRM Match", 0.0, None, "No CRM match above threshold"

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
proximity_radius = st.sidebar.slider("Local GPS Proximity Radius (Meters)", 50, 1000, 300, 50)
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
valid_categories
