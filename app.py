import io
import json
import math
import re
import urllib.parse
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import streamlit as st

# Attempt optional library imports with safe fallbacks
try:
    from rapidfuzz import fuzz, process
    HAS_RAPIDFUZZ = True
except ImportError:
    HAS_RAPIDFUZZ = False

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

APP_PASSWORD = st.secrets.get("APP_PASSWORD", None)

st.set_page_config(
    page_title="Sales Ops · Cambodia Lead Classifier",
    page_icon="🎯",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Custom CSS for foodpanda / Delivery Hero Cambodia branding
st.markdown(
    """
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
""",
    unsafe_allow_html=True,
)


def normalize_cambodian_text(text: Any) -> str:
    if pd.isna(text) or text is None:
        return ""
    s = str(text).strip().lower()
    if not s:
        return ""

    noise_patterns = [
        r"\bco\.?,?\s*ltd\.?\b",
        r"\bco\.?,?\s*ltd\b",
        r"\binc\.?\b",
        r"\bexpress\b",
        r"\bcambodia\b",
        r"\bphnom\s*penh\b",
        r"\bkhmer\b",
        r"\benterprise\b",
        r"\bgroup\b",
    ]
    for pattern in noise_patterns:
        s = re.sub(pattern, "", s, flags=re.IGNORECASE)

    s = re.sub(r"[^\w\s\u1780-\u17ff]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def vectorized_haversine(
    lat1: float, lon1: float, lat2_arr: np.ndarray, lon2_arr: np.ndarray
) -> np.ndarray:
    """Fast distance calculation in meters across thousands of rows at once."""
    R = 6371000.0
    phi1 = np.radians(lat1)
    phi2 = np.radians(lat2_arr)
    dphi = np.radians(lat2_arr - lat1)
    dlambda = np.radians(lon2_arr - lon1)

    a = (
        np.sin(dphi / 2.0) ** 2
        + np.cos(phi1) * np.cos(phi2) * np.sin(dlambda / 2.0) ** 2
    )
    return R * (2.0 * np.arctan2(np.sqrt(a), np.sqrt(1.0 - a)))


def resolve_column(
    df: pd.DataFrame, possible_names: List[str]
) -> Optional[str]:
    if df is None or df.empty:
        return None
    cols_lower = {str(c).lower().strip(): str(c) for c in df.columns}
    for name in possible_names:
        nl = name.lower().strip()
        if nl in cols_lower:
            return cols_lower[nl]
    return None


def parse_apify_coords_column(
    df_apify: pd.DataFrame, apify_cols: Dict[str, str]
) -> Tuple[np.ndarray, np.ndarray]:
    """Pre-extracts latitude and longitude arrays from Apify data once."""
    n = len(df_apify)
    lats = np.full(n, np.nan)
    lngs = np.full(n, np.nan)

    lat_col = apify_cols.get("lat")
    lng_col = apify_cols.get("lng")

    if lat_col and lng_col:
        lats = pd.to_numeric(df_apify[lat_col], errors="coerce").to_numpy()
        lngs = pd.to_numeric(df_apify[lng_col], errors="coerce").to_numpy()

    loc_col = apify_cols.get("location_json")
    if loc_col and np.isnan(lats).all():
        for i, val in enumerate(df_apify[loc_col]):
            if isinstance(val, dict):
                lats[i] = val.get("lat", np.nan)
                lngs[i] = val.get("lng", np.nan)
            elif isinstance(val, str) and "{" in val:
                try:
                    parsed = json.loads(val.replace("'", '"'))
                    lats[i] = float(parsed.get("lat", np.nan))
                    lngs[i] = float(parsed.get("lng", np.nan))
                except Exception:
                    pass

    return lats, lngs


def match_lead_to_apify_fast(
    lead_name: str,
    lead_lat: Optional[float],
    lead_lng: Optional[float],
    df_apify: pd.DataFrame,
    apify_choices: Dict[int, str],
    max_radius_meters: float = 350.0,
) -> Tuple[Optional[pd.Series], str]:
    """Fast Apify matching using pre-computed text and coordinate arrays."""
    if df_apify is None or df_apify.empty or not lead_name:
        return None, "No Apify data available"

    norm_lead = normalize_cambodian_text(lead_name)
    if not norm_lead:
        return None, "Empty lead name"

    has_lead_coords = (
        lead_lat is not None
        and lead_lng is not None
        and not math.isnan(lead_lat)
        and not math.isnan(lead_lng)
    )

    candidate_indices = []

    # 1. Fast vectorized URL substring search
    if "_url_lower" in df_apify.columns and len(norm_lead) >= 3:
        url_hits = df_apify.index[
            df_apify["_url_lower"].str.contains(re.escape(norm_lead), na=False)
        ].tolist()
        candidate_indices.extend(url_hits)

    # 2. Fast C++ Fuzzy matching on pre-normalized titles
    if HAS_RAPIDFUZZ and apify_choices:
        top_matches = process.extract(
            norm_lead, apify_choices, scorer=fuzz.token_set_ratio, limit=5
        )
        for _, score, idx in top_matches:
            if score >= 75:
                candidate_indices.append(idx)

    # Deduplicate indices while preserving order
    seen = set()
    unique_indices = [x for x in candidate_indices if not (x in seen or seen.add(x))]

    if not unique_indices:
        return None, "No Apify name/query match"

    # 3. Distance check on candidates
    for idx in unique_indices:
        cand_row = df_apify.loc[idx]
        cand_lat = cand_row.get("_lat_num", np.nan)
        cand_lng = cand_row.get("_lng_num", np.nan)

        if has_lead_coords and not np.isnan(cand_lat) and not np.isnan(cand_lng):
            dist_m = vectorized_haversine(
                lead_lat, lead_lng, np.array([cand_lat]), np.array([cand_lng])
            )[0]
            if dist_m <= max_radius_meters:
                return cand_row, f"Matched within {int(dist_m)}m"
        else:
            return cand_row, "Matched (No coordinate validation)"

    return None, f"Found matching name, but outside {int(max_radius_meters)}m radius"


def find_crm_matches_fast(
    lead_row: pd.Series,
    crm_df: pd.DataFrame,
    lead_cols: Dict[str, str],
    radius_meters: float = 200.0,
    p4_threshold: float = 0.75,
    p3_threshold: float = 0.50,
) -> Tuple[str, float, Optional[pd.Series], str]:
    lead_name = normalize_cambodian_text(lead_row.get(lead_cols.get("name", "")))
    if not lead_name:
        return "P2 — Please Check", 0.0, None, "No lead name provided"

    lead_lat = lead_row.get(lead_cols.get("lat", ""))
    lead_lng = lead_row.get(lead_cols.get("lng", ""))
    lead_sangkat = normalize_cambodian_text(lead_row.get(lead_cols.get("sangkat", "")))

    has_coords = False
    try:
        if pd.notnull(lead_lat) and pd.notnull(lead_lng):
            lead_lat, lead_lng = float(lead_lat), float(lead_lng)
            has_coords = True
    except (ValueError, TypeError):
        pass

    # 1. Fast Vectorized Spatial + Sangkat Filtering
    mask = pd.Series(False, index=crm_df.index)
    dist_series = pd.Series(np.inf, index=crm_df.index)

    if has_coords and "_lat_num" in crm_df.columns:
        valid_coords = crm_df["_lat_num"].notna() & crm_df["_lng_num"].notna()
        box_mask = (
            valid_coords
            & (crm_df["_lat_num"].sub(lead_lat).abs() <= 0.015)
            & (crm_df["_lng_num"].sub(lead_lng).abs() <= 0.015)
        )
        if box_mask.any():
            dists = vectorized_haversine(
                lead_lat,
                lead_lng,
                crm_df.loc[box_mask, "_lat_num"].to_numpy(),
                crm_df.loc[box_mask, "_lng_num"].to_numpy(),
            )
            dist_series.loc[box_mask] = dists
            mask = mask | (dist_series <= radius_meters)

    if lead_sangkat and "_norm_sangkat" in crm_df.columns:
        sangkat_mask = (crm_df["_norm_sangkat"] != "") & (
            crm_df["_norm_sangkat"].str.contains(lead_sangkat, regex=False)
            | crm_df["_norm_sangkat"].apply(lambda x: x in lead_sangkat if x else False)
        )
        mask = mask | sangkat_mask

    candidates = crm_df[mask]
    if candidates.empty:
        return "No CRM Match", 0.0, None, "No CRM match above threshold"

    # 2. Fast Fuzzy Scoring on Filtered Candidates Only
    best_score = 0.0
    best_idx = None

    if HAS_RAPIDFUZZ:
        choices = {k: v for k, v in candidates["_norm_name"].to_dict().items() if v}
        if choices:
            matches = process.extract(
                lead_name, choices, scorer=fuzz.token_set_ratio, limit=5
            )
            for _, raw_score, idx in matches:
                cand_name = choices[idx]
                sort_score = fuzz.token_sort_ratio(lead_name, cand_name)
                score = max(raw_score, sort_score) / 100.0
                if score > best_score:
                    best_score = score
                    best_idx = idx
    else:
        for idx, crm_row in candidates.iterrows():
            crm_name = crm_row.get("_norm_name", "")
            if not crm_name:
                continue
            score = 1.0 if lead_name == crm_name else (0.6 if lead_name in crm_name else 0.0)
            if score > best_score:
                best_score = score
                best_idx = idx

    if best_idx is not None:
        best_match_row = crm_df.loc[best_idx]
        dist_m = dist_series.loc[best_idx]
        match_reason = (
            f"Proximity ({int(dist_m)}m)"
            if dist_m < np.inf
            else f"Sangkat Match ({best_match_row.get('_norm_sangkat', '')})"
        )

        if best_score >= p4_threshold:
            return (
                "P4 — Duplicate",
                best_score * 100.0,
                best_match_row,
                f"Name ≥ {int(p4_threshold*100)}% at same location ({match_reason})",
            )
        elif best_score >= p3_threshold:
            return (
                "P3 — Potential Match",
                best_score * 100.0,
                best_match_row,
                f"Name {int(p3_threshold*100)}–{int(p4_threshold*100)-1}% at same location ({match_reason})",
            )

    return "No CRM Match", 0.0, None, "No CRM match above threshold"


def validate_apify_status(
    apify_row: Optional[pd.Series],
    apify_cols: Dict[str, str],
    valid_categories: List[str],
) -> Tuple[str, str]:
    if apify_row is None:
        return "P2 — Please Check", "No Apify result found"

    cat_val = str(apify_row.get(apify_cols.get("category", ""), "")).lower().strip()
    perm_closed = str(apify_row.get(apify_cols.get("perm_closed", ""), "")).lower() in ["true", "1", "yes"]
    temp_closed = str(apify_row.get(apify_cols.get("temp_closed", ""), "")).lower() in ["true", "1", "yes"]

    if perm_closed or temp_closed:
        return "Business Closed", "Apify: Google confirms permanently/temporarily closed"

    if not cat_val:
        return "P2 — Please Check", "No Apify category found"

    is_eligible = any(cat in cat_val or cat_val in cat for cat in valid_categories)
    if is_eligible:
        return "P1 — New", "No CRM match, Apify-confirmed restaurant"
    else:
        return "Wrong Target Group", f"Apify: category not food-delivery eligible ({cat_val})"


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

    class_col_idx = headers.index("Final Classification") + 1

    for _, row in df_results.iterrows():
        ws_all.append(list(row))
        curr_row = ws_all.max_row
        lbl = str(row.get("Final Classification", ""))
        target_cell = ws_all.cell(row=curr_row, column=class_col_idx)

        if "P1" in lbl:
            target_cell.fill = fill_p1
        elif "P4" in lbl:
            target_cell.fill = fill_p4
        elif "P3" in lbl:
            target_cell.fill = fill_p3
        elif "P2" in lbl or "Closed" in lbl or "Wrong" in lbl:
            target_cell.fill = fill_p2

    sheets_config = [
        ("✅ P1 — New", df_results[df_results["Final Classification"] == "P1 — New"]),
        ("🔴 P4 — Duplicate", df_results[df_results["Final Classification"] == "P4 — Duplicate"]),
        ("🟡 P3 — Potential", df_results[df_results["Final Classification"] == "P3 — Potential Match"]),
        ("⚪ P2 — Please Check", df_results[df_results["Final Classification"] == "P2 — Please Check"]),
        (
            "⚠️ Closed & Wrong TG",
            df_results[
                df_results["Final Classification"].isin(
                    ["Business Closed", "Wrong Target Group"]
                )
            ],
        ),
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

st.sidebar.subheader("🎯 Matching Thresholds")
p3_threshold = st.sidebar.slider("P3 Potential Match starts at (%)", 40, 80, 50, 5) / 100.0
p4_threshold = st.sidebar.slider("P4 Duplicate starts at (%)", 60, 95, 75, 5) / 100.0

st.sidebar.subheader("📍 Geospatial Radii")
crm_proximity_radius = st.sidebar.slider("CRM Duplicate Radius (Meters)", 50, 1000, 200, 50)
apify_proximity_radius = st.sidebar.slider("Apify Place Validation Radius (Meters)", 50, 1500, 350, 50)

default_categories = [
    "restaurant", "cafe", "coffee", "bakery", "food", "noodle", "fast food",
    "bubble tea", "bistro", "pub", "canteen", "eatery", "diner", "food court",
    "food stall", "bar", "dessert", "beverage", "drink", "kitchen", "grill",
    "khmer", "asian", "chinese", "japanese", "korean", "thai", "vietnamese",
    "indian", "italian", "french", "western", "seafood", "bbq", "barbecue",
    "hot pot", "sushi", "ramen", "pizza", "burger", "steak", "chicken",
    "rice", "tea", "boba", "ice cream", "pastry", "donut", "sandwich",
    "soup", "lok lak", "nom banh chok", "prahok", "kway teow"
]

st.sidebar.subheader("🍽️ Target Group Filtering")
fnb_categories_input = st.sidebar.text_area(
    "Eligible F&B Categories",
    value=", ".join(default_categories),
    height=140,
    help="Comma-separated list of accepted Google Maps categories.",
)
valid_categories_list = [
    c.strip().lower()
    for c in re.split(r"[,\n]", fnb_categories_input)
    if c.strip()
]

st.markdown(
    '<p class="main-title">🎯 Sales Ops · Lead Classifier</p>',
    unsafe_allow_html=True,
)
st.markdown(
    '<p class="sub-title"><b>Delivery Hero / foodpanda Cambodia</b> · Digital Sales APAC — Phnom Penh & Provinces</p>',
    unsafe_allow_html=True,
)

if APP_PASSWORD:
    pwd_input = st.sidebar.text_input("🔑 App Password", type="password")
    if pwd_input != APP_PASSWORD:
        st.info("🔒 Please enter the correct password in the sidebar to access the classifier tool.")
        st.stop()

tab1, tab2, tab3, tab4 = st.tabs([
    "📊 Classify Leads",
    "🔗 Generate Apify URLs & Preview",
    "🏢 SF Account Audit",
    "📖 How to Use",
])

with tab1:
    with st.expander("📎 How to get your files — click to expand", expanded=False):
        exp_col1, exp_col2 = st.columns(2)
        with exp_col1:
            st.markdown("**Step 1 · Leads file (Salesforce)**")
            st.link_button(
                "Open Leads Report →",
                "https://deliveryhero.lightning.force.com/lightning/r/Report/00ObO000008clm5UAA/view?",
                use_container_width=True,
            )
        with exp_col2:
            st.markdown("**Step 2 · CRM Export (Salesforce)**")
            st.link_button(
                "Open Cambodia CRM Report →",
                "https://deliveryhero.lightning.force.com/lightning/r/Report/00ObO000008cmAHUAY/view?queryScope=userFolders",
                use_container_width=True,
            )
        st.info(
            "🔗 **Note:** Classification matches leads to Apify places using **Name, Search Query, and Lat/Lng Proximity** without requiring matching GRID codes."
        )

    st.subheader("1. Upload Input Files")
    col1, col2, col3 = st.columns(3)

    with col1:
        leads_file = st.file_uploader(
            "1️⃣ SF Leads File (.xlsx / .csv)",
            type=["xlsx", "csv"],
            key="leads",
        )
    with col2:
        apify_file = st.file_uploader(
            "2️⃣ Apify Results File (.xlsx / .csv)",
            type=["xlsx", "csv"],
            key="apify",
        )
        if "loaded_apify_df" in st.session_state:
            st.success("✅ Apify results auto-loaded from Tab 2!")
    with col3:
        crm_file = st.file_uploader(
            "3️⃣ CRM All Accounts (.xlsx / .csv)",
            type=["xlsx", "csv"],
            key="crm",
        )

    if st.button("🚀 Run Lead Classification", type="primary", use_container_width=True):
        if not leads_file or not crm_file:
            st.error("Please upload at least the **Leads File** and the **CRM All Accounts File** to proceed.")
        else:
            with st.spinner("Classifying leads..."):
                try:
                    df_leads = (
                        pd.read_excel(leads_file)
                        if leads_file.name.endswith(".xlsx")
                        else pd.read_csv(leads_file)
                    )
                    df_crm = (
                        pd.read_excel(crm_file)
                        if crm_file.name.endswith(".xlsx")
                        else pd.read_csv(crm_file)
                    )

                    df_apify = None
                    if "loaded_apify_df" in st.session_state:
                        df_apify = st.session_state["loaded_apify_df"].copy()
                    elif apify_file:
                        df_apify = (
                            pd.read_excel(apify_file)
                            if apify_file.name.endswith(".xlsx")
                            else pd.read_csv(apify_file)
                        )

                    lead_cols = {
                        "name": resolve_column(
                            df_leads, ["Company / Account", "Company", "Lead Name", "Name"]
                        ),
                        "street": resolve_column(
                            df_leads, ["Street / Street No.", "Street", "Address"]
                        ),
                        "sangkat": resolve_column(
                            df_leads, ["Sangkat / Khan / Province", "Sangkat", "District", "City"]
                        ),
                        "lat": resolve_column(
                            df_leads, ["Coordinates (Latitude)", "Latitude", "Lat"]
                        ),
                        "lng": resolve_column(
                            df_leads, ["Coordinates (Longitude)", "Longitude", "Lng"]
                        ),
                        "grid": resolve_column(df_leads, ["GRID", "Lead ID", "Id"]),
                    }

                    crm_cols = {
                        "name": resolve_column(df_crm, ["Account Name", "Name"]),
                        "sangkat": resolve_column(df_crm, ["Sangkat / Khan", "Sangkat", "District"]),
                        "lat": resolve_column(df_crm, ["Latitude", "Lat"]),
                        "lng": resolve_column(df_crm, ["Longitude", "Lng"]),
                        "grid": resolve_column(df_crm, ["GRID", "Account ID", "Id"]),
                    }

                    # Pre-compute CRM normalized text & numeric coordinates ONCE
                    df_crm["_norm_name"] = (
                        df_crm[crm_cols["name"]].apply(normalize_cambodian_text)
                        if crm_cols.get("name")
                        else ""
                    )
                    df_crm["_norm_sangkat"] = (
                        df_crm[crm_cols["sangkat"]].apply(normalize_cambodian_text)
                        if crm_cols.get("sangkat")
                        else ""
                    )
                    df_crm["_lat_num"] = (
                        pd.to_numeric(df_crm[crm_cols["lat"]], errors="coerce")
                        if crm_cols.get("lat")
                        else np.nan
                    )
                    df_crm["_lng_num"] = (
                        pd.to_numeric(df_crm[crm_cols["lng"]], errors="coerce")
                        if crm_cols.get("lng")
                        else np.nan
                    )

                    # Pre-compute Apify fields ONCE
                    apify_cols = {}
                    apify_choices = {}
                    if df_apify is not None:
                        apify_cols = {
                            "title": resolve_column(df_apify, ["title", "name", "Place Name", "place_name"]),
                            "input_url": resolve_column(
                                df_apify,
                                [
                                    "inputStartUrl", "inputUrl", "searchUrl", "url",
                                    "input_url", "startUrl", "query", "url/url",
                                    "input/url", "Search Query",
                                ],
                            ),
                            "category": resolve_column(df_apify, ["categoryName", "category"]),
                            "perm_closed": resolve_column(df_apify, ["permanentlyClosed", "permanently_closed"]),
                            "temp_closed": resolve_column(df_apify, ["temporarilyClosed", "temporarily_closed"]),
                            "lat": resolve_column(df_apify, ["location/lat", "latitude", "lat", "location.lat"]),
                            "lng": resolve_column(df_apify, ["location/lng", "longitude", "lng", "location.lng"]),
                            "location_json": resolve_column(df_apify, ["location"]),
                        }

                        df_apify["_norm_title"] = (
                            df_apify[apify_cols["title"]].apply(normalize_cambodian_text)
                            if apify_cols.get("title")
                            else ""
                        )
                        df_apify["_url_lower"] = (
                            df_apify[apify_cols["input_url"]].astype(str).str.lower()
                            if apify_cols.get("input_url")
                            else ""
                        )
                        apify_lats, apify_lngs = parse_apify_coords_column(df_apify, apify_cols)
                        df_apify["_lat_num"] = apify_lats
                        df_apify["_lng_num"] = apify_lngs

                        apify_choices = {
                            k: v for k, v in df_apify["_norm_title"].to_dict().items() if v
                        }

                    results = []
                    for idx, lead_row in df_leads.iterrows():
                        crm_label, score, match_acc, match_reason = find_crm_matches_fast(
                            lead_row,
                            df_crm,
                            lead_cols,
                            radius_meters=crm_proximity_radius,
                            p4_threshold=p4_threshold,
                            p3_threshold=p3_threshold,
                        )

                        final_label = crm_label
                        reason = match_reason
                        matched_crm_name = (
                            match_acc.get(crm_cols.get("name", ""), "")
                            if match_acc is not None
                            else ""
                        )
                        matched_crm_grid = (
                            match_acc.get(crm_cols.get("grid", ""), "")
                            if match_acc is not None
                            else ""
                        )

                        if crm_label == "No CRM Match":
                            lead_name_raw = lead_row.get(lead_cols.get("name", ""), "")

                            lead_lat, lead_lng = None, None
                            try:
                                raw_lat = lead_row.get(lead_cols.get("lat", ""))
                                raw_lng = lead_row.get(lead_cols.get("lng", ""))
                                if pd.notnull(raw_lat) and pd.notnull(raw_lng):
                                    lead_lat = float(raw_lat)
                                    lead_lng = float(raw_lng)
                            except (ValueError, TypeError):
                                lead_lat, lead_lng = None, None

                            apify_match_row, dist_note = match_lead_to_apify_fast(
                                lead_name=str(lead_name_raw),
                                lead_lat=lead_lat,
                                lead_lng=lead_lng,
                                df_apify=df_apify,
                                apify_choices=apify_choices,
                                max_radius_meters=apify_proximity_radius,
                            )

                            apify_label, apify_reason = validate_apify_status(
                                apify_match_row,
                                apify_cols,
                                valid_categories_list,
                            )
                            final_label = apify_label
                            reason = f"{apify_reason} ({dist_note})"

                        res_row = lead_row.to_dict()
                        res_row["Final Classification"] = final_label
                        res_row["Classification Reason"] = reason
                        res_row["Match Score (%)"] = round(score, 1)
                        res_row["Matched CRM Account Name"] = matched_crm_name
                        res_row["Matched CRM GRID"] = matched_crm_grid
                        results.append(res_row)

                    out_df = pd.DataFrame(results)

                    st.divider()
                    st.subheader("Classification Results Summary")

                    m1, m2, m3, m4, m5 = st.columns(5)
                    m1.metric("Total Leads", len(out_df))
                    m2.metric("✅ P1 — New", len(out_df[out_df["Final Classification"] == "P1 — New"]))
                    m3.metric("🔴 P4 — Duplicate", len(out_df[out_df["Final Classification"] == "P4 — Duplicate"]))
                    m4.metric("🟡 P3 — Potential", len(out_df[out_df["Final Classification"] == "P3 — Potential Match"]))
                    m5.metric(
                        "⚪ P2 / Closed",
                        len(
                            out_df[
                                out_df["Final Classification"].isin(
                                    ["P2 — Please Check", "Business Closed", "Wrong Target Group"]
                                )
                            ]
                        ),
                    )

                    st.dataframe(out_df, use_container_width=True)

                    excel_bytes = export_to_excel(out_df)
                    st.download_button(
                        label="📥 Download Excel Report",
                        data=excel_bytes,
                        file_name="Cambodia_Classified_Leads_Report.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                    )

                except Exception as e:
                    st.error(f"Error during classification: {str(e)}")

with tab2:
    st.markdown("## Step 1 · Generate URLs")
    st.caption("Upload your leads file to generate search URLs for Apify.")

    step1_file = st.file_uploader(
        "Upload leads file (.xlsx or .csv)",
        type=["xlsx", "csv"],
        key="step1_upload",
    )

    if step1_file:
        df_step1 = (
            pd.read_excel(step1_file)
            if step1_file.name.endswith(".xlsx")
            else pd.read_csv(step1_file)
        )

        name_col = resolve_column(
            df_step1, ["Company / Account", "Company", "Lead Name", "Name"]
        )
        sangkat_col = resolve_column(
            df_step1,
            ["Sangkat / Khan / Province", "Sangkat", "District", "City", "Street"],
        )

        if name_col:
            generated_data = []
            for idx, row in df_step1.iterrows():
                name_val = str(row.get(name_col, "")).strip()

                sangkat_raw = row.get(sangkat_col, "") if sangkat_col else ""
                sangkat_val = (
                    ""
                    if pd.isna(sangkat_raw) or str(sangkat_raw).lower() == "nan"
                    else str(sangkat_raw).strip()
                )

                full_query = f"{name_val} {sangkat_val} Cambodia".strip()
                full_query = re.sub(r"\s+", " ", full_query)

                encoded_q = urllib.parse.quote(full_query)
                google_url = f"https://www.google.com/maps/search/?api=1&query={encoded_q}"

                generated_data.append({
                    "Company Name": name_val,
                    "Sangkat / Area": sangkat_val,
                    "Search Query": full_query,
                    "url": google_url,
                })

            df_generated = pd.DataFrame(generated_data)
            st.session_state["generated_urls_df"] = df_generated
            st.success(f"Generated {len(df_generated)} URLs.")
            st.dataframe(df_generated, use_container_width=True)

            generated_targets_text = "\n".join(df_generated["url"].tolist())
            st.text_area("Generated targets", value=generated_targets_text, height=200)

            csv_data = df_generated.to_csv(index=False).encode("utf-8")
            st.download_button(
                "📥 Download Generated URLs CSV (Upload to Apify)",
                data=csv_data,
                file_name="Apify_Generated_URLs.csv",
                mime="text/csv",
                type="primary",
            )

    st.divider()
    st.markdown("## Step 2 · Inspect Apify Results")
    st.caption("Upload your Apify scrape export here to preview categories and coordinate status before classification.")

    apify_inspect_file = st.file_uploader(
        "Upload Apify export (.csv or .xlsx)",
        type=["csv", "xlsx"],
        key="apify_inspect",
    )

    if apify_inspect_file:
        df_apify_raw = (
            pd.read_excel(apify_inspect_file)
            if apify_inspect_file.name.endswith(".xlsx")
            else pd.read_csv(apify_inspect_file)
        )
        st.session_state["loaded_apify_df"] = df_apify_raw
        st.success(f"Successfully loaded {len(df_apify_raw)} scraped Google Maps places into session memory.")
        st.dataframe(df_apify_raw.head(25), use_container_width=True)

with tab3:
    st.subheader("🏢 Salesforce CRM Internal Duplicate Audit")
    crm_audit_file = st.file_uploader(
        "Upload CRM Accounts File", type=["xlsx", "csv"], key="crm_audit"
    )

    if crm_audit_file and st.button("Run Internal Audit"):
        df_audit = (
            pd.read_excel(crm_audit_file)
            if crm_audit_file.name.endswith(".xlsx")
            else pd.read_csv(crm_audit_file)
        )
        name_col = resolve_column(df_audit, ["Account Name", "Name", "Company"])

        if name_col and HAS_RAPIDFUZZ:
            duplicates = []
            records = df_audit.head(400).to_dict("records")
            for i in range(len(records)):
                for j in range(i + 1, len(records)):
                    r1, r2 = records[i], records[j]
                    n1 = normalize_cambodian_text(r1.get(name_col))
                    n2 = normalize_cambodian_text(r2.get(name_col))
                    if n1 and n2:
                        score = fuzz.token_set_ratio(n1, n2) / 100.0
                        if score >= p4_threshold:
                            duplicates.append({
                                "Account 1": r1.get(name_col),
                                "Account 2": r2.get(name_col),
                                "Similarity Score (%)": round(score * 100.0, 1),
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
    - **P1 — New:** No CRM match, Apify-confirmed restaurant verified within geographic radius
    - **P2 — Please Check:** No matching Apify result found, or placed outside geographic radius
    - **P3 — Potential Match:** Name similarity 50%–74% at same location or Sangkat
    - **P4 — Duplicate:** Name similarity ≥ 75% at same location or Sangkat
    - **Business Closed:** Google confirms permanently or temporarily closed
    - **Wrong Target Group:** Google Maps category is not food-delivery eligible
    """)
