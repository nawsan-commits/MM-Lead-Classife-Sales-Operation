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
    from shapely.geometry import Point, Polygon
    from shapely.wkt import loads as load_wkt
    HAS_SHAPELY = True
except ImportError:
    HAS_SHAPELY = False

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

APP_PASSWORD = st.secrets.get("APP_PASSWORD", None) if "APP_PASSWORD" in st.secrets else None

st.set_page_config(
    page_title="Sales Ops · Myanmar Lead Classifier",
    page_icon="🎯",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for foodpanda / Delivery Hero Myanmar branding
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

def normalize_myanmar_text(text: Any) -> str:
    if pd.isna(text) or text is None:
        return ""
    s = str(text).strip().lower()
    if not s:
        return ""

    noise_patterns = [
        r'\bco\.?,?\s*ltd\.?\b', r'\bco\.?,?\s*ltd\b', r'\binc\.?\b',
        r'\bexpress\b', r'\bmyanmar\b', r'\byangon\b', r'\bmandalay\b',
        r'\benterprise\b', r'\bgroup\b', r'\(pandago\)', r'[pandago]',
        r'[ygn]', r'[mdy]', r'[npt]'
    ]
    for pattern in noise_patterns:
        s = re.sub(pattern, '', s, flags=re.IGNORECASE)

    # Preserve Myanmar Unicode characters (\u1000-\u109f) along with standard word characters
    s = re.sub(r'[^\w\s\u1000-\u109f]', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()

def clean_phone(val: Any) -> str:
    """Normalize phone numbers to the last 8 digits for fast hash matching."""
    if pd.isna(val) or val is None or str(val).lower() == 'nan':
        return ""
    s = str(val).split('.')[0].strip()
    digits = ''.join(filter(str.isdigit, s))
    if len(digits) < 6:
        return ""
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

def build_crm_index(crm_df: pd.DataFrame, crm_cols: Dict[str, str]) -> Dict[str, Any]:
    """Pre-index CRM data for fast lookups."""
    grid_col = crm_cols.get('grid')
    phone_col = crm_cols.get('phone')
    
    grid_set = set(crm_df[grid_col].dropna().astype(str).str.strip().str.upper()) if grid_col and grid_col in crm_df.columns else set()
    
    phone_set = set()
    if phone_col and phone_col in crm_df.columns:
        phone_set = set(crm_df[phone_col].apply(clean_phone).dropna())
        phone_set.discard("")
        
    return {
        "grids": grid_set,
        "phones": phone_set
    }

def find_crm_matches(
    lead_row: pd.Series,
    crm_df: pd.DataFrame,
    lead_cols: Dict[str, str],
    crm_cols: Dict[str, str],
    crm_index: Dict[str, Any],
    radius_meters: float = 200.0,
    p4_threshold: float = 0.75,
    p3_threshold: float = 0.50
) -> Tuple[str, float, Optional[pd.Series], str]:
    # 1. High-speed O(1) GRID match
    lead_grid = str(lead_row.get(lead_cols.get('grid', ''), '')).strip().upper()
    if lead_grid and lead_grid != 'NAN' and lead_grid in crm_index['grids']:
        grid_col = crm_cols.get('grid')
        matched = crm_df[crm_df[grid_col].astype(str).str.strip().str.upper() == lead_grid] if grid_col else None
        match_row = matched.iloc[0] if matched is not None and not matched.empty else None
        return "P4 — Duplicate", 100.0, match_row, f"Exact GRID match ({lead_grid})"

    # 2. High-speed O(1) Phone match
    lead_phone = clean_phone(lead_row.get(lead_cols.get('phone', '')))
    if lead_phone and lead_phone in crm_index['phones']:
        phone_col = crm_cols.get('phone')
        if phone_col:
            matched = crm_df[crm_df[phone_col].apply(clean_phone) == lead_phone]
            match_row = matched.iloc[0] if not matched.empty else None
            return "P4 — Duplicate", 100.0, match_row, f"Exact Phone match ({lead_phone})"

    # 3. Text/Name fuzzy proximity matching
    lead_name = normalize_myanmar_text(lead_row.get(lead_cols.get('name', '')))
    if not lead_name:
        return "P2 — Please Check", 0.0, None, "No Apify result or no category found"

    lead_lat = lead_row.get(lead_cols.get('lat', ''))
    lead_lng = lead_row.get(lead_cols.get('lng', ''))
    lead_area = normalize_myanmar_text(lead_row.get(lead_cols.get('area', '')))

    has_coords = pd.notnull(lead_lat) and pd.notnull(lead_lng)
    try:
        if has_coords:
            lead_lat = float(lead_lat)
            lead_lng = float(lead_lng)
    except Exception:
        has_coords = False

    best_score = 0.0
    best_match_row = None
    match_reason = "No CRM Match"

    for _, crm_row in crm_df.iterrows():
        crm_lat = crm_row.get(crm_cols.get('lat', ''))
        crm_lng = crm_row.get(crm_cols.get('lng', ''))
        crm_area = normalize_myanmar_text(crm_row.get(crm_cols.get('area', '')))
        
        in_proximity = False
        dist_m = float('inf')

        if has_coords and pd.notnull(crm_lat) and pd.notnull(crm_lng):
            try:
                dist_m = calculate_distance(lead_lat, lead_lng, float(crm_lat), float(crm_lng))
                if dist_m <= radius_meters:
                    in_proximity = True
            except Exception:
                pass

        if not in_proximity and lead_area and crm_area:
            if lead_area in crm_area or crm_area in lead_area:
                in_proximity = True

        if in_proximity:
            crm_name = normalize_myanmar_text(crm_row.get(crm_cols.get('name', '')))
            if not crm_name:
                continue

            if HAS_RAPIDFUZZ:
                score = max(
                    fuzz.token_set_ratio(lead_name, crm_name),
                    fuzz.token_sort_ratio(lead_name, crm_name)
                ) / 100.0
            else:
                score = 1.0 if lead_name == crm_name else (0.6 if lead_name in crm_name else 0.0)

            if score > best_score:
                best_score = score
                best_match_row = crm_row
                match_reason = f"Proximity ({int(dist_m)}m)" if dist_m < float('inf') else f"Area Match ({crm_area})"

    if best_score >= p4_threshold:
        return "P4 — Duplicate", best_score * 100.0, best_match_row, f"Name ≥ {int(p4_threshold*100)}% at same location ({match_reason})"
    elif best_score >= p3_threshold:
        return "P3 — Potential Match", best_score * 100.0, best_match_row, f"Name {int(p3_threshold*100)}–{int(p4_threshold*100)-1}% at same location ({match_reason})"
    else:
        return "No CRM Match", 0.0, None, "No CRM match above threshold"

def validate_apify_status(
    apify_row: Optional[pd.Series],
    apify_cols: Dict[str, str],
    valid_categories: List[str]
) -> Tuple[str, str]:
    if apify_row is None:
        return "P2 — Please Check", "No Apify result or no category found"

    # Multi-column category collection
    cat_vals = []
    if apify_cols.get('category') and apify_cols['category'] in apify_row:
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

    if not combined
