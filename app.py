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
        r'\benterprise\b', r'\bgroup\b', r'\(pandago\)', r'\[pandago\]',
        r'\[ygn\]', r'\[mdy\]', r'\[npt\]'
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
country_filter = st.sidebar.text_input("Country Code Filter", "MM")
p3_threshold = st.sidebar.slider("P3 Potential Match starts at (%)", 40, 80, 50, 5) / 100.0
p4_threshold = st.sidebar.slider("P4 Duplicate starts at (%)", 60, 95, 75, 5) / 100.0
proximity_radius = st.sidebar.slider("GPS Proximity Radius (Meters)", 50, 1000, 200, 50)

default_categories = [
    # English & General
    "restaurant", "cafe", "coffee", "bakery", "food", "noodle", "fast food", 
    "bubble tea", "bistro", "pub", "canteen", "eatery", "diner", "food court", 
    "food stall", "bar", "dessert", "beverage", "drink", "kitchen", "grill", 
    "burmese", "myanmar", "shan", "asian", "chinese", "japanese", "korean", 
    "thai", "vietnamese", "indian", "italian", "french", "western", "seafood", 
    "bbq", "barbecue", "hot pot", "sushi", "ramen", "pizza", "burger", "steak", 
    "chicken", "rice", "tea", "tea house", "boba", "ice cream", "pastry", 
    "donut", "sandwich", "soup", "biryani", "dim sum", "mala", "deli", "cake",

    # Myanmar Categories
    "စားသောက်ဆိုင်", "လက်ဖက်ရည်ဆိုင်", "ကဖေး", "ကော်ဖီဆိုင်", "မုန့်တိုက်",
    "ထမင်းဆိုင်", "ခေါက်ဆွဲဆိုင်", "မုန့်ဟင်းခါး", "ရှမ်းခေါက်ဆွဲ", "အကင်",
    "ဟော့ပေါ့", "မာလာရှမ်းကော", "ဒံပေါက်", "အအေးဆိုင်", "ပင်လယ်စာ",

    # Chinese Categories
    "餐馆", "中餐馆", "烧烤", "火锅", "火锅店", "咖啡", "咖啡店", 
    "珍珠奶茶", "珍珠奶茶店", "糕餅店", "海鲜", "烧烤吧"
]
fnb_categories_input = st.sidebar.text_area("Eligible F&B Categories", ", ".join(default_categories))
valid_categories_list = [c.strip().lower() for c in fnb_categories_input.split(",") if c.strip()]

st.markdown('<p class="main-title">🎯 Sales Ops · Lead Classifier</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-title"><b>Delivery Hero / foodpanda Myanmar</b> · Digital Sales APAC — Yangon, Mandalay & Provinces</p>', unsafe_allow_html=True)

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
                "https://deliveryhero.lightning.force.com/lightning/r/Report/00ObO00000CSEnVUAX/view?queryScope=userFolders",
                use_container_width=True
            )
        with exp_col2:
            st.markdown("**Step 2 · CRM Export (Salesforce)**")
            st.link_button(
                "Open Myanmar CRM Report →",
                "https://deliveryhero.lightning.force.com/lightning/r/Report/00ObO00000CSFV3UAP/view?queryScope=userFolders",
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
                    df_leads = pd.read_excel(leads_file) if leads_file.name.endswith('.xlsx') else pd.read_csv(leads_file)
                    df_crm = pd.read_excel(crm_file) if crm_file.name.endswith('.xlsx') else pd.read_csv(crm_file)
                    
                    df_apify = None
                    if 'enriched_apify_df' in st.session_state:
                        df_apify = st.session_state['enriched_apify_df']
                    elif apify_file:
                        df_apify = pd.read_excel(apify_file) if apify_file.name.endswith('.xlsx') else pd.read_csv(apify_file)
                    elif 'generated_urls_df' in st.session_state:
                        df_apify = st.session_state['generated_urls_df']

                    # 0. Filter for Myanmar Nationwide
                    if df_apify is not None and 'countryCode' in df_apify.columns and country_filter:
                        df_apify = df_apify[df_apify['countryCode'].astype(str).str.upper() == country_filter.upper()].copy()

                    lead_cols = {
                        'grid': resolve_column(df_leads, ['GRID', 'Lead ID', 'SF 18 Char Id', 'Id']),
                        'name': resolve_column(df_leads, [
                            'Restaurant Name - Remove PandaGo Tagged',
                            'Company / Account', 'Company', 'Lead Name', 'Account Name', 'Name'
                        ]),
                        'phone': resolve_column(df_leads, ['Phone', 'Telephone', 'Mobile']),
                        'street': resolve_column(df_leads, ['Street / Street No.', 'Street', 'Address', 'Formatted Restaurant Address']),
                        'area': resolve_column(df_leads, [
                            'Global City Area Label', 'Global City Label', 'Township',
                            'District', 'City', 'Sangkat / Khan / Province'
                        ]),
                        'lat': resolve_column(df_leads, ['Coordinates (Latitude)', 'Latitude', 'Lat']),
                        'lng': resolve_column(df_leads, ['Coordinates (Longitude)', 'Longitude', 'Lng'])
                    }

                    crm_cols = {
                        'grid': resolve_column(df_crm, ['GRID', 'Account ID', 'SF 18 Char Id', 'Id']),
                        'name': resolve_column(df_crm, ['Account Name', 'Name']),
                        'phone': resolve_column(df_crm, ['Phone', 'Telephone', 'Mobile']),
                        'area': resolve_column(df_crm, [
                            'Global City Area Label', 'Global City Label', 'Township',
                            'District', 'City', 'Sangkat / Khan'
                        ]),
                        'lat': resolve_column(df_crm, ['Coordinates (Latitude)', 'Latitude', 'Lat']),
                        'lng': resolve_column(df_crm, ['Coordinates (Longitude)', 'Longitude', 'Lng'])
                    }

                    # Index CRM for fast O(1) matching
                    crm_index = build_crm_index(df_crm, crm_cols)

                    apify_cols = {}
                    if df_apify is not None:
                        apify_cols = {
                            'grid': resolve_column(df_apify, ['GRID', 'lead_grid', 'Input_GRID']),
                            'input_url': resolve_column(df_apify, ['inputStartUrl', 'inputUrl', 'searchUrl', 'url', 'input_url', 'startUrl', 'query', 'url/url', 'input/url', 'Search Query']),
                            'category': resolve_column(df_apify, ['categoryName', 'category']),
                            'perm_closed': resolve_column(df_apify, ['permanentlyClosed', 'permanently_closed']),
                            'temp_closed': resolve_column(df_apify, ['temporarilyClosed', 'temporarily_closed'])
                        }

                    results = []
                    for idx, lead_row in df_leads.iterrows():
                        grid_val = lead_row.get(lead_cols.get('grid', ''), idx)
                        
                        crm_label, score, match_acc, match_reason = find_crm_matches(
                            lead_row, df_crm, lead_cols, crm_cols, crm_index,
                            radius_meters=proximity_radius, p4_threshold=p4_threshold, p3_threshold=p3_threshold
                        )

                        final_label = crm_label
                        reason = match_reason
                        matched_crm_name = match_acc.get(crm_cols.get('name', ''), '') if match_acc is not None else ""
                        matched_crm_grid = match_acc.get(crm_cols.get('grid', ''), '') if match_acc is not None else ""

                        if crm_label == "No CRM Match":
                            apify_match_row = None
                            if df_apify is not None:
                                matched_rows = pd.DataFrame()
                                if apify_cols.get('grid'):
                                    matched_rows = df_apify[df_apify[apify_cols['grid']].astype(str) == str(grid_val)]
                                if matched_rows.empty and apify_cols.get('input_url'):
                                    lead_name_str = str(lead_row.get(lead_cols.get('name', ''), '')).lower()
                                    if lead_name_str:
                                        matched_rows = df_apify[df_apify[apify_cols['input_url']].astype(str).str.lower().str.contains(re.escape(lead_name_str), na=False)]

                                if not matched_rows.empty:
                                    apify_match_row = matched_rows.iloc[0]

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
                        file_name="Myanmar_Classified_Leads_Report.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary"
                    )

                except Exception as e:
                    st.error(f"Error during classification: {str(e)}")

with tab2:
    st.markdown("## Step 1 · Generate URLs")
    st.caption("Upload your leads file to generate Google Maps search URLs for Apify (Myanmar).")

    step1_file = st.file_uploader("Upload leads file (.xlsx or .csv)", type=["xlsx", "csv"], key="step1_upload")

    if step1_file:
        df_step1 = pd.read_excel(step1_file) if step1_file.name.endswith('.xlsx') else pd.read_csv(step1_file)
        
        grid_col = resolve_column(df_step1, ['GRID', 'Lead ID', 'SF 18 Char Id', 'Id'])
        name_col = resolve_column(df_step1, [
            'Restaurant Name - Remove PandaGo Tagged',
            'Company / Account', 'Company', 'Lead Name', 'Account Name', 'Name'
        ])
        area_col = resolve_column(df_step1, [
            'Global City Label', 'Global City Area Label', 'Township',
            'City', 'District', 'Street', 'Address'
        ])

        if name_col:
            generated_data = []
            for idx, row in df_step1.iterrows():
                grid_val = row.get(grid_col, f"GRID_{idx}") if grid_col else f"GRID_{idx}"
                name_val = str(row.get(name_col, '')).strip()
                
                area_raw = row.get(area_col, '') if area_col else ""
                area_val = "" if pd.isna(area_raw) or str(area_raw).lower() == 'nan' else str(area_raw).strip()
                
                full_query = f"{name_val} {area_val} Myanmar".strip()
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
            st.success(f"Generated {len(df_generated)} URLs using column: `{name_col}`.")
            st.dataframe(df_generated, use_container_width=True)

            generated_targets_text = "\n".join(df_generated["url"].tolist())
            st.text_area("Generated targets", value=generated_targets_text, height=200)

            csv_data = df_generated.to_csv(index=False).encode('utf-8')
            st.download_button(
                "📥 Download Generated URLs CSV (Upload to Apify)",
                data=csv_data,
                file_name="Myanmar_Apify_Generated_URLs.csv",
                mime="text/csv",
                type="primary"
            )
        else:
            st.error("Could not find a restaurant/company name column. Please ensure your file has a header row (e.g., `Restaurant Name - Remove PandaGo Tagged` or `Company / Account`).")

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
                    initial_count = len(df_apify_raw)
                    df_apify_raw = df_apify_raw.drop_duplicates(subset=[input_url_col], keep='first')
                    dedup_count = initial_count - len(df_apify_raw)
                    
                    if dedup_count > 0:
                        st.info(f"🧹 Auto-removed {dedup_count} duplicated places from Apify output to ensure 1-to-1 GRID mapping.")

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
                        file_name="Myanmar_Apify_Export_With_GRID.csv",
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
        name_col = resolve_column(df_audit, ['Restaurant Name - Remove PandaGo Tagged', 'Account Name', 'Name', 'Company'])

        if name_col and HAS_RAPIDFUZZ:
            duplicates = []
            records = df_audit.head(400).to_dict('records')
            for i in range(len(records)):
                for j in range(i + 1, len(records)):
                    r1, r2 = records[i], records[j]
                    n1, n2 = normalize_myanmar_text(r1.get(name_col)), normalize_myanmar_text(r2.get(name_col))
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
    ### 📖 Myanmar Lead Classifier Guide
    
    #### Classification Definitions
- **P1 — New:** No CRM match, Apify-confirmed restaurant
- **P2 — Please Check:** No Apify result or no category found
- **P3 — Potential Match:** Name similarity 0.50–0.74 at same location
- **P4 — Duplicate:** Name similarity ≥ 0.75 or exact GRID/Phone match at same location
- **Business Closed:** Google confirms permanently or temporarily closed
- **Wrong Target Group:** Google Maps category is not food-delivery eligible
    """)
