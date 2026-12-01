import streamlit as st
import pandas as pd
from sqlalchemy import create_engine, text, inspect, Date, DateTime, Boolean, String
from sqlalchemy.engine import make_url
from sqlalchemy.pool import NullPool
from datetime import datetime, timedelta, date, timezone
import calendar
import io
import json
import zipfile
from weasyprint import HTML
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# --- 1. Database Connection & Auto-Migration ---
try:
    if "DB_URL" not in st.secrets:
        st.error("❌ `DB_URL` missing in Streamlit Secrets! Please configure it in Settings -> Secrets.")
        st.stop()
    
    DB_URL = st.secrets["DB_URL"]
    url = make_url(DB_URL)
    connect_args = {"prepare_threshold": None} if url.get_driver_name() == "psycopg" else {}
    engine = create_engine(DB_URL, connect_args=connect_args, poolclass=NullPool)
    
    with engine.begin() as conn:
        try:
            existing_cols = pd.read_sql("SELECT * FROM companies LIMIT 0", conn).columns
            if 'biz_name' not in existing_cols: conn.execute(text("ALTER TABLE companies ADD COLUMN biz_name TEXT"))
            if 'branch_code' not in existing_cols: conn.execute(text("ALTER TABLE companies ADD COLUMN branch_code TEXT"))
            if 'ar_ref_date' not in existing_cols: conn.execute(text("ALTER TABLE companies ADD COLUMN ar_ref_date DATE"))
            if 'br_ref_date' not in existing_cols: conn.execute(text("ALTER TABLE companies ADD COLUMN br_ref_date DATE"))
            if 'cessation_date' not in existing_cols: conn.execute(text("ALTER TABLE companies ADD COLUMN cessation_date DATE"))
            if 'agent' not in existing_cols: conn.execute(text("ALTER TABLE companies ADD COLUMN agent TEXT"))
            if 'year_end' not in existing_cols: conn.execute(text("ALTER TABLE companies ADD COLUMN year_end TEXT"))
            if 'billing_mode' not in existing_cols: conn.execute(text("ALTER TABLE companies ADD COLUMN billing_mode TEXT"))
        except Exception:
            pass

except Exception as db_err:
    st.error("### 🛑 Database Connection Critical Failure")
    st.info(f"**Error Details:**\n`{str(db_err)}`")
    st.stop()

# --- 2. Utility Functions & Dynamic Years (HKT Timezone locked) ---
HKT = timezone(timedelta(hours=8))

DATE_COLS = [
    "incorp_date", "hk_incorp_date", "br_ref_date", "ar_ref_date", "cessation_date",
    "nd2a_eff_date", "nd2a_file_date", "nd4_eff_date", "nd4_file_date",
    "nn6_eff_date", "nn6_file_date", "dissolution_date"
]
BOOL_COLS = [
    "is_hk_registered", "nd2a_download", "nd4_download", "nn6_download"
]

def to_date(val):
    try:
        if pd.isna(val) or val == "" or str(val).strip() == "" or str(val).lower() in ["none", "nat", "nan"]: return None
        return pd.to_datetime(val).date()
    except: return None

def _clean_bool(v):
    if pd.isna(v) or v is None or str(v).strip() == "":
        return False
    if isinstance(v, bool):
        return v
    return str(v).strip().lower() in ["true", "yes", "y", "1"]

def safe_to_sql(df_in, table_name, engine, if_exists="append"):
    df_out = df_in.copy()
    dtype_map = {}

    if if_exists == "append":
        insp = inspect(engine)
        if insp.has_table(table_name):
            db_cols = {c["name"]: c["type"] for c in insp.get_columns(table_name)}
            df_out = df_out[[c for c in df_out.columns if c in db_cols]]
            for col in df_out.columns:
                col_type = db_cols[col]
                dtype_map[col] = col_type
                if isinstance(col_type, Date) and not isinstance(col_type, DateTime):
                    df_out[col] = [to_date(v) for v in df_out[col]]
                elif isinstance(col_type, DateTime):
                    df_out[col] = [
                        datetime.combine(to_date(v), datetime.min.time()) if to_date(v) else None
                        for v in df_out[col]
                    ]
                elif isinstance(col_type, Boolean):
                    df_out[col] = [_clean_bool(v) for v in df_out[col]]
                elif isinstance(col_type, String) and col in DATE_COLS:
                    df_out[col] = [
                        to_date(v).strftime("%Y-%m-%d") if to_date(v) else None
                        for v in df_out[col]
                    ]
    else:
        for col in DATE_COLS:
            if col in df_out.columns:
                df_out[col] = [to_date(v) for v in df_out[col]]
                dtype_map[col] = Date()
        for col in BOOL_COLS:
            if col in df_out.columns:
                df_out[col] = [_clean_bool(v) for v in df_out[col]]
                dtype_map[col] = Boolean()

    df_out.to_sql(table_name, engine, if_exists=if_exists, index=False, dtype=dtype_map or None)

def clean_val(v):
    v = str(v).strip()
    if v.lower() in ["nat", "none", "nan", ""]: return ""
    if v.endswith(" 00:00:00"): return v.replace(" 00:00:00", "")
    return v.strip()

def get_anniv(year, month, day):
    try: return date(year, month, day)
    except ValueError: return date(year, month, day - 1)

def clean_status(val):
    v = str(val)
    for emo in ["🔴 ", "🟡 ", "🟢 ", "✅ ", "⚪ ", "⏳ ", "⚠️ ", "🆕 ", "💰 ", "📄 ", "✨", "✨ ", "🧾 ", "📦 "]: 
        v = v.replace(emo, "")
    return v.strip()

def add_months(dt, months):
    if not dt: return None
    m = dt.month + months
    y = dt.year + (m - 1) // 12
    m = (m - 1) % 12 + 1
    d = min(dt.day, calendar.monthrange(y, m)[1])
    return date(y, m, d)

def add_one_month(dt):
    return add_months(dt, 1)

def calc_agent_deadline(official_dl):
    if not official_dl: return None
    try:
        m = official_dl.month - 1
        y = official_dl.year
        if m == 0:
            m = 12
            y -= 1
        d = min(official_dl.day, calendar.monthrange(y, m)[1])
        return date(y, m, d) - timedelta(days=1)
    except:
        return None

def get_base_date(row_dict):
    place = str(row_dict.get('incorp_place', ''))
    is_hk_reg = str(row_dict.get('is_hk_registered', 'False')).strip().lower() in ['true', 'yes', 'y', '1']
    if place == 'HK': return to_date(row_dict.get('incorp_date'))
    if is_hk_reg: return to_date(row_dict.get('hk_incorp_date'))
    return None

def calc_ar_deadline(base_dt, ar_ref_date_val, year):
    if ar_ref_date_val:
        base_for_calc = get_anniv(year, ar_ref_date_val.month, ar_ref_date_val.day)
    else:
        base_for_calc = get_anniv(year, base_dt.month, base_dt.day)
    return base_for_calc + timedelta(days=42)

def calc_bvi_fee_deadline(incorp_dt, year):
    if not incorp_dt: return date(year, 5, 31)
    if incorp_dt.month <= 6: return date(year, 5, 31)
    else: return date(year, 11, 30)

def calc_afr_deadline(year_end_str, year):
    if not year_end_str or str(year_end_str).strip() == "": year_end_str = "12/31"
    try: m, d = map(int, str(year_end_str).split('/'))
    except: m, d = 12, 31
    ye_date = get_anniv(year - 1, m, d) 
    return add_months(ye_date, 9)

def calc_es_deadline(incorp_dt, year):
    if not incorp_dt: return None
    if incorp_dt.year < 2019:
        return date(year, 12, 29)
    else:
        fp_end = get_anniv(year, incorp_dt.month, incorp_dt.day)
        return add_months(fp_end, 6)

current_system_year = datetime.now(HKT).year
active_years = list(range(2025, current_system_year + 5))
report_years = [y for y in active_years if y <= current_system_year]

# --- 3. Navigation ---
st.set_page_config(page_title="Secretary ERP - V240", layout="wide")
choice = st.sidebar.radio("Navigation (V240)", ["📊 Dashboard", "🏢 Company Register", "⚙️ Group Management", "📤 Data Exchange"])

TEMPLATE_COLS = [
    "client_group", "name_en", "name_ch", "biz_name", "incorp_place", "incorp_place_others", 
    "incorp_date", "ci_no", "is_hk_registered", "hk_incorp_date", "hk_ci_no", "br_no", "branch_code",
    "co_type", "reg_addr", "corres_addr", "round_loc", "sign_loc", "seal_loc", 
    "br_ref_date", "ar_ref_date", "cessation_date", "agent", "year_end", "billing_mode",
    "nd2a_eff_date", "nd2a_file_date", "nd2a_download", "nd4_eff_date", "nd4_file_date", "nd4_download", 
    "nn6_eff_date", "nn6_file_date", "nn6_download",
    "dissolution_date", "remark"
]

EXCHANGE_COL_MAPPING = {
    'client_group': 'Client Group', 'name_en': 'Company Name EN', 'name_ch': 'Company Name CH', 
    'biz_name': 'Business Name', 'incorp_place': 'Incorp Place', 'incorp_place_others': 'Incorp Place Others', 
    'incorp_date': 'Incorp Date', 'ci_no': 'CI No.', 'is_hk_registered': 'Non-HK Registered in HK', 
    'hk_incorp_date': 'HK Incorp Date', 'hk_ci_no': 'HK CI No.', 'br_no': 'BR No.', 
    'branch_code': 'Branch Code', 'co_type': 'Company Type', 'reg_addr': 'Registered Address', 
    'corres_addr': 'Correspondence Address', 'round_loc': 'Round Stamp', 'sign_loc': 'Signature Chop', 
    'seal_loc': 'Common Seal', 'br_ref_date': 'BR Ref Date', 'ar_ref_date': 'AR Ref Date', 
    'cessation_date': 'Cessation Date', 'agent': 'Registered Agent', 'year_end': 'Financial Year End', 'billing_mode': 'Billing Mode',
    'nd2a_eff_date': 'ND2A Eff Date', 'nd2a_file_date': 'ND2A File Date', 
    'nd2a_download': 'ND2A Download', 'nd4_eff_date': 'ND4 Eff Date', 'nd4_file_date': 'ND4 File Date', 
    'nd4_download': 'ND4 Download', 'nn6_eff_date': 'NN6 Eff Date', 'nn6_file_date': 'NN6 File Date', 
    'nn6_download': 'NN6 Download', 'dissolution_date': 'Dissolution Date', 'remark': 'Remark'
}
REVERSE_EXCHANGE_MAPPING = {v: k for k, v in EXCHANGE_COL_MAPPING.items()}
REVERSE_EXCHANGE_MAPPING['Business Name (業務名稱)'] = 'biz_name'
REVERSE_EXCHANGE_MAPPING['BR No. (8-digit)'] = 'br_no'

# --- 4. Report Generation ---

@st.cache_data(show_spinner=False)
def generate_custom_pdf(selected_df, hide_client_group=False):
    now = datetime.now(HKT).strftime("%Y/%m/%d %H:%M")
    def fmt_date(val):
        d = to_date(val)
        return d.strftime('%Y/%m/%d') if d else "Pending"
    
    if selected_df.empty: return b""
    
    sort_cols = [c for c in ['client_group', 'name_en', 'branch_code', 'incorp_place'] if c in selected_df.columns]
    selected_df = selected_df.sort_values(by=sort_cols, na_position='last')

    html_head = f"""
    <html>
    <head>
        <meta charset="UTF-8">
        <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;700&display=swap" rel="stylesheet">
        <style>
            @page {{ 
                size: A4; margin: 15mm 10mm 20mm 10mm; 
                @bottom-left {{ content: "Company Report | Generated on: {now}"; font-size: 8.5pt; color: #7f8c8d; font-family: 'Noto Sans TC', sans-serif; }}
                @bottom-right {{ content: counter(page) " of " counter(pages) " Page(s)"; font-size: 8.5pt; color: #7f8c8d; font-family: 'Noto Sans TC', sans-serif; }}
            }}
            body {{ font-family: 'Noto Sans TC', sans-serif; color: #2c3e50; line-height: 1.4; background-color: #ffffff; text-align: justify; }}
            .company-container {{ width: 100%; }}
            .main-table {{ width: 100%; border-collapse: collapse; }}
            .header-content {{ text-align: center; border-bottom: 1px solid #eee; padding-bottom: 15px; margin-bottom: 20px; }}
            .name-en {{ font-size: 20pt; font-weight: bold; color: #2980b9; text-align: center; }}
            .name-ch {{ font-size: 15pt; color: #333333; margin-top: 5px; text-align: center; min-height: 20px; }}
            .section-bar {{ background-color: #f1f4f6; padding: 8px 15px; font-weight: bold; font-size: 11pt; margin: 20px 0 10px 0; border-left: 5px solid #3498db; color: #2c3e50; text-align: left; }}
            .section-group {{ page-break-inside: avoid; }}
            .info-table {{ width: 100%; border-collapse: collapse; }}
            .info-table tr {{ border-bottom: 1px solid #f1f2f6; page-break-inside: avoid; }}
            .info-table th {{ text-align: left; width: 45%; color: #7f8c8d; padding: 8px 0; font-weight: normal; font-size: 10.5pt; }}
            .info-table td {{ text-align: justify; padding: 8px 0; color: #2c3e50; font-size: 10.5pt; font-weight: bold; }}
        </style>
    </head>
    <body>
    <div style="text-align: center; margin-bottom: 25px;">
        <h2 style="color: #1f497d; margin: 0; font-size: 22pt;">Company Profile Report</h2>
        <div style="color: #7f8c8d; font-size: 11pt; margin-top: 5px;">Total: {len(selected_df)} record(s)</div>
    </div>
    """

    cg_row_html = "" if hide_client_group else "<tr><th>Client Group</th><td>__CLIENT_GROUP__</td></tr>"
    docs = []
    
    companies_with_branches = set(selected_df[selected_df['branch_code'] != '000']['name_en'])
    
    for _, row in selected_df.iterrows():
        ch_name = row.get('name_ch', '')
        if not ch_name or pd.isna(ch_name): ch_name = ''
        
        biz_name = str(row.get('biz_name', '')).strip()
        biz_html = f'<div class="name-ch" style="font-size: 11.5pt; color: #7f8c8d; font-weight: normal; margin-top: 4px;">Business Name: {biz_name}</div>' if biz_name and biz_name not in ['None', 'nan'] else ''
        
        place = str(row.get('incorp_place', ''))
        is_hk_reg = str(row.get('is_hk_registered', 'False')).strip().lower() in ['true', 'yes', '1']
        is_bvi = place not in ['HK', ''] and not is_hk_reg
        base_date = get_base_date(row)
        if not base_date and place != 'HK': base_date = to_date(row.get('incorp_date'))
        incorp_year = base_date.year if base_date else None
        
        branch = str(row.get('branch_code', '000')).strip()
        if branch in ['None', 'nan', '', '<NA>']: branch = '000'
        is_branch = branch != '000'
        has_branch = row.get('name_en') in companies_with_branches
        
        disp_en = str(row.get('name_en', ''))
            
        dynamic_place_rows = ""
        display_place = place
        if place == 'Others': display_place = f"Others ({str(row.get('incorp_place_others', ''))})"
            
        dynamic_place_rows += f"<tr><th>{place} Incorp Date</th><td>{fmt_date(row.get('incorp_date'))}</td></tr>"
        dynamic_place_rows += f"<tr><th>{place} CI No.</th><td>{str(row.get('ci_no', ''))}</td></tr>"

        agent = str(row.get('agent', ''))
        ye = str(row.get('year_end', '12/31'))
        
        if is_hk_reg and place != 'HK':
            dynamic_place_rows += f"<tr><th>HK Part 16 Incorp Date</th><td>{fmt_date(row.get('hk_incorp_date'))}</td></tr>"
            
        if agent and agent != 'None': dynamic_place_rows += f"<tr><th>Registered Agent</th><td>{agent}</td></tr>"
        if ye and ye != 'None': dynamic_place_rows += f"<tr><th>Financial Year End</th><td>{ye}</td></tr>"

        dynamic_hk_rows = ""
        dynamic_annual_rows = ""
        
        br_ref_raw = to_date(row.get('br_ref_date'))
        ar_ref_raw = to_date(row.get('ar_ref_date'))
        
        if br_ref_raw and (not base_date or (br_ref_raw.month != base_date.month or br_ref_raw.day != base_date.day)):
            dynamic_place_rows += f"<tr><th>BR Ref Date (MM/DD)</th><td>{br_ref_raw.strftime('%m/%d')}</td></tr>"
        if ar_ref_raw and (not base_date or (ar_ref_raw.month != base_date.month or ar_ref_raw.day != base_date.day)):
            dynamic_place_rows += f"<tr><th>AR Ref Date (MM/DD)</th><td>{ar_ref_raw.strftime('%m/%d')}</td></tr>"
            
        br_no_raw = str(row.get('br_no', '')).strip()
        if has_branch and br_no_raw: disp_br = f"{br_no_raw}-{branch}"
        else: disp_br = br_no_raw
            
        if place == 'HK' or is_hk_reg:
            if place == 'HK':
                dynamic_hk_rows += f"<tr><th>HK BR No.</th><td>{disp_br}</td></tr>"
            else:
                dynamic_hk_rows += f"<tr><th>HK CI No.</th><td>{str(row.get('hk_ci_no', ''))}</td></tr>"
                dynamic_hk_rows += f"<tr><th>HK BR No.</th><td>{disp_br}</td></tr>"

        comp_rec_str = str(row.get('compliance_records', '{}'))
        try: rec_dict = json.loads(comp_rec_str)
        except: rec_dict = {}
        if not isinstance(rec_dict, dict): rec_dict = {}
        
        cess_date = to_date(row.get('cessation_date'))
        year_display_data = {}
        
        prev_br_by = 'Firm'
        prev_afr_fee_by = 'Firm'
        prev_es_fee_by = 'Firm'
        prev_hk_ar_fee_by = 'Firm'
        
        for y in report_years:
            y_str = str(y)
            y_data = rec_dict.get(y_str, {})
            
            raw_br_by = str(y_data.get('fee_by', y_data.get('br_paid_by', ''))).strip()
            if raw_br_by: br_by = raw_br_by
            else: br_by = prev_br_by if prev_br_by != 'N/A' else 'Firm'
            
            raw_afr_fee_by = str(y_data.get('afr_fee_by', '')).strip()
            if raw_afr_fee_by: afr_fee_by = raw_afr_fee_by
            else: afr_fee_by = prev_afr_fee_by if prev_afr_fee_by != 'N/A' else 'Firm'
            
            raw_es_fee_by = str(y_data.get('es_fee_by', '')).strip()
            if raw_es_fee_by: es_fee_by = raw_es_fee_by
            else: es_fee_by = prev_es_fee_by if prev_es_fee_by != 'N/A' else 'Firm'
            
            raw_hk_ar_fee_by = str(y_data.get('hk_ar_fee_by', '')).strip()
            if raw_hk_ar_fee_by: hk_ar_fee_by = raw_hk_ar_fee_by
            else: hk_ar_fee_by = prev_hk_ar_fee_by if prev_hk_ar_fee_by != 'N/A' else 'Firm'
            
            if is_branch and cess_date and y >= cess_date.year: br_by = "N/A"
            
            prev_br_by = br_by
            prev_afr_fee_by = afr_fee_by
            prev_es_fee_by = es_fee_by
            prev_hk_ar_fee_by = hk_ar_fee_by
            
            if incorp_year and y < incorp_year:
                year_display_data[y] = {'not_incorp': True, 'cessed': False}
            elif is_branch and cess_date and y >= cess_date.year:
                year_display_data[y] = {'not_incorp': False, 'cessed': True}
            elif incorp_year and y == incorp_year:
                b_dt_val = to_date(y_data.get('fee_date', y_data.get('br_date')))
                b_dt_disp = b_dt_val.strftime('%Y/%m/%d') if b_dt_val else ('Pending' if place == 'HK' or is_hk_reg else 'Exempt (1st Year)')
                year_display_data[y] = {
                    'not_incorp': False, 'cessed': False,
                    'br_by': br_by, 'br_dt_disp': b_dt_disp,
                    'afr_fee_by': afr_fee_by if is_bvi else hk_ar_fee_by, 'afr_fee_dt_disp': 'Exempt (1st Year)' if is_bvi else 'N/A (Exempt)',
                    'ar_dt_disp': 'Exempt (1st Year)', 'ar_cr_disp': 'Exempt',
                    'es_fee_by': es_fee_by, 'es_fee_dt_disp': 'Exempt (1st Year)' if is_bvi else 'N/A',
                    'es_dt_disp': 'Exempt (1st Year)' if is_bvi else 'N/A', 'es_cr_disp': 'Exempt' if is_bvi else 'N/A'
                }
            else:
                br_dt_val = to_date(y_data.get('fee_date', y_data.get('br_date')))
                afr_fee_dt_val = to_date(y_data.get('afr_fee_date'))
                hk_ar_fee_dt_val = to_date(y_data.get('hk_ar_fee_date'))
                ar_dt_val = to_date(y_data.get('ar_date'))
                es_fee_dt_val = to_date(y_data.get('es_fee_date'))
                es_dt_val = to_date(y_data.get('es_date'))
                
                ar_cr_status = str(y_data.get('ar_cr_status', '')).strip()
                if ar_dt_val: ar_cr_status = 'Completed'
                elif not ar_cr_status: ar_cr_status = 'Pending'
                
                es_status = str(y_data.get('es_status', '')).strip()
                if es_dt_val: es_status = 'Completed'
                elif not es_status: es_status = 'Pending'

                br_dt_disp = br_dt_val.strftime('%Y/%m/%d') if br_dt_val else 'Pending'
                
                if is_branch:
                    afr_fee_dt_disp, ar_dt_disp, ar_cr_disp, es_fee_dt_disp, es_dt_disp, es_cr_disp = ["N/A (Branch)"] * 6
                else:
                    if ar_cr_status in ['Exempt (Dormant)', 'Included in Agent Fee']:
                        ar_dt_disp = "N/A"
                        ar_cr_disp = ar_cr_status
                    else:
                        ar_dt_disp = ar_dt_val.strftime('%Y/%m/%d') if ar_dt_val else 'Pending'
                        ar_cr_disp = ar_cr_status

                    if is_bvi:
                        afr_fee_dt_disp = afr_fee_dt_val.strftime('%Y/%m/%d') if afr_fee_dt_val else 'Pending'
                        es_fee_dt_disp = es_fee_dt_val.strftime('%Y/%m/%d') if es_fee_dt_val else 'Pending'
                        es_dt_disp = es_dt_val.strftime('%Y/%m/%d') if es_dt_val else 'Pending'
                        es_cr_disp = es_status
                    else:
                        afr_fee_dt_disp = hk_ar_fee_dt_val.strftime('%Y/%m/%d') if hk_ar_fee_dt_val else 'Pending'
                        es_fee_dt_disp, es_dt_disp, es_cr_disp = ["N/A"] * 3

                year_display_data[y] = {
                    'not_incorp': False, 'cessed': False,
                    'br_by': br_by, 'br_dt_disp': br_dt_disp,
                    'afr_fee_by': afr_fee_by if is_bvi else hk_ar_fee_by, 'afr_fee_dt_disp': afr_fee_dt_disp,
                    'ar_dt_disp': ar_dt_disp, 'ar_cr_disp': ar_cr_disp,
                    'es_fee_by': es_fee_by, 'es_fee_dt_disp': es_fee_dt_disp,
                    'es_dt_disp': es_dt_disp, 'es_cr_disp': es_cr_disp
                }

        for y in reversed(report_years):
            yd = year_display_data[y]
            
            if y == current_system_year: header_html = f"<tr><th colspan='2' style='background-color:#ebf5fb; color:#2980b9; text-align:center; border: 1px solid #aed6f1; padding: 6px 0; font-weight: bold;'>=== Year {y} Annual Cycle (Current) ===</th></tr>"
            else: header_html = f"<tr><th colspan='2' style='background-color:#fcfcfc; color:#95a5a6; text-align:center; font-weight:normal; border-top: 1px dashed #eaeded; padding: 6px 0;'>--- Year {y} Annual Cycle ---</th></tr>"
            
            dynamic_annual_rows += header_html
            
            if yd['not_incorp']: dynamic_annual_rows += f"<tr><td colspan='2' style='text-align:center; color:#bdc3c7; font-weight:normal;'>Not Incorporated Yet</td></tr>"
            elif yd.get('cessed'): dynamic_annual_rows += f"<tr><th colspan='2' style='text-align:center; color:#e74c3c; font-weight:bold; background-color:#fdedec;'>N/A (Branch Cessed)</th></tr>"
            else:
                text_color = "#2c3e50" if y == current_system_year else "#5d6d7e"
                font_weight = "bold" if y == current_system_year else "normal"
                
                lbl_br = "Annual Fee Paid By" if is_bvi else "BR Paid By"
                lbl_br_dt = "Annual Fee Paid Date" if is_bvi else "BR Paid Date"
                lbl_ar_by = "AFR Fee Paid By" if is_bvi else "AR Fee Paid By"
                lbl_ar_f_dt = "AFR Fee Paid Date" if is_bvi else "AR Fee Paid Date"
                lbl_ar_dt = "AFR Filed Date" if is_bvi else "AR Filed Date"
                lbl_ar_st = "AFR Status" if is_bvi else "AR CR Status"
                
                dynamic_annual_rows += f"<tr><th>{lbl_br} (FY {y})</th><td style='color:{text_color}; font-weight:{font_weight};'>{yd['br_by']}</td></tr>"
                dynamic_annual_rows += f"<tr><th>{lbl_br_dt} (FY {y})</th><td style='color:{text_color}; font-weight:{font_weight};'>{yd['br_dt_disp']}</td></tr>"
                if not is_branch:
                    dynamic_annual_rows += f"<tr><th>{lbl_ar_by} (FY {y})</th><td style='color:{text_color}; font-weight:{font_weight};'>{yd['afr_fee_by']}</td></tr>"
                    dynamic_annual_rows += f"<tr><th>{lbl_ar_f_dt} (FY {y})</th><td style='color:{text_color}; font-weight:{font_weight};'>{yd['afr_fee_dt_disp']}</td></tr>"
                dynamic_annual_rows += f"<tr><th>{lbl_ar_dt} (FY {y})</th><td style='color:{text_color}; font-weight:{font_weight};'>{yd['ar_dt_disp']}</td></tr>"
                dynamic_annual_rows += f"<tr><th>{lbl_ar_st} (FY {y})</th><td style='color:{text_color}; font-weight:{font_weight};'>{yd['ar_cr_disp']}</td></tr>"
                if is_bvi:
                    dynamic_annual_rows += f"<tr><th>ES Fee Paid By (FY {y})</th><td style='color:{text_color}; font-weight:{font_weight};'>{yd['es_fee_by']}</td></tr>"
                    dynamic_annual_rows += f"<tr><th>ES Fee Paid Date (FY {y})</th><td style='color:{text_color}; font-weight:{font_weight};'>{yd['es_fee_dt_disp']}</td></tr>"
                    dynamic_annual_rows += f"<tr><th>ES Filed Date (FY {y})</th><td style='color:{text_color}; font-weight:{font_weight};'>{yd['es_dt_disp']}</td></tr>"
                    dynamic_annual_rows += f"<tr><th>ES Status (FY {y})</th><td style='color:{text_color}; font-weight:{font_weight};'>{yd['es_cr_disp']}</td></tr>"
        
        n2e_val = to_date(row.get('nd2a_eff_date'))
        n2f_val = to_date(row.get('nd2a_file_date'))
        n4e_val = to_date(row.get('nd4_eff_date'))
        n4f_val = to_date(row.get('nd4_file_date'))
        nn6_e_val = to_date(row.get('nn6_eff_date'))
        nn6_f_val = to_date(row.get('nn6_file_date'))

        has_hk_sec = bool(n2e_val or n2f_val or n4e_val or n4f_val)
        has_nonhk_sec = bool(nn6_e_val or nn6_f_val)

        dynamic_sec_rows = ""
        if place == 'HK' and not is_branch:
            if has_hk_sec:
                dynamic_sec_rows += f"""<div class="section-group"><div class="section-bar">Company Secretary Actions</div><table class="info-table"><tr><th>ND2A Eff Date</th><td>{fmt_date(row.get('nd2a_eff_date'))}</td></tr><tr><th>ND4 Eff Date</th><td>{fmt_date(row.get('nd4_eff_date'))}</td></tr></table></div>"""
        elif is_hk_reg and not is_branch:
            if has_nonhk_sec:
                dynamic_sec_rows += f"""<div class="section-group"><div class="section-bar">Non-HK Company Secretary Actions</div><table class="info-table"><tr><th>NN6 Eff Date</th><td>{fmt_date(row.get('nn6_eff_date'))}</td></tr></table></div>"""

        remark_val = str(row.get('remark', ''))
        if remark_val == 'None' or not remark_val: remark_val = 'No remarks.'

        this_cg = "" if hide_client_group else cg_row_html.replace('__CLIENT_GROUP__', str(row.get('client_group', '')))
        
        card_html = f"""<div class="company-container"><table class="main-table"><thead><tr><td><div class="header-content"><div class="name-en">{disp_en}</div><div class="name-ch">{str(ch_name)}</div>{biz_html}</div></td></tr></thead><tbody><tr><td><div class="company-card"><div class="section-group"><div class="section-bar">Registration Details</div><table class="info-table">{this_cg}<tr><th>Incorp Place</th><td>{display_place}</td></tr>{dynamic_place_rows}{dynamic_hk_rows}<tr><th>Company Type</th><td>{str(row.get('co_type', ''))}</td></tr></table></div><div class="section-group"><div class="section-bar">Addresses</div><table class="info-table"><tr><th>Registered Address</th><td>{str(row.get('reg_addr', ''))}</td></tr><tr><th>Correspondence Address</th><td>{str(row.get('corres_addr', ''))}</td></tr></table></div><div class="section-group"><div class="section-bar">Items Storage</div><table class="info-table"><tr><th>Round Stamp</th><td>{str(row.get('round_loc', ''))}</td></tr><tr><th>Signature Chop</th><td>{str(row.get('sign_loc', ''))}</td></tr><tr><th>Common Seal</th><td>{str(row.get('seal_loc', ''))}</td></tr></table></div><div class="section-group"><div class="section-bar">Remarks</div><div style="padding: 8px 15px; font-size: 10.5pt; color: #2c3e50; white-space: pre-wrap;">{remark_val}</div></div>{dynamic_sec_rows}<div class="section-group"><div class="section-bar">Compliance Filings (Yearly)</div><table class="info-table">{dynamic_annual_rows}</table></div></div></td></tr></tbody></table></div>"""
        full_doc = html_head + card_html + "</body></html>"
        docs.append(HTML(string=full_doc).render())

    if docs:
        all_pages = []
        for doc in docs: all_pages.extend(doc.pages)
        buf = io.BytesIO()
        docs[0].copy(all_pages).write_pdf(buf)
        return buf.getvalue()
    return b""

@st.cache_data(show_spinner=False)
def generate_general_excel(selected_df, hide_client_group=False):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    
    font_header = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    font_data = Font(name="Arial", size=10)
    font_red = Font(name="Arial", size=10, color="FF0000", bold=True)
    font_yellow = Font(name="Arial", size=10, color="FF9900", bold=True)
    font_green = Font(name="Arial", size=10, color="00B050", bold=True)
    font_grey = Font(name="Arial", size=10, color="7F8C8D", italic=True)

    fill_header = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    thin_border = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))

    groups = selected_df['client_group'].unique() if 'client_group' in selected_df.columns else ['Companies']
    groups = sorted([g for g in groups if pd.notna(g)])
    if not groups: groups = ['Companies']

    for g in groups:
        safe_title = str(g).replace("/", "_").replace("\\", "_").replace("[", "").replace("]", "").replace("*", "").replace(":", "").replace("?", "")
        safe_title = safe_title[:31] if safe_title.strip() else "Ungrouped"
        ws = wb.create_sheet(title=safe_title)
        ws.views.sheetView[0].showGridLines = True
        
        group_df = selected_df[selected_df['client_group'] == g] if 'client_group' in selected_df.columns else selected_df
        export_records = group_df.to_dict('records')
        processed_records = []
        
        for row in export_records:
            base_date = get_base_date(row)
            if not base_date and row.get('incorp_place') not in ['HK', '']: base_date = to_date(row.get('incorp_date'))
            incorp_year = base_date.year if base_date else None
            
            branch = str(row.get('branch_code', '000')).strip()
            if branch in ['None', 'nan', '', '<NA>']: branch = '000'
            is_branch = branch != '000'
            cess_date = to_date(row.get('cessation_date'))
            
            row['Branch Code'] = branch 
            row['Business Name'] = row.get('biz_name', '')
            
            br_no_raw = str(row.get('br_no', '')).strip()
            if br_no_raw:
                companies_with_branches = set(selected_df[selected_df['branch_code'] != '000']['name_en'])
                if row.get('name_en') in companies_with_branches: row['BR No.'] = f"{br_no_raw}-{branch}"
                else: row['BR No.'] = br_no_raw
            else: row['BR No.'] = ''
                 
            comp_rec_str = str(row.get('compliance_records', '{}'))
            try: rec_dict = json.loads(comp_rec_str)
            except: rec_dict = {}
            if not isinstance(rec_dict, dict): rec_dict = {}
            
            prev_br_by = 'Firm'; prev_afr_fee_by = 'Firm'; prev_es_fee_by = 'Firm'; prev_hk_ar_fee_by = 'Firm'
            is_bvi = str(row.get('incorp_place', '')) not in ['HK', ''] and not str(row.get('is_hk_registered', 'False')).strip().lower() in ['true', 'yes', '1']
            
            for y in report_years:
                y_str = str(y)
                y_data = rec_dict.get(y_str, {})
                
                raw_br_by = str(y_data.get('fee_by', y_data.get('br_paid_by', ''))).strip()
                if raw_br_by: br_by = raw_br_by
                else: br_by = prev_br_by if prev_br_by != 'N/A' else 'Firm'
                
                raw_afr_fee_by = str(y_data.get('afr_fee_by', '')).strip()
                if raw_afr_fee_by: afr_fee_by = raw_afr_fee_by
                else: afr_fee_by = prev_afr_fee_by if prev_afr_fee_by != 'N/A' else 'Firm'
                
                raw_es_fee_by = str(y_data.get('es_fee_by', '')).strip()
                if raw_es_fee_by: es_fee_by = raw_es_fee_by
                else: es_fee_by = prev_es_fee_by if prev_es_fee_by != 'N/A' else 'Firm'
                
                raw_hk_ar_fee_by = str(y_data.get('hk_ar_fee_by', '')).strip()
                if raw_hk_ar_fee_by: hk_ar_fee_by = raw_hk_ar_fee_by
                else: hk_ar_fee_by = prev_hk_ar_fee_by if prev_hk_ar_fee_by != 'N/A' else 'Firm'
                
                if is_branch and cess_date and y >= cess_date.year: br_by = "N/A"
                    
                prev_br_by = br_by; prev_afr_fee_by = afr_fee_by; prev_es_fee_by = es_fee_by; prev_hk_ar_fee_by = hk_ar_fee_by
                
                if incorp_year and y < incorp_year:
                    row[f'{y} Fee Paid By'] = 'N/A'; row[f'{y} Fee Paid Date'] = ''
                    row[f'{y} AR/AFR Fee Paid By'] = 'N/A'; row[f'{y} AR/AFR Fee Paid Date'] = ''
                    row[f'{y} AR/AFR Filed Date'] = ''; row[f'{y} AR/AFR Status'] = 'N/A'
                    row[f'{y} ES Fee Paid By'] = 'N/A'; row[f'{y} ES Fee Paid Date'] = ''
                    row[f'{y} ES Filed Date'] = ''; row[f'{y} ES Status'] = 'N/A'
                    continue
                elif incorp_year and y == incorp_year:
                    br_dt_val = to_date(y_data.get('fee_date', y_data.get('br_date')))
                    row[f'{y} Fee Paid By'] = br_by; row[f'{y} Fee Paid Date'] = br_dt_val.strftime('%Y/%m/%d') if br_dt_val else ('Pending' if not is_bvi else 'Exempt (1st Year)')
                    row[f'{y} AR/AFR Fee Paid By'] = afr_fee_by if is_bvi else hk_ar_fee_by; row[f'{y} AR/AFR Fee Paid Date'] = 'Exempt (1st Year)' if is_bvi else 'N/A (Exempt)'
                    row[f'{y} AR/AFR Filed Date'] = 'Exempt (1st Year)'; row[f'{y} AR/AFR Status'] = 'Exempt'
                    row[f'{y} ES Fee Paid By'] = es_fee_by if is_bvi else 'N/A'; row[f'{y} ES Fee Paid Date'] = 'Exempt (1st Year)' if is_bvi else 'N/A'
                    row[f'{y} ES Filed Date'] = 'Exempt (1st Year)' if is_bvi else 'N/A'; row[f'{y} ES Status'] = 'Exempt' if is_bvi else 'N/A'
                    continue
                elif is_branch and cess_date and y >= cess_date.year:
                    row[f'{y} Fee Paid By'] = 'N/A'; row[f'{y} Fee Paid Date'] = ''
                    row[f'{y} AR/AFR Fee Paid By'] = 'N/A'; row[f'{y} AR/AFR Fee Paid Date'] = ''
                    row[f'{y} AR/AFR Filed Date'] = ''; row[f'{y} AR/AFR Status'] = 'N/A (Branch)'
                    row[f'{y} ES Fee Paid By'] = 'N/A'; row[f'{y} ES Fee Paid Date'] = ''
                    row[f'{y} ES Filed Date'] = ''; row[f'{y} ES Status'] = 'N/A (Branch)'
                    continue
                
                ar_dt_val = to_date(y_data.get('ar_date'))
                es_dt_val = to_date(y_data.get('es_date'))
                
                ar_cr_status = str(y_data.get('ar_cr_status', '')).strip()
                if ar_dt_val: ar_cr_status = 'Completed'
                elif not ar_cr_status: ar_cr_status = 'Pending'
                
                es_status = str(y_data.get('es_status', '')).strip()
                if es_dt_val: es_status = 'Completed'
                elif not es_status: es_status = 'Pending'
                
                br_d_val = to_date(y_data.get('fee_date', y_data.get('br_date')))
                afr_fee_dt_val = to_date(y_data.get('afr_fee_date'))
                hk_ar_fee_dt_val = to_date(y_data.get('hk_ar_fee_date'))
                es_fee_dt_val = to_date(y_data.get('es_fee_date'))
                
                row[f'{y} Fee Paid By'] = br_by
                row[f'{y} Fee Paid Date'] = br_d_val.strftime('%Y/%m/%d') if br_d_val else 'Pending'
                
                if is_branch:
                    row[f'{y} AR/AFR Fee Paid By'] = 'N/A'; row[f'{y} AR/AFR Fee Paid Date'] = ''; row[f'{y} AR/AFR Filed Date'] = ''; row[f'{y} AR/AFR Status'] = 'N/A (Branch)'
                    row[f'{y} ES Fee Paid By'] = 'N/A'; row[f'{y} ES Fee Paid Date'] = ''; row[f'{y} ES Filed Date'] = ''; row[f'{y} ES Status'] = 'N/A (Branch)'
                else:
                    row[f'{y} AR/AFR Fee Paid By'] = afr_fee_by if is_bvi else hk_ar_fee_by
                    row[f'{y} AR/AFR Fee Paid Date'] = afr_fee_dt_val.strftime('%Y/%m/%d') if is_bvi and afr_fee_dt_val else (hk_ar_fee_dt_val.strftime('%Y/%m/%d') if not is_bvi and hk_ar_fee_dt_val else '')
                    if ar_cr_status in ['Exempt (Dormant)', 'Included in Agent Fee']: row[f'{y} AR/AFR Filed Date'] = ''
                    else: row[f'{y} AR/AFR Filed Date'] = ar_dt_val.strftime('%Y/%m/%d') if ar_dt_val else 'Pending'
                    row[f'{y} AR/AFR Status'] = ar_cr_status
                    
                    row[f'{y} ES Fee Paid By'] = es_fee_by if is_bvi else 'N/A'
                    row[f'{y} ES Fee Paid Date'] = es_fee_dt_val.strftime('%Y/%m/%d') if es_fee_dt_val and is_bvi else ''
                    if es_status == 'Exempt' or not is_bvi: row[f'{y} ES Filed Date'] = ''
                    else: row[f'{y} ES Filed Date'] = es_dt_val.strftime('%Y/%m/%d') if es_dt_val else 'Pending'
                    row[f'{y} ES Status'] = es_status if is_bvi else 'N/A'

            for col in ["incorp_date", "hk_incorp_date", "br_ref_date", "ar_ref_date", "cessation_date", "nd2a_eff_date", "nd2a_file_date", "nd4_eff_date", "nd4_file_date", "nn6_eff_date", "nn6_file_date", "dissolution_date"]:
                val = to_date(row.get(col))
                row[col] = val.strftime('%Y/%m/%d') if val else ""

            processed_records.append(row)

        df_export = pd.DataFrame(processed_records)
        col_mapping = {
            'client_group': 'Client Group', 'name_en': 'Company Name EN', 'name_ch': 'Company Name CH', 
            'Business Name': 'Business Name', 'incorp_place': 'Incorp Place', 'incorp_place_others': 'Incorp Place Others', 
            'incorp_date': 'Incorp Date', 'ci_no': 'CI No.', 'is_hk_registered': 'Non-HK Registered in HK', 
            'hk_incorp_date': 'HK Incorp Date', 'hk_ci_no': 'HK CI No.', 'BR No.': 'BR No.', 
            'Branch Code': 'Branch Code', 'co_type': 'Company Type', 'reg_addr': 'Registered Address', 
            'corres_addr': 'Correspondence Address', 'round_loc': 'Round Stamp', 'sign_loc': 'Signature Chop', 
            'seal_loc': 'Common Seal', 'br_ref_date': 'BR Ref Date', 'ar_ref_date': 'AR Ref Date', 
            'cessation_date': 'Cessation Date', 'agent': 'Registered Agent', 'year_end': 'Financial Year End', 'billing_mode': 'Billing Mode',
            'nd2a_eff_date': 'ND2A Eff Date', 'nd2a_file_date': 'ND2A File Date', 
            'nd2a_download': 'ND2A Download', 'nd4_eff_date': 'ND4 Eff Date', 'nd4_file_date': 'ND4 File Date', 
            'nd4_download': 'ND4 Download', 'nn6_eff_date': 'NN6 Eff Date', 'nn6_file_date': 'NN6 File Date', 
            'nn6_download': 'NN6 Download', 'dissolution_date': 'Dissolution Date', 'remark': 'Remark'
        }
        df_export.rename(columns=col_mapping, inplace=True, errors='ignore')
        base_cols_ordered = list(col_mapping.values())
        base_cols_ordered.remove('Remark')
        
        dyn_cols = []
        for y in report_years: dyn_cols.extend([f"{y} Fee Paid By", f"{y} Fee Paid Date", f"{y} AR/AFR Fee Paid By", f"{y} AR/AFR Fee Paid Date", f"{y} AR/AFR Filed Date", f"{y} AR/AFR Status", f"{y} ES Fee Paid By", f"{y} ES Fee Paid Date", f"{y} ES Filed Date", f"{y} ES Status"])
        
        headers = [c for c in base_cols_ordered if c in df_export.columns] + [c for c in dyn_cols if c in df_export.columns] + ['Remark']
        if hide_client_group and 'Client Group' in headers: headers.remove('Client Group')
            
        ws.merge_cells(f"A1:{get_column_letter(len(headers))}1")
        ws["A1"] = f"Company Report - Group: {g} (Total: {len(df_export)} records | Generated on: {datetime.now(HKT).strftime('%Y/%m/%d %H:%M')})"
        ws["A1"].font = Font(name="Arial", size=14, bold=True, color="1F497D")
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 30
        
        for col_idx, text in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col_idx, value=text)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
        ws.row_dimensions[3].height = 25
        
        current_row = 4
        for _, item in df_export.iterrows():
            for col_idx, h in enumerate(headers, 1):
                val = str(item.get(h, ""))
                if val in ['nan', 'None', '<NA>']: val = ""
                cell = ws.cell(row=current_row, column=col_idx, value=val)
                cell.font = font_data
                cell.border = thin_border
                if current_row % 2 == 0: cell.fill = fill_zebra
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                
                if "Status" in h:
                    if "Overdue" in val or "Returned" in val: cell.font = font_red
                    elif "Due Soon" in val or "Processing" in val: cell.font = font_yellow
                    elif "Exempt" in val or "Pending" in val or "N/A" in val or "Included" in val: cell.font = font_grey
                    elif "Completed" in val: cell.font = font_green

            ws.row_dimensions[current_row].height = 20
            current_row += 1
            
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.row == 1: continue 
                if cell.value: max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = max(min(max_len + 4, 50), 12)

    if len(wb.sheetnames) == 0: wb.create_sheet("No Data")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

@st.cache_data(show_spinner=False)
def generate_beautiful_excel(df, place_title="All Places", hide_client_group=False):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    
    font_header = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    font_data = Font(name="Arial", size=10)
    font_red = Font(name="Arial", size=10, color="FF0000", bold=True)
    font_yellow = Font(name="Arial", size=10, color="FF9900", bold=True)
    font_green = Font(name="Arial", size=10, color="00B050", bold=True)
    font_grey = Font(name="Arial", size=10, color="7F8C8D", italic=True)

    fill_header = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    thin_border = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))

    headers = ["Client Group", "Company Name EN", "Company Name CH", "Business Name"]
    if place_title == "All Places": headers.append("Incorp Place")
    headers.extend(["Year", "Anniversary (MM/DD)", "Reg No. (BR/CI)", "Fee Paid By", "Fee Paid Date", "Fee Deadline", "Fee Status"])
    
    if place_title == "HK":
        has_ar = 'AR Deadline' in df.columns
        if has_ar: headers.extend(["AR Fee By", "AR Fee Date", "AR Filed Date", "AR Deadline", "AR Status"])
    elif place_title in ["BVI", "Cayman Island", "Others"]:
        has_afr = 'AFR Deadline' in df.columns
        has_es = 'ES Deadline' in df.columns
        if has_afr: headers.extend(["AFR Fee By", "AFR Fee Date", "AFR Filed Date", "AFR Deadline", "AFR Status"])
        if has_es: headers.extend(["ES Fee By", "ES Fee Date", "ES Filed Date", "ES Deadline", "ES Status"])
    else:
        has_combo = 'AR/AFR Deadline' in df.columns
        has_es = 'ES Deadline' in df.columns
        if has_combo: headers.extend(["AR/AFR Fee By", "AR/AFR Fee Date", "AR/AFR Filed Date", "AR/AFR Deadline", "AR/AFR Status"])
        if has_es: headers.extend(["ES Fee By", "ES Fee Date", "ES Filed Date", "ES Deadline", "ES Status"])
        
    headers.append("Remark")
    if hide_client_group and "Client Group" in headers: headers.remove("Client Group")

    actual_headers = [h for h in headers if h in df.columns or h in ["Client Group", "Company Name EN", "Company Name CH", "Business Name", "Incorp Place", "Year", "Anniversary (MM/DD)", "Reg No. (BR/CI)", "Fee Paid By", "Fee Paid Date", "Fee Deadline", "Fee Status", "Remark"]]

    groups = df['Client Group'].unique() if 'Client Group' in df.columns else ['Outstanding']
    groups = sorted([g for g in groups if pd.notna(g)])
    if not groups: groups = ['Outstanding']

    for g in groups:
        safe_title = str(g).replace("/", "_").replace("\\", "_").replace("[", "").replace("]", "").replace("*", "").replace(":", "").replace("?", "")
        safe_title = safe_title[:31] if safe_title.strip() else "Ungrouped"
        ws = wb.create_sheet(title=safe_title)
        ws.views.sheetView[0].showGridLines = True

        ws.merge_cells(f"A1:{get_column_letter(len(actual_headers))}1")
        group_df = df[df['Client Group'] == g] if 'Client Group' in df.columns else df
        ws["A1"] = f"Outstanding Report - {place_title} (Group: {g} | Total: {len(group_df)} records | Generated on: {datetime.now(HKT).strftime('%Y/%m/%d %H:%M')})"
        ws["A1"].font = Font(name="Arial", size=14, bold=True, color="1F497D")
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 30

        for col_idx, text in enumerate(actual_headers, 1):
            cell = ws.cell(row=3, column=col_idx, value=text)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
        ws.row_dimensions[3].height = 25
        
        current_row = 4
        for _, item in group_df.iterrows():
            for col_idx, h in enumerate(actual_headers, 1):
                val_str = clean_status(item.get(h, "")) if item.get(h, "") else ""
                cell = ws.cell(row=current_row, column=col_idx, value=val_str)
                cell.font = font_data
                cell.border = thin_border
                if current_row % 2 == 0: cell.fill = fill_zebra
                
                if h in ["Client Group", "Incorp Place", "Year", "Anniversary (MM/DD)", "Reg No. (BR/CI)", "Fee Paid By", "Fee Paid Date", "Fee Deadline", "Fee Status", "AR/AFR Fee By", "AR/AFR Fee Date", "AR/AFR Filed Date", "AR/AFR Deadline", "AR/AFR Status", "AR Fee By", "AR Fee Date", "AR Filed Date", "AR Deadline", "AR Status", "AFR Fee By", "AFR Fee Date", "AFR Filed Date", "AFR Deadline", "AFR Status", "ES Fee By", "ES Fee Date", "ES Filed Date", "ES Deadline", "ES Status"]:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else: cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                    
                if "Status" in h:
                    if "Overdue" in val_str or "Returned" in val_str: cell.font = font_red
                    elif "Due Soon" in val_str or "Processing" in val_str: cell.font = font_yellow
                    elif "Exempt" in val_str or "Not Incorporated" in val_str or "Pending" in val_str or "Branch" in val_str or "Cessed" in val_str or "Included" in val_str: cell.font = font_grey
                    else: cell.font = font_green
                        
            ws.row_dimensions[current_row].height = 20
            current_row += 1

        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.row == 1: continue 
                if cell.value: max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = max(min(max_len + 4, 50), 15)

    if len(wb.sheetnames) == 0: wb.create_sheet("No Data")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

@st.cache_data(show_spinner=False)
def generate_outstanding_pdf(df, place_title="All Places", hide_client_group=False):
    now_str = datetime.now(HKT).strftime("%Y/%m/%d %H:%M")
    
    headers = []
    if not hide_client_group: headers.append("Client Group")
    headers.extend(["Company Name EN"])
    if place_title == "All Places": headers.append("Place")
    headers.extend(["Year", "Anniv<br>(MM/DD)", "Reg No.<br>(BR/CI)", "Fee By", "Fee Date", "Fee DL & Status"])
    
    has_ar = 'AR Deadline' in df.columns
    has_afr = 'AFR Deadline' in df.columns
    has_combo = 'AR/AFR Deadline' in df.columns
    has_es = 'ES Deadline' in df.columns
    
    if has_ar: headers.extend(["AR Fee By", "AR Paid Dt", "AR Filed", "AR DL & Status"])
    elif has_afr: headers.extend(["AFR Fee By", "AFR Paid Dt", "AFR Filed", "AFR DL & Status"])
    elif has_combo: headers.extend(["AR/AFR Fee By", "AR/AFR Paid Dt", "AR/AFR Filed", "AR/AFR DL & Status"])
        
    if has_es: headers.extend(["ES Fee By", "ES Paid Dt", "ES Filed", "ES DL & Status"])
    headers.append("Remark")
    
    colspan = str(len(headers))
    th_html = "".join([f"<th>{h}</th>" for h in headers])

    html = f"""<html><head><meta charset="UTF-8"><link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;700&display=swap" rel="stylesheet">
        <style>
            @page {{ size: A4 landscape; margin: 10mm; background-color: #ffffff; 
                @bottom-left {{ content: "Outstanding Report | Generated on: {now_str}"; font-size: 8pt; color: #7f8c8d; font-family: 'Noto Sans TC', sans-serif; }}
                @bottom-right {{ content: counter(page) " of " counter(pages) " Page(s)"; font-size: 8pt; color: #7f8c8d; font-family: 'Noto Sans TC', sans-serif; }}
            }}
            body {{ font-family: 'Noto Sans TC', sans-serif; font-size: 7.5pt; color: #2c3e50; margin: 0; padding: 0; }}
            table {{ width: 100%; border-collapse: collapse; table-layout: fixed; }}
            thead {{ display: table-header-group; }}
            tr {{ page-break-inside: avoid; }}
            th {{ background-color: #1f497d; color: white; padding: 4px 2px; border: 1px solid #d9d9d9; font-size: 6.5pt; text-align: center; vertical-align: middle; word-wrap: break-word; }}
            td {{ padding: 4px 2px; border: 1px solid #d9d9d9; text-align: center; vertical-align: middle; word-wrap: break-word; }}
            tr:nth-child(even) td {{ background-color: #f8f9fa; }}
            .text-left {{ text-align: left; font-weight: bold; color: #2980b9; padding-left: 3px; }}
            .report-header-cell {{ border: none !important; background-color: white !important; text-align: left !important; padding: 0 0 10px 0 !important; }}
        </style></head><body><table><thead><tr><td colspan="{colspan}" class="report-header-cell"><h2 style="color: #1f497d; margin: 0 0 5px 0;">Outstanding Report - {place_title} <span style="font-size: 11pt; color: #7f8c8d; font-weight: normal;">(Total: {len(df)} records)</span></h2></td></tr><tr>{th_html}</tr></thead><tbody>"""
    
    for _, r in df.iterrows():
        br_val = clean_status(r.get('Fee Status', ''))
        
        if has_ar:
            ar_afr_dl = r.get('AR Deadline', '')
            ar_val = clean_status(r.get('AR Status', ''))
            ar_afr_by = r.get('AR Fee By', '')
            ar_afr_dt = r.get('AR Fee Date', '')
            ar_afr_fd = r.get('AR Filed Date', '')
        elif has_afr:
            ar_afr_dl = r.get('AFR Deadline', '')
            ar_val = clean_status(r.get('AFR Status', ''))
            ar_afr_by = r.get('AFR Fee By', '')
            ar_afr_dt = r.get('AFR Fee Date', '')
            ar_afr_fd = r.get('AFR Filed Date', '')
        else:
            ar_afr_dl = r.get('AR/AFR Deadline', '')
            ar_val = clean_status(r.get('AR/AFR Status', ''))
            ar_afr_by = r.get('AR/AFR Fee By', '')
            ar_afr_dt = r.get('AR/AFR Fee Date', '')
            ar_afr_fd = r.get('AR/AFR Filed Date', '')
            
        es_val = clean_status(r.get('ES Status', ''))
        
        def get_color(v):
            if "Overdue" in v or "Returned" in v: return "#ff0000"
            if "Due Soon" in v or "Processing" in v: return "#ff9900"
            if "Exempt" in v or "Not Incorporated" in v or "Pending" in v or "Branch" in v or "Cessed" in v or "Included" in v: return "#7f8c8d"
            return "#00b050"
            
        br_color = get_color(br_val); ar_color = get_color(ar_val); es_color = get_color(es_val)
        name_en = r.get('Company Name EN', '')
        biz = str(r.get('Business Name', '')).strip()
        if biz and biz not in ['None', 'nan']: name_en += f"<br><span style='font-size: 5pt; color: #7f8c8d; font-weight: normal;'>Business Name: {biz}</span>"
            
        fee_dl_stat = f"{r.get('Fee Deadline', '')}<br><span style='color: {br_color}; font-size: 6.5pt;'>{br_val}</span>" if r.get('Fee Deadline') not in ["", "N/A", "Pending"] else r.get('Fee Deadline', '')
        afr_dl_stat = f"{ar_afr_dl}<br><span style='color: {ar_color}; font-size: 6.5pt;'>{ar_val}</span>" if ar_afr_dl not in ["", "N/A", "Pending"] else ar_afr_dl
        es_dl_stat = f"{r.get('ES Deadline', '')}<br><span style='color: {es_color}; font-size: 6.5pt;'>{es_val}</span>" if r.get('ES Deadline') not in ["", "N/A", "Pending"] else r.get('ES Deadline', '')
        
        row_html = f"<tr>"
        if not hide_client_group: row_html += f"<td>{r.get('Client Group', '')}</td>"
        row_html += f"<td class='text-left'>{name_en}</td>"
        if place_title == "All Places": row_html += f"<td>{r.get('Incorp Place', '')}</td>"
        row_html += f"<td style='font-weight: bold; color: #1f497d;'>{r.get('Year', '')}</td><td style='font-weight: bold;'>{r.get('Anniversary (MM/DD)', '')}</td><td style='font-weight: bold;'>{r.get('Reg No. (BR/CI)', '')}</td><td>{r.get('Fee Paid By', '')}</td><td>{r.get('Fee Paid Date', '')}</td><td>{fee_dl_stat}</td>"
        if has_ar or has_afr or has_combo: row_html += f"<td>{ar_afr_by}</td><td>{ar_afr_dt}</td><td>{ar_afr_fd}</td><td>{afr_dl_stat}</td>"
        if has_es: row_html += f"<td>{r.get('ES Fee By', '')}</td><td>{r.get('ES Fee Date', '')}</td><td>{r.get('ES Filed Date', '')}</td><td>{es_dl_stat}</td>"
        row_html += f"<td style='text-align: left; font-size: 6.5pt; color: #7f8c8d;'>{r.get('Remark', '')}</td></tr>"
        
        html += row_html
    html += "</tbody></table></body></html>"
    return HTML(string=html).write_pdf()

@st.cache_data(show_spinner=False)
def generate_inv_excel(df, year, month_disp, place_title="All Places", hide_client_group=False):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    font_header = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    font_data = Font(name="Arial", size=10)
    font_grey = Font(name="Arial", size=10, color="7F8C8D", italic=True)
    
    fill_header = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    thin_border = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))

    headers = ["Client Group", "Company Name EN", "Company Name CH", "Business Name"]
    if place_title == "All Places": headers.append("Incorp Place")
    headers.extend(["Agent", "Year", "Anniversary (MM/DD)", "Reg No. (BR/CI)", "Fee Paid By", "Billing Item", "Fee Deadline"])
    
    has_afr = 'AR/AFR Deadline' in df.columns
    has_es = 'ES Deadline' in df.columns
    if has_afr: headers.append("AR/AFR Deadline")
    if has_es: headers.append("ES Deadline")
    headers.extend(["Agent Deadline", "Invoice Status", "Invoice No.", "Remark"])
    
    if hide_client_group and "Client Group" in headers: headers.remove("Client Group")

    groups = df['Client Group'].unique() if 'Client Group' in df.columns else ['Invoicing']
    groups = sorted([g for g in groups if pd.notna(g)])
    if not groups: groups = ['Invoicing']

    for g in groups:
        safe_title = str(g).replace("/", "_").replace("\\", "_").replace("[", "").replace("]", "").replace("*", "").replace(":", "").replace("?", "")[:31] or "Ungrouped"
        ws = wb.create_sheet(title=safe_title)
        ws.views.sheetView[0].showGridLines = True

        ws.merge_cells(f"A1:{get_column_letter(len(headers))}1")
        group_df = df[df['Client Group'] == g] if 'Client Group' in df.columns else df
        ws["A1"] = f"Invoicing Schedule Report - {place_title} ({year} | Months: {month_disp} | Group: {g} | Total: {len(group_df)} records | Gen: {datetime.now(HKT).strftime('%Y/%m/%d %H:%M')})"
        ws["A1"].font = Font(name="Arial", size=14, bold=True, color="1F497D")
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 30

        for col_idx, text in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col_idx, value=text)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
        ws.row_dimensions[3].height = 25

        center_cols = ["Client Group", "Incorp Place", "Agent", "Year", "Anniversary (MM/DD)", "Reg No. (BR/CI)", "Fee Paid By", "Billing Item", "Fee Deadline", "AR/AFR Deadline", "ES Deadline", "Agent Deadline", "Invoice Status", "Invoice No."]

        current_row = 4
        for _, item in group_df.iterrows():
            ag_dl_raw = item.get("Agent Deadline", "")
            if pd.isna(ag_dl_raw) or str(ag_dl_raw).strip() in ['None', 'NaT', 'nan', '']:
                ag_dl_str = ""
            elif isinstance(ag_dl_raw, (date, datetime)):
                ag_dl_str = ag_dl_raw.strftime('%Y/%m/%d')
            else:
                ag_dl_str = str(ag_dl_raw)
                
            row_dict = {
                "Client Group": item.get("Client Group", ""), "Company Name EN": item.get("Company Name EN", ""), "Company Name CH": item.get("Company Name CH", ""),
                "Business Name": item.get("Business Name", ""), "Incorp Place": item.get("Incorp Place", ""), "Agent": item.get("Agent", ""), "Year": str(item.get("Year", "")),
                "Anniversary (MM/DD)": item.get("Anniversary (MM/DD)", ""), "Reg No. (BR/CI)": item.get("Reg No. (BR/CI)", ""), "Fee Paid By": item.get("Fee Paid By", ""),
                "Billing Item": item.get("Billing Item", ""), "Fee Deadline": item.get("Fee Deadline", ""), "AR/AFR Deadline": item.get("AR/AFR Deadline", ""),
                "ES Deadline": item.get("ES Deadline", ""), "Agent Deadline": ag_dl_str, "Invoice Status": clean_status(item.get("Invoice Status", "")), "Invoice No.": item.get("Invoice No.", ""), "Remark": item.get("Remark", "")
            }
            for col_idx, h in enumerate(headers, 1):
                val = str(row_dict.get(h, ""))
                cell = ws.cell(row=current_row, column=col_idx, value=clean_status(val) if h == "Billing Item" else val)
                cell.font = font_data
                cell.border = thin_border
                if current_row % 2 == 0: cell.fill = fill_zebra
                
                if h in center_cols: cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else: cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                
                if h == "Billing Item":
                    cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
                    if "Incorp" in val: cell.fill = PatternFill(start_color="9B59B6", end_color="9B59B6", fill_type="solid")
                    elif "AR & BR" in val or "Package" in val or "Gov Fee" in val: cell.fill = PatternFill(start_color="E67E22", end_color="E67E22", fill_type="solid")
                    elif "AR Only" in val or "AFR" in val or "ES" in val or "Itemized" in val: cell.fill = PatternFill(start_color="2980B9", end_color="2980B9", fill_type="solid")
                    elif "Branch" in val: cell.fill = PatternFill(start_color="27AE60", end_color="27AE60", fill_type="solid")
                    elif "Cessed" in val or "N/A" in val: cell.fill = PatternFill(start_color="E74C3C", end_color="E74C3C", fill_type="solid")
                    else:
                        cell.font = font_data
                        if current_row % 2 == 0: cell.fill = fill_zebra
                        else: cell.fill = PatternFill(fill_type=None)
                
                if h == "Invoice Status":
                    if "Pending" in val: cell.font = Font(name="Arial", size=10, color="FF9900", bold=True)
                    elif "Billed" in val: cell.font = Font(name="Arial", size=10, color="2980B9", bold=True)
                    elif "Paid" in val: cell.font = Font(name="Arial", size=10, color="00B050", bold=True)
                    elif "Accumulate" in val: cell.font = Font(name="Arial", size=10, color="9B59B6", bold=True)
                    else: cell.font = font_grey

            ws.row_dimensions[current_row].height = 20
            current_row += 1

        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.row == 1: continue 
                if cell.value: max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = max(min(max_len + 4, 50), 15)

    if len(wb.sheetnames) == 0: wb.create_sheet("No Data")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

@st.cache_data(show_spinner=False)
def generate_inv_pdf(df, year, month_disp, place_title="All Places", hide_client_group=False):
    now_str = datetime.now(HKT).strftime("%Y/%m/%d %H:%M")
    
    headers = []
    if not hide_client_group: headers.append("Client Group")
    headers.extend(["Company Name EN", "Company Name CH"])
    if place_title == "All Places": headers.append("Place")
    headers.extend(["Agent", "Year", "Anniv<br>(MM/DD)", "Reg No.<br>(BR/CI)", "Fee By", "Billing Item", "Fee Deadline"])
    
    has_afr = 'AR/AFR Deadline' in df.columns
    has_es = 'ES Deadline' in df.columns
    if has_afr or has_es: headers.append("AFR/ES Deadline")
    headers.extend(["Agent Deadline", "Inv Status", "Inv No.", "Remark"])
    
    colspan = str(len(headers))
    th_html = "".join([f"<th>{h}</th>" for h in headers])
    
    html = f"""<html><head><meta charset="UTF-8"><link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;700&display=swap" rel="stylesheet">
        <style>
            @page {{ size: A4 landscape; margin: 15mm; background-color: #ffffff; 
                @bottom-left {{ content: "Invoicing Schedule Report | Generated on: {now_str}"; font-size: 8pt; color: #7f8c8d; font-family: 'Noto Sans TC', sans-serif; }}
                @bottom-right {{ content: counter(page) " of " counter(pages) " Page(s)"; font-size: 8pt; color: #7f8c8d; font-family: 'Noto Sans TC', sans-serif; }}
            }}
            body {{ font-family: 'Noto Sans TC', sans-serif; font-size: 8pt; color: #2c3e50; margin: 0; padding: 0; }}
            table {{ width: 100%; border-collapse: collapse; }}
            thead {{ display: table-header-group; }}
            tr {{ page-break-inside: avoid; }}
            th {{ background-color: #1f497d; color: white; padding: 5px 3px; border: 1px solid #d9d9d9; font-size: 7pt; text-align: center; vertical-align: middle; word-wrap: break-word; }}
            td {{ padding: 5px 3px; border: 1px solid #d9d9d9; text-align: center; vertical-align: middle; word-wrap: break-word; font-size: 7.5pt; }}
            tr:nth-child(even) td {{ background-color: #f8f9fa; }}
            .text-left {{ text-align: left; font-weight: bold; color: #2980b9; }}
            .report-header-cell {{ border: none !important; background-color: white !important; text-align: left !important; padding: 0 0 10px 0 !important; }}
        </style></head><body><table><thead><tr><td colspan="{colspan}" class="report-header-cell"><h2 style="color: #1f497d; margin: 0 0 5px 0;">Invoicing Schedule Report - {place_title} ({year} | Months: {month_disp}) <span style="font-size: 11pt; color: #7f8c8d; font-weight: normal;">(Total: {len(df)} records)</span></h2></td></tr><tr>{th_html}</tr></thead><tbody>"""
    
    for _, r in df.iterrows():
        bill_raw = str(r.get('Billing Item', ''))
        bill_clean = clean_status(bill_raw)
        if "Incorp" in bill_raw: bill_html = f'<span style="background-color: #9b59b6; color: white; padding: 3px 6px; border-radius: 4px;">{bill_clean}</span>'
        elif "AR & BR" in bill_raw or "Package" in bill_raw or "Gov Fee" in bill_raw: bill_html = f'<span style="background-color: #e67e22; color: white; padding: 3px 6px; border-radius: 4px;">{bill_clean}</span>'
        elif "AR Only" in bill_raw or "AFR" in bill_raw or "ES" in bill_raw or "Itemized" in bill_raw: bill_html = f'<span style="background-color: #2980b9; color: white; padding: 3px 6px; border-radius: 4px;">{bill_clean}</span>'
        elif "Branch" in bill_raw: bill_html = f'<span style="background-color: #27ae60; color: white; padding: 3px 6px; border-radius: 4px;">{bill_clean}</span>'
        elif "Cessed" in bill_raw or "N/A" in bill_raw: bill_html = f'<span style="background-color: #e74c3c; color: white; padding: 3px 6px; border-radius: 4px;">{bill_clean}</span>'
        else: bill_html = bill_clean
            
        name_en = r.get('Company Name EN', '')
        biz = str(r.get('Business Name', '')).strip()
        if biz and biz not in ['None', 'nan']: name_en += f"<br><span style='font-size: 6.5pt; color: #7f8c8d; font-weight: normal;'>Business Name: {biz}</span>"
            
        ar_dl = str(r.get('AR/AFR Deadline', '')).strip()
        es_dl = str(r.get('ES Deadline', '')).strip()
        combo_dl = []
        if ar_dl and ar_dl not in ['N/A', '']: combo_dl.append(f"AFR/AR: {ar_dl}")
        if es_dl and es_dl not in ['N/A', '']: combo_dl.append(f"ES: {es_dl}")
        combo_dl_str = "<br>".join(combo_dl) if combo_dl else "N/A"
        
        ag_dl_raw = r.get('Agent Deadline', '')
        if pd.isna(ag_dl_raw) or str(ag_dl_raw).strip() in ['None', 'NaT', 'nan', '']:
            ag_dl_str = "N/A"
        elif isinstance(ag_dl_raw, (date, datetime)):
            ag_dl_str = ag_dl_raw.strftime('%Y/%m/%d')
        else:
            ag_dl_str = str(ag_dl_raw)
        
        inv_st = clean_status(r.get('Invoice Status', ''))
        st_color = "#7f8c8d"
        if "Pending" in inv_st: st_color = "#ff9900"
        elif "Billed" in inv_st: st_color = "#2980b9"
        elif "Paid" in inv_st: st_color = "#00b050"
        elif "Accumulate" in inv_st: st_color = "#9b59b6"
        
        row_html = "<tr>"
        if not hide_client_group: row_html += f"<td>{r.get('Client Group', '')}</td>"
        row_html += f"<td class='text-left'>{name_en}</td><td class='text-left'>{r.get('Company Name CH', '')}</td>"
        if place_title == "All Places": row_html += f"<td>{r.get('Incorp Place', '')}</td>"
        row_html += f"<td>{r.get('Agent', '')}</td>"
        row_html += f"<td style='font-weight: bold; color: #1f497d;'>{r.get('Year', '')}</td><td style='font-weight: bold;'>{r.get('Anniversary (MM/DD)', '')}</td><td style='font-weight: bold;'>{r.get('Reg No. (BR/CI)', '')}</td><td>{r.get('Fee Paid By', '')}</td><td style='font-weight: bold;'>{bill_html}</td><td>{r.get('Fee Deadline', '')}</td>"
        if has_afr or has_es: row_html += f"<td>{combo_dl_str}</td>"
        row_html += f"<td style='font-weight: bold; color: #8e44ad;'>{ag_dl_str}</td>"
        row_html += f"<td style='font-weight: bold; color: {st_color};'>{inv_st}</td><td style='font-weight: bold;'>{r.get('Invoice No.', '')}</td><td style='text-align: left; color: #7f8c8d;'>{r.get('Remark', '')}</td></tr>"
        
        html += row_html
    html += "</tbody></table></body></html>"
    return HTML(string=html).write_pdf()

@st.cache_data(show_spinner=False)
def create_zip_pdfs(df, report_type="All", year=None, month_disp=None, place_title="All Places"):
    now_d = datetime.now(HKT).strftime('%Y%m%d')
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as zip_file:
        col_name = 'Client Group' if 'Client Group' in df.columns else 'client_group'
        groups = df[col_name].unique()
        for g in groups:
            group_df = df[df[col_name] == g]
            safe_g = str(g).replace("/", "_").replace("\\", "_")
            if not safe_g.strip(): safe_g = "Ungrouped"
            
            if report_type == "All": pdf_bytes = generate_custom_pdf(group_df, hide_client_group=True); filename = f"{safe_g}_Company_Report_{now_d}.pdf"
            elif report_type == "Outstanding": pdf_bytes = generate_outstanding_pdf(group_df, place_title, hide_client_group=True); filename = f"{safe_g}_Outstanding_{place_title}_{now_d}.pdf"
            elif report_type == "Invoicing": pdf_bytes = generate_inv_pdf(group_df, year, month_disp, place_title, hide_client_group=True); filename = f"{safe_g}_Invoicing_{place_title}_{year}_{month_disp}_{now_d}.pdf"
            zip_file.writestr(filename, pdf_bytes)
    return zip_buffer.getvalue()

@st.cache_data(show_spinner=False)
def create_zip_excels(df, report_type="All", year=None, month_disp=None, place_title="All Places"):
    now_d = datetime.now(HKT).strftime('%Y%m%d')
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as zip_file:
        col_name = 'Client Group' if 'Client Group' in df.columns else 'client_group'
        groups = df[col_name].unique()
        for g in groups:
            group_df = df[df[col_name] == g]
            safe_g = str(g).replace("/", "_").replace("\\", "_")
            if not safe_g.strip(): safe_g = "Ungrouped"
            
            if report_type == "All": excel_bytes = generate_general_excel(group_df, hide_client_group=True); filename = f"{safe_g}_Company_Report_{now_d}.xlsx"
            elif report_type == "Outstanding": excel_bytes = generate_beautiful_excel(group_df, place_title, hide_client_group=True); filename = f"{safe_g}_Outstanding_{place_title}_{now_d}.xlsx"
            elif report_type == "Invoicing": excel_bytes = generate_inv_excel(group_df, year, month_disp, place_title, hide_client_group=True); filename = f"{safe_g}_Invoicing_{place_title}_{year}_{month_disp}_{now_d}.xlsx"
            zip_file.writestr(filename, excel_bytes)
    return zip_buffer.getvalue()
# --- 5. Dashboard ---
if choice == "📊 Dashboard":
    st.header("📊 Compliance Overview")
    df_raw = pd.read_sql("SELECT * FROM companies", engine)
    
    df_raw['branch_code'] = df_raw['branch_code'].fillna('000').astype(str).replace(['', 'None', 'nan', '<NA>'], '000')
    df_raw['biz_name'] = df_raw['biz_name'].fillna('').astype(str).replace(['None', 'nan', '<NA>'], '')
    
    groups = pd.read_sql("SELECT group_name FROM client_groups", engine)['group_name'].tolist()
    sorted_groups = sorted([g for g in groups if isinstance(g, str)])
    
    if not df_raw.empty:
        for col in ["incorp_date", "hk_incorp_date", "nd2a_eff_date", "nd4_eff_date", "nd2a_file_date", "nd4_file_date", "nn6_eff_date", "nn6_file_date", "dissolution_date", "ar_ref_date", "br_ref_date", "cessation_date"]:
            if col in df_raw.columns: df_raw[col] = pd.to_datetime(df_raw[col], errors='coerce').dt.date
            
        today = datetime.now(HKT).date()
        outstanding_records = []
        updated_records = []
        
        raw_dict_list = df_raw.to_dict('records')
        companies_with_branches = set(df_raw[df_raw['branch_code'] != '000']['name_en'])
        
        for row in raw_dict_list:
            comp_rec_str = row.get('compliance_records')
            try: comp_rec = json.loads(comp_rec_str) if isinstance(comp_rec_str, str) else {}
            except: comp_rec = {}
            if not isinstance(comp_rec, dict): comp_rec = {}
            
            place = str(row.get('incorp_place', ''))
            is_hk_reg = str(row.get('is_hk_registered', 'False')).strip().lower() in ['true', 'yes', 'y', '1']
            is_bvi = place not in ['HK', ''] and not is_hk_reg
            is_hybrid = is_hk_reg and place not in ['HK', '']
            
            base_date = get_base_date(row)
            if not base_date and is_bvi: base_date = to_date(row.get('incorp_date'))
            incorp_year = base_date.year if base_date else None
            
            cess_date = to_date(row.get('cessation_date'))
            branch_code = str(row.get('branch_code', '000')).strip()
            is_branch = branch_code != '000'
            has_branch = row.get('name_en') in companies_with_branches
            
            prev_br_by = 'Firm'; prev_afr_fee_by = 'Firm'; prev_es_fee_by = 'Firm'; prev_hk_ar_fee_by = 'Firm'
            
            for y in active_years:
                y_str = str(y)
                y_data = comp_rec.get(y_str, {})
                
                raw_br_by = str(y_data.get('fee_by', y_data.get('br_paid_by', ''))).strip()
                if raw_br_by: br_by = raw_br_by
                else: br_by = prev_br_by if prev_br_by != 'N/A' else 'Firm'
                
                raw_afr_fee_by = str(y_data.get('afr_fee_by', '')).strip()
                if raw_afr_fee_by: afr_fee_by = raw_afr_fee_by
                else: afr_fee_by = prev_afr_fee_by if prev_afr_fee_by != 'N/A' else 'Firm'
                
                raw_es_fee_by = str(y_data.get('es_fee_by', '')).strip()
                if raw_es_fee_by: es_fee_by = raw_es_fee_by
                else: es_fee_by = prev_es_fee_by if prev_es_fee_by != 'N/A' else 'Firm'
                
                raw_hk_ar_fee_by = str(y_data.get('hk_ar_fee_by', '')).strip()
                if raw_hk_ar_fee_by: hk_ar_fee_by = raw_hk_ar_fee_by
                else: hk_ar_fee_by = prev_hk_ar_fee_by if prev_hk_ar_fee_by != 'N/A' else 'Firm'
                
                if incorp_year and y < incorp_year:
                    br_by, afr_fee_by, es_fee_by, hk_ar_fee_by = 'N/A', 'N/A', 'N/A', 'N/A'
                if is_branch and cess_date and y >= cess_date.year:
                    br_by = "N/A"
                    
                prev_br_by, prev_afr_fee_by, prev_es_fee_by, prev_hk_ar_fee_by = br_by, afr_fee_by, es_fee_by, hk_ar_fee_by
                
                row[f'{y}_br_paid_by'] = br_by
                row[f'{y}_afr_fee_by'] = afr_fee_by if is_bvi else hk_ar_fee_by
                row[f'{y}_es_fee_by'] = es_fee_by
                
                br_dt_val = to_date(y_data.get('fee_date', y_data.get('br_date')))
                afr_fee_dt_val = to_date(y_data.get('afr_fee_date'))
                hk_ar_fee_dt_val = to_date(y_data.get('hk_ar_fee_date'))
                ar_dt_val = to_date(y_data.get('ar_date'))
                es_fee_dt_val = to_date(y_data.get('es_fee_date'))
                es_dt_val = to_date(y_data.get('es_date'))
                
                if is_branch and cess_date and y >= cess_date.year: br_dt_val = None
                    
                row[f'{y}_br_date'] = br_dt_val
                row[f'{y}_afr_fee_date'] = afr_fee_dt_val if is_bvi else hk_ar_fee_dt_val
                row[f'{y}_ar_date'] = ar_dt_val
                row[f'{y}_es_fee_date'] = es_fee_dt_val
                row[f'{y}_es_date'] = es_dt_val
                
                if incorp_year and y < incorp_year:
                    cr_stat, es_stat = 'N/A', 'N/A'
                elif incorp_year and y == incorp_year:
                    cr_stat, es_stat = 'Exempt', 'Exempt'
                else:
                    cr_stat = str(y_data.get('ar_cr_status', '')).strip()
                    if ar_dt_val: cr_stat = 'Completed'
                    elif not cr_stat: cr_stat = 'Pending'
                    
                    es_stat = str(y_data.get('es_status', '')).strip()
                    if es_dt_val: es_stat = 'Completed'
                    elif not es_stat: es_stat = 'Pending'
                    
                row[f'{y}_ar_cr_status'] = cr_stat
                row[f'{y}_es_status'] = es_stat

            name = str(row.get('name_en', 'Unknown')).strip()
            name_ch = str(row.get('name_ch', ''))
            group = row.get('client_group', '')
            remark_val = str(row.get('remark', ''))
            if remark_val == 'None': remark_val = ""
            
            biz_name = str(row.get('biz_name', '')).strip()
            ar_ref_raw = to_date(row.get('ar_ref_date'))
            br_ref_raw = to_date(row.get('br_ref_date'))
            
            br_no_raw = str(row.get('br_no', '')).strip()
            ci_no_raw = str(row.get('ci_no', '')).strip()
            if has_branch and br_no_raw: disp_br = f"{br_no_raw}-{branch_code}"
            else: disp_br = br_no_raw
            row['disp_br_no'] = disp_br
            
            updated_records.append(row)
            
            if not base_date: continue
            
            for y in report_years:
                y_str = str(y)
                if y < incorp_year: continue 
                y_data = comp_rec.get(y_str, {})
                
                clones_to_process = []
                if is_hybrid:
                    clones_to_process.append({"type": "OS", "reg": ci_no_raw})
                    clones_to_process.append({"type": "HK", "reg": disp_br})
                else:
                    reg_no = disp_br if place == 'HK' else ci_no_raw
                    clones_to_process.append({"type": "NORM", "reg": reg_no})

                for clone in clones_to_process:
                    ctype = clone["type"]
                    c_name = name
                    if has_branch and is_branch: c_name = f"{name} (-{branch_code})"
                    
                    if ctype == 'HK':
                        br_by = str(y_data.get('hk_br_by', '')).strip() or 'Firm'
                    elif ctype == 'NORM' and place == 'HK':
                        br_by = str(y_data.get('br_paid_by', '')).strip() or str(row.get(f'{y}_br_paid_by', 'Firm')).strip()
                    else:
                        br_by = str(y_data.get('fee_by', '')).strip() or str(y_data.get('br_paid_by', '')).strip() or str(row.get(f'{y}_br_paid_by', 'Firm')).strip()
                    if is_branch and cess_date and y >= cess_date.year: br_by = 'N/A'
                    
                    last_br = to_date(y_data.get('hk_br_date' if ctype == 'HK' else 'fee_date', y_data.get('br_date')))
                    
                    if ctype == 'HK':
                        afr_fee_by = str(y_data.get('hk_ar_fee_by', 'Firm'))
                        afr_fee_dt = to_date(y_data.get('hk_ar_fee_date'))
                        es_fee_by, es_fee_dt, last_es, es_status_val = 'N/A', None, None, 'N/A'
                        last_ar = to_date(y_data.get('hk_ar_date', y_data.get('ar_date')))
                        ar_cr_status = str(y_data.get('hk_ar_status', y_data.get('ar_cr_status', 'Pending')))
                        calc_place = 'HK'
                        b_dt = to_date(row.get('hk_incorp_date'))
                    elif ctype == 'OS':
                        afr_fee_by = str(y_data.get('afr_fee_by', 'N/A'))
                        afr_fee_dt = to_date(y_data.get('afr_fee_date'))
                        es_fee_by = str(y_data.get('es_fee_by', 'N/A'))
                        es_fee_dt = to_date(y_data.get('es_fee_date'))
                        last_es = to_date(y_data.get('es_date'))
                        es_status_val = str(y_data.get('es_status', 'Pending'))
                        last_ar = to_date(y_data.get('ar_date'))
                        ar_cr_status = str(y_data.get('ar_cr_status', 'Pending'))
                        calc_place = 'BVI'
                        b_dt = to_date(row.get('incorp_date'))
                    else:
                        afr_fee_by = str(y_data.get('afr_fee_by', 'N/A')) if place != 'HK' else str(y_data.get('hk_ar_fee_by', 'Firm'))
                        afr_fee_dt = to_date(y_data.get('afr_fee_date')) if place != 'HK' else to_date(y_data.get('hk_ar_fee_date'))
                        es_fee_by = str(y_data.get('es_fee_by', 'N/A'))
                        es_fee_dt = to_date(y_data.get('es_fee_date'))
                        last_es = to_date(y_data.get('es_date'))
                        es_status_val = str(y_data.get('es_status', 'Pending'))
                        last_ar = to_date(y_data.get('ar_date'))
                        ar_cr_status = str(y_data.get('ar_cr_status', 'Pending'))
                        calc_place = place
                        b_dt = base_date

                    if calc_place not in ['HK', '']:
                        br_dl = calc_bvi_fee_deadline(b_dt, y)
                        ar_dl = calc_afr_deadline(row.get('year_end'), y)
                        es_dl = calc_es_deadline(b_dt, y)
                    else:
                        if br_ref_raw: br_dl = get_anniv(y, br_ref_raw.month, br_ref_raw.day)
                        else: br_dl = get_anniv(y, b_dt.month, b_dt.day) if b_dt else None
                        ar_dl = calc_ar_deadline(b_dt, ar_ref_raw, y)
                        es_dl = None
                    
                    br_dl_str = "N/A"
                    if is_branch and cess_date and y >= cess_date.year:
                        br_status, br_dl_str = "✅ N/A (Cessed)", "N/A"
                    elif y == incorp_year and calc_place not in ['HK', '']:
                        br_status, br_dl_str = "✅ Exempt (1st Year)", "N/A"
                    elif br_by == 'Client':
                        br_status = "✅ Client (Recorded)" if last_br else "✅ Client (Pending)"
                    elif br_by == 'N/A':
                        br_status, br_dl_str = "✅ N/A", "N/A"
                    else:
                        if last_br: br_status = "✅ Completed"
                        elif br_dl:
                            days_diff = (br_dl - today).days
                            if days_diff < 0: br_status = "🔴 Overdue"
                            elif days_diff <= (30 if calc_place in ['HK',''] else 90): br_status = "🟡 Due Soon"
                            else: br_status = "⏳ Pending"
                        else:
                            br_status, br_dl_str = "⏳ Pending", "Pending"
                    
                    if br_dl and br_status not in ["✅ N/A (Cessed)", "✅ Exempt (1st Year)", "✅ N/A"]:
                        br_dl_str = br_dl.strftime('%Y/%m/%d')
                    
                    ar_dl_str = "N/A"
                    if y == incorp_year:
                        ar_status, ar_dl_str = "✅ Exempt (1st Year)", "N/A"
                    elif ar_cr_status == 'Exempt (Dormant)':
                        ar_status, ar_dl_str = "✅ Exempt (Dormant)", "N/A"
                    elif ar_cr_status == 'Included in Agent Fee':
                        ar_status, ar_dl_str = "✅ Included", "N/A"
                    elif is_branch:
                        ar_status = "✅ N/A (Cessed)" if (cess_date and y >= cess_date.year) else "✅ N/A (Branch)"
                        ar_dl_str = "N/A"
                    else:
                        if last_ar or ar_cr_status == 'Completed': ar_status = "✅ Completed"
                        elif ar_cr_status == 'Processing': ar_status = "⏳ Processing (CR)"
                        elif ar_cr_status == 'Returned': ar_status = "⚠️ Returned (CR)"
                        elif ar_dl:
                            ar_days_diff = (ar_dl - today).days
                            if ar_days_diff < 0: ar_status = "🔴 Overdue"
                            elif ar_days_diff <= (30 if calc_place in ['HK',''] else 90): ar_status = "🟡 Due Soon"
                            else: ar_status = "⏳ Pending"
                        else:
                            ar_status = "⏳ Pending"
                        if ar_dl: ar_dl_str = ar_dl.strftime('%Y/%m/%d')
                    
                    es_dl_str = "N/A"
                    if calc_place not in ['HK', '']:
                        if y == incorp_year:
                            es_status_disp, es_dl_str = "✅ Exempt (1st Year)", "N/A"
                        elif es_status_val == 'Exempt': 
                            es_status_disp, es_dl_str = "✅ Exempt", "N/A"
                        elif last_es or es_status_val == 'Completed': 
                            es_status_disp = "✅ Completed"
                        elif es_dl:
                            es_days_diff = (es_dl - today).days
                            if es_days_diff < 0: es_status_disp = "🔴 Overdue"
                            elif es_days_diff <= 90: es_status_disp = "🟡 Due Soon"
                            else: es_status_disp = "⏳ Pending"
                        else:
                            es_status_disp = "⏳ Pending"
                        if es_dl and es_status_disp not in ["✅ Exempt (1st Year)", "✅ Exempt"]:
                            es_dl_str = es_dl.strftime('%Y/%m/%d')
                    else:
                        es_status_disp, es_dl_str = "N/A", "N/A"
                    
                    if br_ref_raw and ar_ref_raw and (br_ref_raw.month != ar_ref_raw.month or br_ref_raw.day != ar_ref_raw.day):
                        anniv_disp = f"BR: {br_ref_raw.strftime('%m/%d')} | AR: {ar_ref_raw.strftime('%m/%d')}"
                    elif br_ref_raw and not ar_ref_raw and (b_dt and (br_ref_raw.month != b_dt.month or br_ref_raw.day != b_dt.day)):
                        anniv_disp = f"BR: {br_ref_raw.strftime('%m/%d')} | AR: {b_dt.strftime('%m/%d')}"
                    elif not br_ref_raw and ar_ref_raw and (b_dt and (b_dt.month != ar_ref_raw.month or b_dt.day != ar_ref_raw.day)):
                        anniv_disp = f"BR: {b_dt.strftime('%m/%d')} | AR: {ar_ref_raw.strftime('%m/%d')}"
                    else:
                        anniv_disp = b_dt.strftime('%m/%d') if b_dt else "N/A"
                            
                    is_alert = False
                    alert_triggers = ["Overdue", "Due Soon", "Processing", "Returned"]
                    if any(t in br_status for t in alert_triggers): is_alert = True
                    if any(t in ar_status for t in alert_triggers): is_alert = True
                    if any(t in es_status_disp for t in alert_triggers): is_alert = True
                    
                    if int(y) == current_system_year:
                        if "Pending" in br_status or "Pending" in ar_status or "Pending" in es_status_disp:
                            is_alert = True
                            
                    if is_alert:
                        br_dt_str = last_br.strftime('%Y/%m/%d') if last_br else "Pending"
                        afr_fee_dt_str = afr_fee_dt.strftime('%Y/%m/%d') if afr_fee_dt else "Pending"
                        ar_dt_str = last_ar.strftime('%Y/%m/%d') if last_ar else "Pending"
                        es_fee_dt_str = es_fee_dt.strftime('%Y/%m/%d') if es_fee_dt else "Pending"
                        es_dt_str = last_es.strftime('%Y/%m/%d') if last_es else "Pending"
                        
                        outstanding_records.append({
                            "Company Name EN": c_name,
                            "Company Name CH": name_ch,
                            "Business Name": biz_name,
                            "Client Group": group,
                            "Incorp Place": calc_place,
                            "clone_type": ctype, 
                            "Year": y_str,
                            "Anniversary (MM/DD)": anniv_disp,
                            "Reg No. (BR/CI)": clone['reg'],
                            
                            "Fee Paid By": br_by,
                            "Fee Paid Date": br_dt_str,
                            "Fee Deadline": br_dl_str,
                            "Fee Status": br_status,
                            
                            "AR/AFR Fee By": afr_fee_by,
                            "AR/AFR Fee Date": afr_fee_dt_str,
                            "AR/AFR Filed Date": ar_dt_str,
                            "AR/AFR Deadline": ar_dl_str,
                            "AR/AFR Status": ar_status,
                            
                            "AR Fee By": afr_fee_by,
                            "AR Fee Date": afr_fee_dt_str,
                            "AR Filed Date": ar_dt_str,
                            "AR Deadline": ar_dl_str,
                            "AR Status": ar_status,
                            
                            "AFR Fee By": afr_fee_by,
                            "AFR Fee Date": afr_fee_dt_str,
                            "AFR Filed Date": ar_dt_str,
                            "AFR Deadline": ar_dl_str,
                            "AFR Status": ar_status,
                            
                            "ES Fee By": es_fee_by,
                            "ES Fee Date": es_fee_dt_str,
                            "ES Filed Date": es_dt_str,
                            "ES Deadline": es_dl_str,
                            "ES Status": es_status_disp,
                            
                            "Remark": remark_val,
                            "branch_code_raw": branch_code,
                            "real_name": name
                        })

        df_raw = pd.DataFrame(updated_records)

        tab1, tab2, tab3 = st.tabs(["📊 All Companies", "🚨 Outstanding List", "🧾 Invoicing Schedule"])
        
        with tab1:
            sort_cols = [c for c in ['client_group', 'name_en', 'branch_code', 'incorp_place'] if c in df_raw.columns]
            df_raw = df_raw.sort_values(by=sort_cols, na_position='last')
            
            t1, t2, t3, t4, t5 = st.columns([2, 2, 2, 2, 4])
            filter_g = t1.selectbox("🔍 Filter Group", ["All Groups"] + sorted_groups, key="t1_g_v240")
            target_year_disp = t2.selectbox("📅 Display Target Year", active_years, index=active_years.index(current_system_year), key="t1_y_v240")
            
            if t3.button("🔄 Refresh", key="t1_r_v240"): st.rerun()
            if 'sel_v240' not in st.session_state: st.session_state.sel_v240 = False
            if t4.button("✅ Select All", key="t1_sa_v240"): st.session_state.sel_v240 = True; st.rerun()
            if t5.button("🧹 Clear All", key="t1_ca_v240"): st.session_state.sel_v240 = False; st.rerun()
            
            disp_years = [target_year_disp - 1, target_year_disp, target_year_disp + 1]
            
            df_filtered = df_raw if filter_g == "All Groups" else df_raw[df_raw['client_group'] == filter_g]
            
            display_cols_ordered = [
                "name_ch", "biz_name", "client_group", "incorp_place", "incorp_place_others", 
                "incorp_date", "ci_no", "is_hk_registered", "hk_incorp_date", "hk_ci_no", 
                "disp_br_no", "co_type", "agent", "year_end", "billing_mode", "reg_addr", "corres_addr", "round_loc", "sign_loc", "seal_loc"
            ]
            
            base_cols = [c for c in TEMPLATE_COLS if c in df_filtered.columns]
            for c in base_cols:
                if c not in display_cols_ordered and c not in ["remark", "name_en", "branch_code", "ar_ref_date", "br_ref_date", "cessation_date", "br_no"]: 
                    display_cols_ordered.append(c)
            
            dyn_cols = []
            for y in disp_years:
                dyn_cols.extend([f"{y}_br_paid_by", f"{y}_br_date", f"{y}_afr_fee_by", f"{y}_afr_fee_date", f"{y}_ar_date", f"{y}_ar_cr_status", f"{y}_es_fee_by", f"{y}_es_fee_date", f"{y}_es_date", f"{y}_es_status"])
            
            display_cols_ordered.extend(dyn_cols)
            display_cols_ordered.append("remark")
            display_cols_ordered.append("branch_code")
            
            df_display = df_filtered[["name_en"] + [c for c in display_cols_ordered if c in df_filtered.columns]].copy()
            
            if not df_display.empty:
                df_display['remark'] = df_display['remark'].fillna('')
                
                def format_name(r):
                    if str(r['branch_code']).strip() != '000' and r['name_en'] in companies_with_branches:
                        return f"{r['name_en']} (-{str(r['branch_code']).strip()})"
                    return r['name_en']
                
                df_display['name_en'] = df_display.apply(format_name, axis=1)
                
                df_display.rename(columns=EXCHANGE_COL_MAPPING, inplace=True, errors='ignore')
                df_display.rename(columns={'disp_br_no': 'BR No.'}, inplace=True, errors='ignore')
                
                dyn_rename_dict = {}
                for y in disp_years:
                    dyn_rename_dict[f"{y}_br_paid_by"] = f"{y} Fee Paid By"
                    dyn_rename_dict[f"{y}_br_date"] = f"{y} Fee Paid Date"
                    dyn_rename_dict[f"{y}_afr_fee_by"] = f"{y} AR/AFR Fee Paid By"
                    dyn_rename_dict[f"{y}_afr_fee_date"] = f"{y} AR/AFR Fee Paid Date"
                    dyn_rename_dict[f"{y}_ar_date"] = f"{y} AR/AFR Filed Date"
                    dyn_rename_dict[f"{y}_ar_cr_status"] = f"{y} AR/AFR Status"
                    dyn_rename_dict[f"{y}_es_fee_by"] = f"{y} ES Fee Paid By"
                    dyn_rename_dict[f"{y}_es_fee_date"] = f"{y} ES Fee Paid Date"
                    dyn_rename_dict[f"{y}_es_date"] = f"{y} ES Filed Date"
                    dyn_rename_dict[f"{y}_es_status"] = f"{y} ES Status"
                df_display.rename(columns=dyn_rename_dict, inplace=True)
                
                df_display.insert(0, "Select", st.session_state.sel_v240)
                
                s = df_display["Company Name EN"].astype(str)
                df_display.index = s + s.groupby(s).cumcount().map(lambda x: '\u200B' * x)
                df_display.index.name = "Company Name EN"
                df_display.drop(columns=["Company Name EN"], inplace=True)
                
                st.markdown(f"📈 Total: **{len(df_filtered)}** records. Only showing columns for years: **{', '.join(map(str, disp_years))}**.")
                
                col_cfg = {
                    "Select": st.column_config.CheckboxColumn("Select", default=False),
                    "Branch Code": None, 
                    "Remark": st.column_config.TextColumn("Remark")
                }
                cr_opts = ["Pending", "Processing", "Returned", "Completed", "Exempt", "Exempt (Dormant)", "Included in Agent Fee"]
                pay_opts = ["Firm", "Client", "N/A"]
                es_opts = ["Pending", "Completed", "Exempt"]
                for y in disp_years:
                    col_cfg[f"{y} Fee Paid By"] = st.column_config.SelectboxColumn(f"✏️ {y} Fee Paid By", options=pay_opts, required=True)
                    col_cfg[f"{y} Fee Paid Date"] = st.column_config.DateColumn(f"✏️ {y} Fee Paid Date", format="YYYY/MM/DD")
                    col_cfg[f"{y} AR/AFR Fee Paid By"] = st.column_config.SelectboxColumn(f"✏️ {y} AR/AFR Fee Paid By", options=pay_opts, required=True)
                    col_cfg[f"{y} AR/AFR Fee Paid Date"] = st.column_config.DateColumn(f"✏️ {y} AR/AFR Fee Paid Date", format="YYYY/MM/DD")
                    col_cfg[f"{y} AR/AFR Filed Date"] = st.column_config.DateColumn(f"✏️ {y} AR/AFR Filed Date", format="YYYY/MM/DD")
                    col_cfg[f"{y} AR/AFR Status"] = st.column_config.SelectboxColumn(f"✏️ {y} AR/AFR Status", options=cr_opts, required=True)
                    col_cfg[f"{y} ES Fee Paid By"] = st.column_config.SelectboxColumn(f"✏️ {y} ES Fee Paid By", options=pay_opts, required=True)
                    col_cfg[f"{y} ES Fee Paid Date"] = st.column_config.DateColumn(f"✏️ {y} ES Fee Paid Date", format="YYYY/MM/DD")
                    col_cfg[f"{y} ES Filed Date"] = st.column_config.DateColumn(f"✏️ {y} ES Filed Date", format="YYYY/MM/DD")
                    col_cfg[f"{y} ES Status"] = st.column_config.SelectboxColumn(f"✏️ {y} ES Status", options=es_opts, required=True)
                
                disabled_cols = [c for c in df_display.columns if c not in ["Select", "Remark"] and not any(c.endswith(suffix) for suffix in ["Fee Paid By", "Fee Paid Date", "AR/AFR Fee Paid By", "AR/AFR Fee Paid Date", "AR/AFR Filed Date", "AR/AFR Status", "ES Fee Paid By", "ES Fee Paid Date", "ES Filed Date", "ES Status"])]
                
                edit_df = st.data_editor(
                    df_display, 
                    column_config=col_cfg,
                    disabled=disabled_cols,
                    use_container_width=True,
                    key="dash_v240"
                )
                
                if st.button("💾 Save Batch Edits", key="btn_save_grid_v240"):
                    try:
                        with engine.begin() as conn:
                            for c_name_idx, r in edit_df.iterrows():
                                c_n = str(c_name_idx).replace('\u200B', '')
                                b_code = str(r['Branch Code'])
                                suffix = f" (-{b_code})"
                                if c_n.endswith(suffix):
                                    c_n = c_n[:-len(suffix)]
                                
                                row_info = df_raw[(df_raw['name_en'] == c_n) & (df_raw['branch_code'] == b_code)].iloc[0]
                                
                                base_dt = get_base_date(row_info)
                                inc_yr = base_dt.year if base_dt else None
                                is_bvi = str(row_info['incorp_place']) not in ['HK', ''] and str(row_info['is_hk_registered']).lower() not in ['true', 'yes', '1']
                                b_mode = str(row_info.get('billing_mode', 'Itemized'))
                                
                                try: comp_dict_existing = json.loads(row_info.get('compliance_records', '{}'))
                                except: comp_dict_existing = {}
                                if not isinstance(comp_dict_existing, dict): comp_dict_existing = {}
                                
                                comp_dict = {}
                                prev_br_by = 'Firm'; prev_afr_fee_by = 'Firm'; prev_es_fee_by = 'Firm'; prev_hk_ar_fee_by = 'Firm'
                                
                                for y in active_years:
                                    y_str = str(y)
                                    db_y_data = comp_dict_existing.get(y_str, {})
                                    
                                    inv_st_pres = str(db_y_data.get('inv_status', '⏳ Pending'))
                                    inv_no_pres = str(db_y_data.get('inv_no', ''))
                                    hk_inv_st_pres = str(db_y_data.get('hk_inv_status', '⏳ Pending'))
                                    hk_inv_no_pres = str(db_y_data.get('hk_inv_no', ''))
                                    es_inv_st_pres = str(db_y_data.get('es_inv_status', '⏳ Pending'))
                                    es_inv_no_pres = str(db_y_data.get('es_inv_no', ''))
                                    
                                    if y in disp_years:
                                        raw_br_by = str(r.get(f'{y} Fee Paid By', '')).strip()
                                        raw_afr = str(r.get(f'{y} AR/AFR Fee Paid By', '')).strip()
                                        raw_es = str(r.get(f'{y} ES Fee Paid By', '')).strip()
                                        
                                        in_ar_cr = str(r.get(f'{y} AR/AFR Status', '')).strip()
                                        in_es_st = str(r.get(f'{y} ES Status', '')).strip()
                                        
                                        br_date_val = r.get(f'{y} Fee Paid Date')
                                        afr_fee_date_val = r.get(f'{y} AR/AFR Fee Paid Date')
                                        ar_date_val = r.get(f'{y} AR/AFR Filed Date')
                                        es_fee_date_val = r.get(f'{y} ES Fee Paid Date')
                                        es_date_val = r.get(f'{y} ES Filed Date')
                                    else:
                                        raw_br_by = str(db_y_data.get('fee_by', db_y_data.get('br_paid_by', ''))).strip()
                                        raw_afr = str(db_y_data.get('afr_fee_by', '')).strip() if is_bvi else str(db_y_data.get('hk_ar_fee_by', '')).strip()
                                        raw_es = str(db_y_data.get('es_fee_by', '')).strip()
                                        
                                        in_ar_cr = str(db_y_data.get('ar_cr_status', 'Pending')).strip()
                                        in_es_st = str(db_y_data.get('es_status', 'Pending')).strip()
                                        
                                        br_date_val = db_y_data.get('fee_date', db_y_data.get('br_date'))
                                        afr_fee_date_val = db_y_data.get('afr_fee_date') if is_bvi else db_y_data.get('hk_ar_fee_date')
                                        ar_date_val = db_y_data.get('ar_date')
                                        es_fee_date_val = db_y_data.get('es_fee_date')
                                        es_date_val = db_y_data.get('es_date')
                                    
                                    br_by = raw_br_by if raw_br_by else (prev_br_by if prev_br_by != 'N/A' else 'Firm')
                                    
                                    new_ar_cr = in_ar_cr if in_ar_cr in ["Pending", "Processing", "Returned", "Completed", "Exempt", "Exempt (Dormant)", "Included in Agent Fee"] else "Pending"
                                    new_es_st = in_es_st if in_es_st in ["Pending", "Completed", "Exempt"] else "Pending"
                                    
                                    if is_bvi and 'All-in' in b_mode:
                                        afr_fee_by = br_by
                                        raw_afr_fee = to_date(br_date_val)
                                        hk_ar_fee_by, raw_hk_ar_fee = 'N/A', None
                                    elif is_bvi:
                                        afr_fee_by = raw_afr if raw_afr else (prev_afr_fee_by if prev_afr_fee_by != 'N/A' else 'Firm')
                                        raw_afr_fee = to_date(afr_fee_date_val)
                                        hk_ar_fee_by, raw_hk_ar_fee = 'N/A', None
                                    else:
                                        afr_fee_by, raw_afr_fee = 'N/A', None
                                        hk_ar_fee_by = raw_afr if raw_afr else (prev_hk_ar_fee_by if prev_hk_ar_fee_by != 'N/A' else 'Firm')
                                        raw_hk_ar_fee = to_date(afr_fee_date_val)
                                        
                                    es_fee_by = raw_es if raw_es else (prev_es_fee_by if prev_es_fee_by != 'N/A' else 'Firm')
                                    
                                    prev_br_by = br_by
                                    prev_afr_fee_by = afr_fee_by
                                    prev_es_fee_by = es_fee_by
                                    prev_hk_ar_fee_by = hk_ar_fee_by
                                    
                                    raw_br = to_date(br_date_val)
                                    raw_ar = to_date(ar_date_val)
                                    raw_es_fee = to_date(es_fee_date_val)
                                    raw_es = to_date(es_date_val)
                                    
                                    if inc_yr and y < inc_yr:
                                        br_by, afr_fee_by, es_fee_by, hk_ar_fee_by = 'N/A', 'N/A', 'N/A', 'N/A'
                                        raw_br, raw_afr_fee, raw_ar, raw_es_fee, raw_es, raw_hk_ar_fee = None, None, None, None, None, None
                                        new_ar_cr, new_es_st = 'N/A', 'N/A'
                                    elif inc_yr and y == inc_yr:
                                        raw_ar, raw_es = None, None
                                        new_ar_cr, new_es_st = 'Exempt', 'Exempt'
                                        
                                    if br_by == 'N/A': raw_br = None
                                    if afr_fee_by == 'N/A': raw_afr_fee = None
                                    if hk_ar_fee_by == 'N/A': raw_hk_ar_fee = None
                                    if es_fee_by == 'N/A': raw_es_fee = None
                                    if new_ar_cr in ['Exempt (Dormant)', 'Included in Agent Fee']: raw_ar = None
                                    
                                    if raw_ar: new_ar_cr = 'Completed'
                                    elif new_ar_cr not in ['Exempt', 'Exempt (Dormant)', 'Included in Agent Fee', 'Processing', 'Returned']: new_ar_cr = 'Pending'
                                    
                                    if raw_es: new_es_st = 'Completed'
                                    elif new_es_st != 'Exempt': new_es_st = 'Pending'
                                        
                                    comp_dict[y_str] = {
                                        "br_paid_by": br_by,
                                        "br_date": raw_br.strftime('%Y-%m-%d') if raw_br else None,
                                        "afr_fee_by": afr_fee_by,
                                        "afr_fee_date": raw_afr_fee.strftime('%Y-%m-%d') if raw_afr_fee else None,
                                        "hk_ar_fee_by": hk_ar_fee_by,
                                        "hk_ar_fee_date": raw_hk_ar_fee.strftime('%Y-%m-%d') if raw_hk_ar_fee else None,
                                        "ar_date": raw_ar.strftime('%Y-%m-%d') if raw_ar else None,
                                        "ar_cr_status": new_ar_cr,
                                        "es_fee_by": es_fee_by,
                                        "es_fee_date": raw_es_fee.strftime('%Y-%m-%d') if raw_es_fee else None,
                                        "es_date": raw_es.strftime('%Y-%m-%d') if raw_es else None,
                                        "es_status": new_es_st,
                                        "inv_status": inv_st_pres,
                                        "inv_no": inv_no_pres,
                                        "hk_inv_status": hk_inv_st_pres,
                                        "hk_inv_no": hk_inv_no_pres,
                                        "es_inv_status": es_inv_st_pres,
                                        "es_inv_no": es_inv_no_pres,
                                        "hk_agent_dl": db_y_data.get('hk_agent_dl', ''),
                                        "agent_dl": db_y_data.get('agent_dl', ''),
                                        "es_agent_dl": db_y_data.get('es_agent_dl', '')
                                    }
                                rem_str = str(r.get('Remark', ''))
                                if rem_str in ['None', 'nan', '<NA>']: rem_str = ""
                                
                                conn.execute(
                                    text("UPDATE companies SET compliance_records = :cr, remark = :rem WHERE name_en = :n AND COALESCE(NULLIF(branch_code, ''), '000') = :b"),
                                    {"cr": json.dumps(comp_dict), "rem": rem_str, "n": str(row_info['name_en']), "b": str(row_info['branch_code'])}
                                )
                        st.success("✅ Changes saved successfully!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"❌ Batch save failed: {e}")
                
                selected = edit_df[edit_df["Select"] == True]
                if len(selected) > 0:
                    st.info(f"✅ **{len(selected)}** records selected for action.")
                    
                    selected_tuples = []
                    for c_n_idx, r in selected.iterrows():
                        c_n = str(c_n_idx).replace('\u200B', '')
                        b_code = str(r['Branch Code'])
                        suffix = f" (-{b_code})"
                        if c_n.endswith(suffix):
                            c_n = c_n[:-len(suffix)]
                        selected_tuples.append((c_n, b_code))
                    
                    def match_selected(r):
                        name = str(r['name_en']).strip()
                        bcode = str(r['branch_code']).strip()
                        return (name, bcode) in selected_tuples
                        
                    mask = df_raw.apply(match_selected, axis=1)
                    final_data = df_raw[mask]
                    
                    c_act1, c_act2, c_act3 = st.columns([4, 2, 2])
                    
                    exp_opt1 = c_act1.selectbox(
                        "📤 Select Export Format",
                        [
                            "🏢 Internal Export - PDF (Combined)",
                            "🏢 Internal Export - Excel (Combined)",
                            "🤝 Client Export - ZIP (PDFs by Group)",
                            "🤝 Client Export - ZIP (Excels by Group)",
                            "📄 External Export - PDF (No Group)",
                            "📄 External Export - Excel (No Group)"
                        ],
                        label_visibility="collapsed",
                        key="sel_exp1_v240"
                    )
                    
                    if c_act2.button("🚀 Generate Report", use_container_width=True, key="btn_gen1_v240"):
                        with st.spinner("Generating... Please wait..."):
                            now_d = datetime.now(HKT).strftime('%Y%m%d')
                            if "Internal Export - PDF" in exp_opt1:
                                st.session_state.ex_data1 = generate_custom_pdf(final_data)
                                st.session_state.ex_name1 = f"Company_Report_Internal_{now_d}.pdf"
                                st.session_state.ex_mime1 = "application/pdf"
                            elif "Internal Export - Excel" in exp_opt1:
                                st.session_state.ex_data1 = generate_general_excel(final_data)
                                st.session_state.ex_name1 = f"Company_Report_Internal_{now_d}.xlsx"
                                st.session_state.ex_mime1 = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                            elif "Client Export - ZIP (PDFs" in exp_opt1:
                                st.session_state.ex_data1 = create_zip_pdfs(final_data, "All")
                                st.session_state.ex_name1 = f"Company_Reports_PDF_{now_d}.zip"
                                st.session_state.ex_mime1 = "application/zip"
                            elif "Client Export - ZIP (Excels" in exp_opt1:
                                st.session_state.ex_data1 = create_zip_excels(final_data, "All")
                                st.session_state.ex_name1 = f"Company_Reports_Excel_{now_d}.zip"
                                st.session_state.ex_mime1 = "application/zip"
                            elif "External Export - PDF" in exp_opt1:
                                st.session_state.ex_data1 = generate_custom_pdf(final_data, hide_client_group=True)
                                st.session_state.ex_name1 = f"Company_Report_External_{now_d}.pdf"
                                st.session_state.ex_mime1 = "application/pdf"
                            elif "External Export - Excel" in exp_opt1:
                                st.session_state.ex_data1 = generate_general_excel(final_data, hide_client_group=True)
                                st.session_state.ex_name1 = f"Company_Report_External_{now_d}.xlsx"
                                st.session_state.ex_mime1 = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

                    if 'ex_data1' in st.session_state:
                        c_act3.download_button(
                            "📥 Click to Download", 
                            data=st.session_state.ex_data1, 
                            file_name=st.session_state.ex_name1, 
                            mime=st.session_state.ex_mime1,
                            type="primary", 
                            use_container_width=True, 
                            key="btn_dl1_v240"
                        )
                        
                    st.write("---")
                    with st.popover("🧨 BATCH DELETE"):
                        st.error("🛑 DANGER ZONE")
                        conf_b = st.text_input("Type DELETE", key="batch_del_v240")
                        if st.button("Confirm Batch Delete", disabled=(conf_b != "DELETE"), key="btn_batch_del_v240"):
                            try:
                                with engine.begin() as conn:
                                    for c_n, b_code in selected_tuples:
                                        conn.execute(
                                            text("DELETE FROM companies WHERE name_en = :n AND COALESCE(NULLIF(branch_code, ''), '000') = :b"),
                                            {"n": c_n, "b": b_code}
                                        )
                                st.success("✅ Batch delete completed!")
                                st.rerun()
                            except Exception as del_err:
                                st.error(f"❌ Batch delete failed: {del_err}")
            else:
                st.info("No records match the current filter.")

        with tab2:
            df_alerts = pd.DataFrame(outstanding_records)
            if not df_alerts.empty:
                df_alerts = df_alerts.sort_values(by=['Client Group', 'real_name', 'branch_code_raw', 'clone_type', 'Year'], na_position='last')
                
                ta1, ta1_2, ta2, ta3, ta4 = st.columns([2, 2, 2, 2, 4])
                filter_alert_g = ta1.selectbox("🔍 Filter Group", ["All Groups"] + sorted_groups, key="filter_alert_g_v240")
                filter_place = ta1_2.selectbox("🌍 Filter Place", ["All Places", "HK", "BVI", "Cayman Island", "Others"], key="filter_place_v240")
                
                if ta2.button("🔄 Refresh", key="ref_alert_v240"): st.rerun()
                
                df_alerts_filtered = df_alerts
                if filter_alert_g != "All Groups":
                    df_alerts_filtered = df_alerts_filtered[df_alerts_filtered['Client Group'] == filter_alert_g]
                    
                if filter_place != "All Places":
                    if filter_place == "HK":
                        df_alerts_filtered = df_alerts_filtered[df_alerts_filtered['Incorp Place'] == 'HK']
                    else:
                        df_alerts_filtered = df_alerts_filtered[df_alerts_filtered['Incorp Place'] == filter_place]
                
                if 'sel_alert_v240' not in st.session_state: st.session_state.sel_alert_v240 = False
                if ta3.button("✅ Select All", key="sel_all_alert_v240"): st.session_state.sel_alert_v240 = True; st.rerun()
                if ta4.button("🧹 Clear All", key="clr_all_alert_v240"): st.session_state.sel_alert_v240 = False; st.rerun()
                
                base_alert_cols = ["Company Name EN", "Company Name CH", "Business Name", "Client Group", "Incorp Place", "Year", "Anniversary (MM/DD)", "Reg No. (BR/CI)", "Fee Paid By", "Fee Paid Date", "Fee Deadline", "Fee Status"]
                
                if filter_place == "HK":
                    alert_cols_order = base_alert_cols + ["AR Fee By", "AR Fee Date", "AR Filed Date", "AR Deadline", "AR Status", "Remark", "branch_code_raw", "real_name", "clone_type"]
                elif filter_place in ["BVI", "Cayman Island", "Others"]:
                    alert_cols_order = base_alert_cols + ["AFR Fee By", "AFR Fee Date", "AFR Filed Date", "AFR Deadline", "AFR Status", "ES Fee By", "ES Fee Date", "ES Filed Date", "ES Deadline", "ES Status", "Remark", "branch_code_raw", "real_name", "clone_type"]
                else:
                    alert_cols_order = base_alert_cols + ["AR/AFR Fee By", "AR/AFR Fee Date", "AR/AFR Filed Date", "AR/AFR Deadline", "AR/AFR Status", "ES Fee By", "ES Fee Date", "ES Filed Date", "ES Deadline", "ES Status", "Remark", "branch_code_raw", "real_name", "clone_type"]
                
                df_alerts_display = df_alerts_filtered[alert_cols_order].copy()
                
                if not df_alerts_display.empty:
                    df_alerts_display.insert(0, "Select", st.session_state.sel_alert_v240)
                    
                    s2 = df_alerts_display["Company Name EN"].astype(str)
                    df_alerts_display.index = s2 + s2.groupby(s2).cumcount().map(lambda x: '\u200B' * x)
                    df_alerts_display.index.name = "Company Name EN"
                    df_alerts_display.drop(columns=["Company Name EN"], inplace=True)
                    
                    st.markdown(f"📈 Total: **{len(df_alerts_display)}** tasks in current view.")
                    
                    alert_edit = st.data_editor(
                        df_alerts_display,
                        column_config={
                            "Select": st.column_config.CheckboxColumn("Select", default=False),
                            "branch_code_raw": None,
                            "real_name": None,
                            "clone_type": None
                        }, 
                        use_container_width=True,
                        disabled=[c for c in df_alerts_display.columns if c != "Select"],
                        key="alert_grid_v240"
                    )
                    
                    selected_alerts = df_alerts_display[alert_edit["Select"] == True]
                    sel_alert_tuples = []
                    for _, r in selected_alerts.iterrows():
                        sel_alert_tuples.append((str(r['real_name']).strip(), str(r['branch_code_raw']).strip(), str(r['clone_type']).strip(), str(r['Year']).strip()))
                        
                    def match_alert_selected(r):
                        return (str(r['real_name']).strip(), str(r['branch_code_raw']).strip(), str(r['clone_type']).strip(), str(r['Year']).strip()) in sel_alert_tuples
                        
                    export_target = df_alerts_filtered[df_alerts_filtered.apply(match_alert_selected, axis=1)]
                    
                    if len(export_target) > 0:
                        export_cols = [c for c in alert_cols_order if c not in ['branch_code_raw', 'real_name', 'clone_type']]
                        export_target = export_target[export_cols]
                    else: export_target = None
                    
                    if export_target is not None:
                        st.info(f"✅ **{len(export_target)}** tasks selected for export.")
                        
                        ca1, ca2, ca3 = st.columns([4, 2, 2])
                        exp_opt2 = ca1.selectbox(
                            "📤 Select Export Format",
                            [
                                "🏢 Internal Export - PDF (Combined)",
                                "🏢 Internal Export - Excel (Combined)",
                                "🤝 Client Export - ZIP (PDFs by Group)",
                                "🤝 Client Export - ZIP (Excels by Group)",
                                "📄 External Export - PDF (No Group)",
                                "📄 External Export - Excel (No Group)"
                            ],
                            label_visibility="collapsed",
                            key="sel_exp2_v240"
                        )
                        
                        if ca2.button("🚀 Generate Report", use_container_width=True, key="btn_gen2_v240"):
                            with st.spinner("Generating... Please wait..."):
                                now_d = datetime.now(HKT).strftime('%Y%m%d')
                                if "Internal Export - PDF" in exp_opt2:
                                    st.session_state.ex_data2 = generate_outstanding_pdf(export_target, filter_place)
                                    st.session_state.ex_name2 = f"Outstanding_{filter_place}_{now_d}.pdf"
                                    st.session_state.ex_mime2 = "application/pdf"
                                elif "Internal Export - Excel" in exp_opt2:
                                    st.session_state.ex_data2 = generate_beautiful_excel(export_target, filter_place)
                                    st.session_state.ex_name2 = f"Outstanding_{filter_place}_{now_d}.xlsx"
                                    st.session_state.ex_mime2 = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                                elif "Client Export - ZIP (PDFs" in exp_opt2:
                                    st.session_state.ex_data2 = create_zip_pdfs(export_target, "Outstanding", None, None, filter_place)
                                    st.session_state.ex_name2 = f"Outstanding_{filter_place}_PDF_{now_d}.zip"
                                    st.session_state.ex_mime2 = "application/zip"
                                elif "Client Export - ZIP (Excels" in exp_opt2:
                                    st.session_state.ex_data2 = create_zip_excels(export_target, "Outstanding", None, None, filter_place)
                                    st.session_state.ex_name2 = f"Outstanding_{filter_place}_Excel_{now_d}.zip"
                                    st.session_state.ex_mime2 = "application/zip"
                                elif "External Export - PDF" in exp_opt2:
                                    st.session_state.ex_data2 = generate_outstanding_pdf(export_target, filter_place, hide_client_group=True)
                                    st.session_state.ex_name2 = f"Outstanding_External_{filter_place}_{now_d}.pdf"
                                    st.session_state.ex_mime2 = "application/pdf"
                                elif "External Export - Excel" in exp_opt2:
                                    st.session_state.ex_data2 = generate_beautiful_excel(export_target, filter_place, hide_client_group=True)
                                    st.session_state.ex_name2 = f"Outstanding_External_{filter_place}_{now_d}.xlsx"
                                    st.session_state.ex_mime2 = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

                        if 'ex_data2' in st.session_state:
                            ca3.download_button(
                                "📥 Click to Download", 
                                data=st.session_state.ex_data2, 
                                file_name=st.session_state.ex_name2, 
                                mime=st.session_state.ex_mime2,
                                type="primary", 
                                use_container_width=True, 
                                key="btn_dl2_v240"
                            )
                    else:
                        st.info("💡 Select checkboxes to export specific companies.")
                else:
                    st.info("No outstanding tasks for this Group / Place filter.")
            else:
                st.success("🎉 No outstanding tasks at the moment!")
                
        with tab3:
            ti_row1 = st.columns([2, 2, 2, 2])
            filter_inv_g = ti_row1[0].selectbox("🔍 Filter Group", ["All Groups"] + sorted_groups, key="filter_inv_g_v240")
            filter_inv_place = ti_row1[1].selectbox("🌍 Filter Place", ["All Places", "HK", "BVI", "Cayman Island", "Others"], key="filter_inv_place_v240")
            target_year = ti_row1[2].selectbox("📅 Target Year", active_years, index=active_years.index(current_system_year), key="inv_year_v240")
            inv_st_filter = ti_row1[3].selectbox("🔍 Status Filter", ["All Status", "Action Required (Pending)", "Accumulate Only", "Completed (Billed / Paid)", "Skipped / Exempt (N/A)"], index=1, key="inv_st_filter_v240")
            
            ti_row2 = st.columns([2.5, 1.5, 1.5, 3])
            inv_item_filter = ti_row2[0].selectbox("🏷️ Billing Item Filter", ["All Items", "1st Year Incorp", "AR & BR", "AR Only", "Gov Fee & AFR", "Gov Fee / Itemized", "ES Filing", "Branch Renewal", "Cessed / N/A"], index=0, key="inv_item_filter_v240")
            start_month = ti_row2[1].selectbox("📆 Target Deadline Month (From)", range(1, 13), index=0, key="inv_start_m_v240")
            end_month = ti_row2[2].selectbox("📆 Target Deadline Month (To)", range(1, 13), index=11, key="inv_end_m_v240")
            show_all_unbilled = ti_row2[3].checkbox("✔️ 顯示該年所有未開單 (Show All Unbilled for the Year)", value=False, key="show_all_unbilled_v240", help="Tick this to ignore the month filter and show all unbilled items for the selected Target Year.")
            month_str = f"{start_month}-{end_month}" if start_month != end_month else str(start_month)
            if show_all_unbilled: month_str = "All Unbilled"
            
            ti_row3 = st.columns([1, 1, 1, 5])
            if ti_row3[0].button("🔄 Refresh", key="ref_inv_v240"): st.rerun()
            if 'sel_inv_v240' not in st.session_state: st.session_state.sel_inv_v240 = False
            if ti_row3[1].button("✅ Select All", key="sel_all_inv_v240"): st.session_state.sel_inv_v240 = True; st.rerun()
            if ti_row3[2].button("🧹 Clear All", key="clr_all_inv_v240"): st.session_state.sel_inv_v240 = False; st.rerun()
            
            st.write("---")
            
            inv_records = []
            for row in raw_dict_list:
                place = str(row.get('incorp_place', ''))
                is_hk_reg = str(row.get('is_hk_registered', 'False')).strip().lower() in ['true', 'yes', 'y', '1']
                is_bvi = place not in ['HK', ''] and not is_hk_reg
                is_hybrid = is_hk_reg and place not in ['HK', '']
                
                base_date = get_base_date(row)
                if not base_date and is_bvi: base_date = to_date(row.get('incorp_date'))
                if not base_date: continue
                incorp_year = base_date.year
                
                if target_year < incorp_year: continue
                
                br_ref_raw = to_date(row.get('br_ref_date'))
                ar_ref_raw = to_date(row.get('ar_ref_date'))
                
                group = row.get('client_group', '')
                if filter_inv_g != "All Groups" and group != filter_inv_g: continue
                
                name = str(row.get('name_en', 'Unknown')).strip()
                name_ch = str(row.get('name_ch', ''))
                remark_val = str(row.get('remark', ''))
                if remark_val == 'None': remark_val = ""
                biz_name = str(row.get('biz_name', '')).strip()
                branch_code = str(row.get('branch_code', '000')).strip()
                is_branch = branch_code != '000'
                has_branch = name in companies_with_branches
                cess_date = to_date(row.get('cessation_date'))
                agent_name = str(row.get('agent', 'Firm'))
                if agent_name in ['None', 'nan', '<NA>']: agent_name = ''
                
                billing_mode = str(row.get('billing_mode', 'Itemized'))
                ci_no_raw = str(row.get('ci_no', '')).strip()
                br_no_raw = str(row.get('disp_br_no', '')).strip()
                
                comp_rec_str = row.get('compliance_records')
                try: comp_rec = json.loads(comp_rec_str) if isinstance(comp_rec_str, str) else {}
                except: comp_rec = {}
                if not isinstance(comp_rec, dict): comp_rec = {}
                yr_data = comp_rec.get(str(target_year), {})
                
                clones_to_process = []
                if is_hybrid:
                    clones_to_process.append({"type": "OS_MAIN", "reg": ci_no_raw, "place": place})
                    clones_to_process.append({"type": "OS_ES", "reg": ci_no_raw, "place": place})
                    clones_to_process.append({"type": "HK", "reg": br_no_raw, "place": "HK"})
                else:
                    reg_no = br_no_raw if place == 'HK' else ci_no_raw
                    if place == 'HK':
                        clones_to_process.append({"type": "HK", "reg": reg_no, "place": place})
                    else:
                        clones_to_process.append({"type": "OS_MAIN", "reg": reg_no, "place": place})
                        clones_to_process.append({"type": "OS_ES", "reg": reg_no, "place": place})
                    
                for clone in clones_to_process:
                    ctype = clone["type"]
                    c_name = name
                    if has_branch and is_branch: c_name = f"{name} (-{branch_code})"
                    
                    if ctype == 'HK':
                        if is_hybrid:
                            br_by = str(yr_data.get('hk_br_by', '')).strip() or 'Firm'
                        else:
                            br_by = str(yr_data.get('br_paid_by', '')).strip() or str(row.get(f'{target_year}_br_paid_by', 'Firm')).strip()
                    elif ctype == 'OS_ES':
                        br_by = str(yr_data.get('es_fee_by', '')).strip() or str(row.get(f'{target_year}_es_fee_by', 'Firm')).strip()
                    else:
                        br_by = str(yr_data.get('fee_by', '')).strip() or str(yr_data.get('br_paid_by', '')).strip() or str(row.get(f'{target_year}_br_paid_by', 'Firm')).strip()
                        
                    if is_branch and cess_date and target_year >= cess_date.year: br_by = 'N/A'
                    
                    br_dl, ar_dl, es_dl, official_dl = None, None, None, None
                    if ctype == 'HK':
                        hk_dt = to_date(row.get('hk_incorp_date')) if is_hybrid else base_date
                        if br_ref_raw: br_dl = get_anniv(target_year, br_ref_raw.month, br_ref_raw.day)
                        else: br_dl = get_anniv(target_year, hk_dt.month, hk_dt.day) if hk_dt else None
                        ar_dl = calc_ar_deadline(hk_dt, ar_ref_raw, target_year)
                        official_dl = br_dl
                        
                        inv_st = yr_data.get('hk_inv_status', '⏳ Pending')
                        inv_no_val = yr_data.get('hk_inv_no', '')
                    elif ctype == 'OS_MAIN' or ctype == 'OS_ES':
                        os_dt = to_date(row.get('incorp_date')) if is_hybrid else base_date
                        br_dl = calc_bvi_fee_deadline(os_dt, target_year)
                        ar_dl = calc_afr_deadline(row.get('year_end'), target_year)
                        es_dl = calc_es_deadline(os_dt, target_year)
                        
                        if ctype == 'OS_MAIN':
                            inv_st = yr_data.get('inv_status', '⏳ Pending')
                            inv_no_val = yr_data.get('inv_no', '')
                            official_dl = br_dl
                        else:
                            inv_st = yr_data.get('es_inv_status', '⏳ Pending')
                            inv_no_val = yr_data.get('es_inv_no', '')
                            official_dl = es_dl
                            
                    saved_agent_dl = yr_data.get('hk_agent_dl' if ctype == 'HK' else ('es_agent_dl' if ctype == 'OS_ES' else 'agent_dl'), '')
                    if saved_agent_dl:
                        agent_dl_val = to_date(saved_agent_dl)
                    else:
                        agent_dl_val = calc_agent_deadline(official_dl)
                        
                    inv_targets = []
                    if ctype == 'HK':
                        if official_dl: inv_targets.append(official_dl.month)
                    elif ctype == 'OS_MAIN' or ctype == 'OS_ES':
                        if agent_dl_val: inv_targets.append(agent_dl_val.month)
                    
                    st_c = clean_status(inv_st)
                    matched = False
                    
                    if show_all_unbilled and st_c in ['Pending', 'Accumulate']:
                        matched = True
                    else:
                        for m in set(inv_targets):
                            if start_month <= end_month:
                                if start_month <= m <= end_month: matched = True
                            else: 
                                if m >= start_month or m <= end_month: matched = True
                            
                    if not matched: continue
                    
                    if inv_st_filter == "Action Required (Pending)":
                        if st_c != 'Pending': continue
                    elif inv_st_filter == "Accumulate Only":
                        if st_c != 'Accumulate': continue
                    elif inv_st_filter == "Completed (Billed / Paid)":
                        if st_c not in ['Billed', 'Paid']: continue
                    elif inv_st_filter == "Skipped / Exempt (N/A)":
                        if st_c not in ['N/A', 'Cessed', 'Exempt']: continue
                    
                    if ctype == 'HK':
                        if is_branch:
                            if target_year == incorp_year: billing_item = "1st Year Incorp"
                            elif cess_date and target_year >= cess_date.year: billing_item = "Cessed / N/A"
                            elif br_by == "Firm": billing_item = "Branch Renewal"
                            else: billing_item = "Cessed / N/A"
                        else:
                            if target_year == incorp_year: billing_item = "1st Year Incorp"
                            elif br_by == "Firm": billing_item = "AR & BR"
                            else: billing_item = "AR Only"
                    elif ctype == 'OS_MAIN':
                        if target_year == incorp_year: billing_item = "1st Year Incorp"
                        else:
                            if 'All-in' in billing_mode: billing_item = "Gov Fee & AFR"
                            else: billing_item = "Gov Fee / Itemized"
                    elif ctype == 'OS_ES':
                        billing_item = "ES Filing"
                        
                    if inv_item_filter != "All Items":
                        if inv_item_filter == "Cessed / N/A":
                            if billing_item not in ["Cessed / N/A", "N/A", "Cessed"]: continue
                        else:
                            if billing_item != inv_item_filter: continue
                            
                    br_dl_str = br_dl.strftime('%Y/%m/%d') if br_dl else "N/A"
                    if is_branch and cess_date and target_year >= cess_date.year: br_dl_str = "N/A"
                    
                    ar_cr_status_val = str(row.get(f'{target_year}_ar_cr_status', 'Pending'))
                    if ar_cr_status_val == 'Exempt (Dormant)': ar_dl_str = "Exempt (Dormant)"
                    elif ar_cr_status_val == 'Included in Agent Fee': ar_dl_str = "Included"
                    elif is_branch: ar_dl_str = "N/A"
                    elif target_year == incorp_year: ar_dl_str = "Exempt (1st Year)"
                    else: ar_dl_str = ar_dl.strftime('%Y/%m/%d') if ar_dl else "N/A"
                        
                    if ctype == 'HK': es_dl_str = "N/A"
                    elif target_year == incorp_year: es_dl_str = "Exempt"
                    else: es_dl_str = es_dl.strftime('%Y/%m/%d') if es_dl else "N/A"
                    
                    if br_ref_raw and ar_ref_raw and (br_ref_raw.month != ar_ref_raw.month or br_ref_raw.day != ar_ref_raw.day):
                        anniv_disp = f"BR: {br_ref_raw.strftime('%m/%d')} | AR: {ar_ref_raw.strftime('%m/%d')}"
                    elif br_ref_raw and not ar_ref_raw and (br_ref_raw.month != base_date.month or br_ref_raw.day != base_date.day):
                        anniv_disp = f"BR: {br_ref_raw.strftime('%m/%d')} | AR: {base_date.strftime('%m/%d')}"
                    elif not br_ref_raw and ar_ref_raw and (base_date.month != ar_ref_raw.month or base_date.day != ar_ref_raw.day):
                        anniv_disp = f"BR: {base_date.strftime('%m/%d')} | AR: {ar_ref_raw.strftime('%m/%d')}"
                    else:
                        anniv_disp = base_date.strftime('%m/%d') if base_date else "N/A"
                        
                    inv_records.append({
                        "Client Group": group,
                        "Company Name EN": c_name,
                        "Company Name CH": name_ch,
                        "Business Name": biz_name,
                        "Incorp Place": clone['place'],
                        "Agent": agent_name,
                        "Year": str(target_year),
                        "Anniversary (MM/DD)": anniv_disp,
                        "Reg No. (BR/CI)": clone['reg'],
                        "Fee Paid By": br_by,
                        "Billing Item": billing_item,
                        "Fee Deadline": br_dl_str,
                        "AR/AFR Deadline": ar_dl_str,
                        "ES Deadline": es_dl_str,
                        "Agent Deadline": agent_dl_val, 
                        "Invoice Status": inv_st,
                        "Invoice No.": inv_no_val,
                        "Remark": remark_val,
                        "branch_code_raw": branch_code,
                        "real_name": name,
                        "clone_type": ctype
                    })
                
            df_inv = pd.DataFrame(inv_records)
            if not df_inv.empty:
                df_inv = df_inv.sort_values(by=['Client Group', 'real_name', 'branch_code_raw', 'clone_type', 'Year', 'Anniversary (MM/DD)'])
                
                if filter_inv_place != "All Places":
                    df_inv = df_inv[df_inv['Incorp Place'] == filter_inv_place]
                    
                base_inv_cols = ["Client Group", "Company Name EN", "Company Name CH", "Business Name", "Incorp Place", "Agent", "Year", "Anniversary (MM/DD)", "Reg No. (BR/CI)", "Fee Paid By", "Billing Item", "Fee Deadline"]
                if filter_inv_place == "HK":
                    inv_cols_order = base_inv_cols + ["AR/AFR Deadline", "Agent Deadline", "Invoice Status", "Invoice No.", "Remark", "branch_code_raw", "real_name", "clone_type"]
                else:
                    inv_cols_order = base_inv_cols + ["AR/AFR Deadline", "ES Deadline", "Agent Deadline", "Invoice Status", "Invoice No.", "Remark", "branch_code_raw", "real_name", "clone_type"]
                
                df_inv_display = df_inv[inv_cols_order].copy()
                
                if not df_inv_display.empty:
                    df_inv_display.insert(0, "Select", st.session_state.sel_inv_v240)
                    
                    s3 = df_inv_display["Company Name EN"].astype(str)
                    df_inv_display.index = s3 + s3.groupby(s3).cumcount().map(lambda x: '\u200B' * x)
                    df_inv_display.index.name = "Company Name EN"
                    df_inv_display.drop(columns=["Company Name EN"], inplace=True)
                    
                    st.markdown(f"📈 Total: **{len(df_inv_display)}** records for Invoicing in current view.")
                    
                    st.markdown("#### 📦 Bulk Update Selected Invoices")
                    b_col1, b_col2, b_col3, b_col4 = st.columns([2, 1, 2, 2])
                    bulk_st = b_col1.selectbox("New Status:", ["(No Change)", "⏳ Pending", "🧾 Billed", "💰 Paid", "📦 Accumulate", "⚪ N/A"], key="bulk_st_v240")
                    upd_no = b_col2.checkbox("Update Inv No.?", value=False, key="upd_no_v240")
                    bulk_no = b_col3.text_input("New Invoice No.:", disabled=not upd_no, key="bulk_no_v240", placeholder="Leave blank to clear")
                    apply_bulk = b_col4.button("🚀 Apply Bulk Update", use_container_width=True, type="primary")
                    
                    inv_edit = st.data_editor(
                        df_inv_display,
                        column_config={
                            "Select": st.column_config.CheckboxColumn("Select", default=False),
                            "Fee Paid By": st.column_config.SelectboxColumn("✏️ Fee Paid By", options=["Firm", "Client", "N/A"]),
                            "Agent Deadline": st.column_config.DateColumn("📅 Agent Deadline", format="YYYY/MM/DD"),
                            "Invoice Status": st.column_config.SelectboxColumn("💳 Invoice Status", options=["⏳ Pending", "🧾 Billed", "💰 Paid", "📦 Accumulate", "⚪ N/A"], required=True),
                            "Invoice No.": st.column_config.TextColumn("📝 Invoice No."),
                            "branch_code_raw": None,
                            "real_name": None,
                            "clone_type": None
                        }, 
                        use_container_width=True,
                        disabled=[c for c in df_inv_display.columns if c not in ["Select", "Fee Paid By", "Agent Deadline", "Invoice Status", "Invoice No."]],
                        key="inv_grid_v240"
                    )
                    
                    if apply_bulk:
                        selected_rows = df_inv_display[inv_edit["Select"] == True]
                        if len(selected_rows) > 0:
                            try:
                                with engine.begin() as conn:
                                    companies_to_update = {}
                                    
                                    for _, r in selected_rows.iterrows():
                                        b_code = str(r['branch_code_raw'])
                                        c_n = str(r['real_name'])
                                        ctype = str(r['clone_type'])
                                        target_y = str(r['Year'])
                                        
                                        comp_key = (c_n, b_code)
                                        if comp_key not in companies_to_update:
                                            row_info = df_raw[(df_raw['name_en'] == c_n) & (df_raw['branch_code'] == b_code)].iloc[0]
                                            try: comp_dict = json.loads(row_info.get('compliance_records', '{}'))
                                            except: comp_dict = {}
                                            if not isinstance(comp_dict, dict): comp_dict = {}
                                            companies_to_update[comp_key] = comp_dict
                                            
                                        comp_dict = companies_to_update[comp_key]
                                        yr_data = comp_dict.get(target_y, {})
                                        
                                        if ctype == 'HK':
                                            old_st = yr_data.get('hk_inv_status', '⏳ Pending')
                                            old_no = yr_data.get('hk_inv_no', '')
                                        elif ctype == 'OS_ES':
                                            old_st = yr_data.get('es_inv_status', '⏳ Pending')
                                            old_no = yr_data.get('es_inv_no', '')
                                        else:
                                            old_st = yr_data.get('inv_status', '⏳ Pending')
                                            old_no = yr_data.get('inv_no', '')
                                        
                                        new_st_val = bulk_st if bulk_st != "(No Change)" else old_st
                                        new_no_val = bulk_no.strip() if upd_no else old_no
                                        
                                        if ctype == 'HK':
                                            yr_data['hk_inv_status'] = new_st_val
                                            yr_data['hk_inv_no'] = new_no_val
                                        elif ctype == 'OS_ES':
                                            yr_data['es_inv_status'] = new_st_val
                                            yr_data['es_inv_no'] = new_no_val
                                        else:
                                            yr_data['inv_status'] = new_st_val
                                            yr_data['inv_no'] = new_no_val
                                            
                                        comp_dict[target_y] = yr_data
                                        
                                    for (c_n, b_code), final_comp_dict in companies_to_update.items():
                                        conn.execute(
                                            text("UPDATE companies SET compliance_records = :cr WHERE name_en = :n AND COALESCE(NULLIF(branch_code, ''), '000') = :b"),
                                            {"cr": json.dumps(final_comp_dict), "n": c_n, "b": b_code}
                                        )
                                        
                                st.success(f"✅ {len(selected_rows)} records successfully bulk updated!")
                                st.rerun()
                            except Exception as e:
                                st.error(f"❌ Bulk update failed: {e}")
                        else:
                            st.warning("⚠️ Please check the 'Select' box for at least one row.")
                    
                    if st.button("💾 Save Manual Inline Edits", key="btn_save_inv_v240", type="primary"):
                        try:
                            with engine.begin() as conn:
                                companies_to_update = {}
                                
                                for _, r in inv_edit.iterrows():
                                    b_code = str(r['branch_code_raw'])
                                    c_n = str(r['real_name'])
                                    ctype = str(r['clone_type'])
                                    target_y = str(r['Year'])
                                    
                                    new_st = str(r['Invoice Status']).strip()
                                    new_no = str(r['Invoice No.']).strip()
                                    if new_no == 'None': new_no = ""
                                    
                                    new_agent_dl_raw = r.get('Agent Deadline')
                                    if pd.isna(new_agent_dl_raw) or new_agent_dl_raw is None or str(new_agent_dl_raw).strip() == 'NaT':
                                        new_agent_dl = ""
                                    elif isinstance(new_agent_dl_raw, (date, datetime)):
                                        new_agent_dl = new_agent_dl_raw.strftime('%Y-%m-%d')
                                    else:
                                        new_agent_dl = str(new_agent_dl_raw).strip()
                                        
                                    new_fee_by_val = str(r.get('Fee Paid By', '')).strip()
                                    
                                    row_info = df_raw[(df_raw['name_en'] == c_n) & (df_raw['branch_code'] == b_code)].iloc[0]
                                    comp_key = (c_n, b_code)
                                    if comp_key not in companies_to_update:
                                        try: comp_dict = json.loads(row_info.get('compliance_records', '{}'))
                                        except: comp_dict = {}
                                        if not isinstance(comp_dict, dict): comp_dict = {}
                                        companies_to_update[comp_key] = comp_dict
                                        
                                    comp_dict = companies_to_update[comp_key]
                                    yr_data = comp_dict.get(target_y, {})
                                    
                                    if ctype == 'HK':
                                        yr_data['hk_inv_status'] = new_st
                                        yr_data['hk_inv_no'] = new_no
                                        yr_data['hk_agent_dl'] = new_agent_dl
                                        is_hybrid_row = str(row_info['incorp_place']) not in ['HK', '']
                                        if new_fee_by_val and new_fee_by_val != 'None':
                                            if is_hybrid_row: yr_data['hk_br_by'] = new_fee_by_val
                                            else: yr_data['br_paid_by'] = new_fee_by_val
                                    elif ctype == 'OS_ES':
                                        yr_data['es_inv_status'] = new_st
                                        yr_data['es_inv_no'] = new_no
                                        yr_data['es_agent_dl'] = new_agent_dl
                                        if new_fee_by_val and new_fee_by_val != 'None':
                                            yr_data['es_fee_by'] = new_fee_by_val
                                    else:
                                        yr_data['inv_status'] = new_st
                                        yr_data['inv_no'] = new_no
                                        yr_data['agent_dl'] = new_agent_dl
                                        if new_fee_by_val and new_fee_by_val != 'None':
                                            yr_data['fee_by'] = new_fee_by_val
                                            yr_data['br_paid_by'] = new_fee_by_val
                                        
                                    comp_dict[target_y] = yr_data
                                    
                                for (c_n, b_code), final_comp_dict in companies_to_update.items():
                                    conn.execute(
                                        text("UPDATE companies SET compliance_records = :cr WHERE name_en = :n AND COALESCE(NULLIF(branch_code, ''), '000') = :b"),
                                        {"cr": json.dumps(final_comp_dict), "n": c_n, "b": b_code}
                                    )
                                    
                            st.success("✅ Inline Updates Saved Successfully!")
                            st.rerun()
                        except Exception as e:
                            st.error(f"❌ Save failed: {e}")
                    
                    st.write("---")
                    selected_inv = df_inv_display[inv_edit["Select"] == True]
                    sel_inv_tuples = []
                    for _, r in selected_inv.iterrows():
                        sel_inv_tuples.append((str(r['real_name']).strip(), str(r['branch_code_raw']).strip(), str(r['clone_type']).strip()))
                        
                    def match_inv_selected(r):
                        return (str(r['real_name']).strip(), str(r['branch_code_raw']).strip(), str(r['clone_type']).strip()) in sel_inv_tuples
                        
                    export_target_inv = df_inv[df_inv.apply(match_inv_selected, axis=1)]
                    
                    if len(export_target_inv) > 0:
                        export_cols = [c for c in inv_cols_order if c not in ['branch_code_raw', 'real_name', 'clone_type']]
                        export_target_inv = export_target_inv[export_cols]
                    else: export_target_inv = None
                    
                    if export_target_inv is not None:
                        st.info(f"✅ **{len(export_target_inv)}** records selected for export.")
                        
                        ci1, ci2, ci3 = st.columns([4, 2, 2])
                        exp_opt3 = ci1.selectbox(
                            "📤 Select Export Format",
                            [
                                "🏢 Internal Export - PDF (Combined)",
                                "🏢 Internal Export - Excel (Combined)",
                                "🤝 Client Export - ZIP (PDFs by Group)",
                                "🤝 Client Export - ZIP (Excels by Group)",
                                "📄 External Export - PDF (No Group)",
                                "📄 External Export - Excel (No Group)"
                            ],
                            label_visibility="collapsed",
                            key="sel_exp3_v240"
                        )
                        
                        if ci2.button("🚀 Generate Report", use_container_width=True, key="btn_gen3_v240"):
                            with st.spinner("Generating... Please wait..."):
                                now_d = datetime.now(HKT).strftime('%Y%m%d')
                                if "Internal Export - PDF" in exp_opt3:
                                    st.session_state.ex_data3 = generate_inv_pdf(export_target_inv, str(target_year), month_str, filter_inv_place)
                                    st.session_state.ex_name3 = f"Invoicing_{filter_inv_place}_{target_year}_{month_str}_{now_d}.pdf"
                                    st.session_state.ex_mime3 = "application/pdf"
                                elif "Internal Export - Excel" in exp_opt3:
                                    st.session_state.ex_data3 = generate_inv_excel(export_target_inv, str(target_year), month_str, filter_inv_place)
                                    st.session_state.ex_name3 = f"Invoicing_{filter_inv_place}_{target_year}_{month_str}_{now_d}.xlsx"
                                    st.session_state.ex_mime3 = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                                elif "Client Export - ZIP (PDFs" in exp_opt3:
                                    st.session_state.ex_data3 = create_zip_pdfs(export_target_inv, "Invoicing", str(target_year), month_str, filter_inv_place)
                                    st.session_state.ex_name3 = f"Invoicing_{filter_inv_place}_PDF_{target_year}_{month_str}_{now_d}.zip"
                                    st.session_state.ex_mime3 = "application/zip"
                                elif "Client Export - ZIP (Excels" in exp_opt3:
                                    st.session_state.ex_data3 = create_zip_excels(export_target_inv, "Invoicing", str(target_year), month_str, filter_inv_place)
                                    st.session_state.ex_name3 = f"Invoicing_{filter_inv_place}_Excel_{target_year}_{month_str}_{now_d}.zip"
                                    st.session_state.ex_mime3 = "application/zip"
                                elif "External Export - PDF" in exp_opt3:
                                    st.session_state.ex_data3 = generate_inv_pdf(export_target_inv, str(target_year), month_str, filter_inv_place, hide_client_group=True)
                                    st.session_state.ex_name3 = f"Invoicing_External_{filter_inv_place}_{target_year}_{month_str}_{now_d}.pdf"
                                    st.session_state.ex_mime3 = "application/pdf"
                                elif "External Export - Excel" in exp_opt3:
                                    st.session_state.ex_data3 = generate_inv_excel(export_target_inv, str(target_year), month_str, filter_inv_place, hide_client_group=True)
                                    st.session_state.ex_name3 = f"Invoicing_External_{filter_inv_place}_{target_year}_{month_str}_{now_d}.xlsx"
                                    st.session_state.ex_mime3 = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

                        if 'ex_data3' in st.session_state:
                            ci3.download_button(
                                "📥 Click to Download", 
                                data=st.session_state.ex_data3, 
                                file_name=st.session_state.ex_name3, 
                                mime=st.session_state.ex_mime3,
                                type="primary", 
                                use_container_width=True, 
                                key="btn_dl3_v240"
                            )
                    else:
                        st.info("💡 Select checkboxes to export specific companies.")
                else:
                    st.info("No records match the current filter.")
            else:
                st.success("🎉 No companies found for this invoicing period.")
                
    else: st.info("No records found.")

# --- 6. Company Register ---
elif choice == "🏢 Company Register":
    st.title("🏢 Company Records Management")
    mode = st.radio("Mode", ["🆕 Add New", "✏️ Edit Existing", "📋 Copy Existing"], horizontal=True)
    df_all = pd.read_sql("SELECT * FROM companies", engine)
    
    df_all['branch_code'] = df_all['branch_code'].fillna('000').astype(str).replace(['', 'None', 'nan', '<NA>'], '000')
    df_all['biz_name'] = df_all['biz_name'].fillna('').astype(str).replace(['None', 'nan', '<NA>'], '')
    
    groups = pd.read_sql("SELECT group_name FROM client_groups", engine)['group_name'].tolist()
    sorted_groups = sorted([g for g in groups if isinstance(g, str)])
    MIN_DATE = datetime(1900, 1, 1)

    d = {'cg': "", 'en': "", 'ch': "", 'biz_name': "", 'br_ref_date': None, 'ar_ref_date': None, 'cessation_date': None, 'place': "", 'p_oth': "", 'idate': None, 'ci': "", 'is_hk_reg': False, 'hk_idate': None, 'hk_ci': "", 'br': "", 'type': "", 'ra': "", 'ca': "", 'rl': "", 'sl': "", 'cl': "", 'agent': 'Firm', 'year_end': '12/31', 'billing_mode': 'All-in Package', 'n2e': None, 'n2f': None, 'n2d': False, 'n4e': None, 'n4f': None, 'n4d': False, 'nn6_e': None, 'nn6_f': None, 'nn6_d': False, 'dis': None, 'rem': "", 'comp_rec_dict': {}}
    target_name = None
    
    if mode in ["✏️ Edit Existing", "📋 Copy Existing"] and not df_all.empty:
        head_offices = df_all[df_all['branch_code'] == '000']
        sorted_companies = sorted(head_offices['name_en'].unique().tolist())
        
        target_name = st.selectbox("Select Record (Head Office)", [""] + sorted_companies)
        if target_name != "":
            row = head_offices[head_offices['name_en'] == target_name].iloc[0]
            comp_rec = row.get('compliance_records')
            try: comp_rec = json.loads(comp_rec) if isinstance(comp_rec, str) else {}
            except: comp_rec = {}
            if not isinstance(comp_rec, dict): comp_rec = {}
            
            rem_val = str(row.get('remark', ''))
            if rem_val == 'None': rem_val = ""
            
            raw_co_type = str(row.get('co_type', '')).strip()
            if raw_co_type.lower() in ['none', 'nan', '<na>', 'nat', 'null', '']: 
                raw_co_type = ""
            type_options_ref = ["", "Private Company", "Public Company", "Guarantee", "Individual Business", "Non-Hong Kong Company"]
            if raw_co_type and raw_co_type not in type_options_ref:
                raw_lower = raw_co_type.lower()
                if "private" in raw_lower: raw_co_type = "Private Company"
                elif "public" in raw_lower: raw_co_type = "Public Company"
                elif "guarantee" in raw_lower: raw_co_type = "Guarantee"
                elif "individual" in raw_lower or "sole" in raw_lower: raw_co_type = "Individual Business"
                elif "non" in raw_lower or "hk" in raw_lower: raw_co_type = "Non-Hong Kong Company"
                else:
                    matched = next((opt for opt in type_options_ref if opt.lower() == raw_lower), "")
                    raw_co_type = matched
            
            b_mode = str(row.get('billing_mode', 'All-in Package'))
            if 'All-in' in b_mode: b_mode = 'All-in Package'
            elif 'Itemized' in b_mode: b_mode = 'Itemized'

            d = {'cg': row.get('client_group', ""), 'en': row.get('name_en', ""), 'ch': row.get('name_ch', ""), 
                 'biz_name': row.get('biz_name', ""), 
                 'br_ref_date': row.get('br_ref_date'),
                 'ar_ref_date': row.get('ar_ref_date'),
                 'cessation_date': row.get('cessation_date'),
                 'place': row.get('incorp_place', ""), 'p_oth': row.get('incorp_place_others', ""), 'idate': row.get('incorp_date'), 'ci': row.get('ci_no', ""), 'is_hk_reg': str(row.get('is_hk_registered', "")) == 'True', 'hk_idate': row.get('hk_incorp_date'), 'hk_ci': row.get('hk_ci_no', ""), 'br': row.get('br_no', ""), 'type': raw_co_type, 'ra': row.get('reg_addr', ""), 'ca': row.get('corres_addr', ""), 'rl': row.get('round_loc', ""), 'sl': row.get('sign_loc', ""), 'cl': row.get('seal_loc', ""),
                 'agent': str(row.get('agent', 'Firm')), 'year_end': str(row.get('year_end', '12/31')), 'billing_mode': b_mode,
                 'n2e': row.get('nd2a_eff_date'), 'n2f': row.get('nd2a_file_date'), 'n2d': str(row.get('nd2a_download', "")) == 'True', 'n4e': row.get('nd4_eff_date'), 'n4f': row.get('nd4_file_date'), 'n4d': str(row.get('nd4_download', "")) == 'True', 'nn6_e': row.get('nn6_eff_date'), 'nn6_f': row.get('nn6_file_date'), 'nn6_d': str(row.get('nn6_download', "")) == 'True', 'dis': row.get('dissolution_date'), 'rem': rem_val, 'comp_rec_dict': comp_rec}
            if mode == "📋 Copy Existing": d['en'], d['ch'], d['biz_name'] = "", "", ""

    st.header("General Information")
    c1, c2 = st.columns(2)
    with c1: st.markdown("⚠️ Company English Name :red[(Required!)]"); name_en = st.text_input("EN", value=d['en'], label_visibility="collapsed")
    with c2: st.markdown("Company Chinese Name"); name_ch = st.text_input("CH", value=d['ch'], label_visibility="collapsed")
    st.markdown("⚠️ Select Client Group :red[(Required!)]")
    client_group = st.selectbox("Group", [""] + sorted_groups, index=(sorted_groups.index(d['cg'])+1 if d['cg'] in sorted_groups else 0), label_visibility="collapsed")
    st.write("---") 
    
    st.header("⚙️ Advanced & Billing Settings")
    ab1, ab2, ab3 = st.columns(3)
    with ab1:
        agent_opts = ["Firm", "Vistra", "ICS", "TMF", "Others"]
        agent_val = st.selectbox("Registered Agent", agent_opts, index=(agent_opts.index(d['agent']) if d['agent'] in agent_opts else 0))
    with ab2:
        year_end_val = st.text_input("Financial Year End (MM/DD)", value=d['year_end'], help="Applicable to all companies.")
    with ab3:
        bill_opts = ["All-in Package", "Itemized"]
        billing_val = st.selectbox("Billing Mode", bill_opts, index=(bill_opts.index(d['billing_mode']) if d['billing_mode'] in bill_opts else 0))
        
    with st.expander("📌 Additional Custom Settings (Optional)"):
        st.markdown("**Business Name**")
        biz_name = st.text_input("BizName", value=d['biz_name'], label_visibility="collapsed", help="If filled, reports will show Business Name: XXX")
        st.markdown("---")
        c_adv2, c_adv3 = st.columns(2)
        with c_adv2: 
            st.markdown("**Custom BR Ref. Date**")
            st.caption("(Fill this if BR expiry month differs from incorporation month)")
            br_ref_date = st.date_input("BR_Ref", value=to_date(d['br_ref_date']), min_value=MIN_DATE, label_visibility="collapsed", format="YYYY/MM/DD")
        with c_adv3: 
            st.markdown("**Custom AR Ref. Date**")
            st.caption("(Fill this if AR calculation month differs from incorporation month. System automatically adds 42 days.)")
            ar_ref_date = st.date_input("AR_Ref", value=to_date(d['ar_ref_date']), min_value=MIN_DATE, label_visibility="collapsed", format="YYYY/MM/DD")

    st.write("---") 
    
    place_options = ["", "HK", "BVI", "Cayman Island", "Others"]
    st.markdown("⚠️ Place of Incorporation :red[(Required!)]")
    inc_place = st.selectbox("Place", place_options, index=(place_options.index(d['place']) if d['place'] in place_options else 0), label_visibility="collapsed")
    
    place_others = ""
    if inc_place == "Others": 
        st.markdown("⚠️ Specify Others :red[(Required!)]"); place_others = st.text_input("Others_Input", value=d['p_oth'], label_visibility="collapsed")
    
    is_bvi = inc_place not in ["HK", ""]
    
    if inc_place:
        disp_place = "Others" if inc_place == "Others" else inc_place
        c3, c4 = st.columns(2)
        with c3: st.markdown(f"⚠️ {disp_place} Incorp Date :red[(Required!)]"); inc_date = st.date_input("Date", value=to_date(d['idate']), min_value=MIN_DATE, label_visibility="collapsed", format="YYYY/MM/DD")
        with c4: st.markdown(f"⚠️ {disp_place} CI Number :red[(Required!)]"); ci_no = st.text_input("CI", value=d['ci'], label_visibility="collapsed")
    else:
        inc_date = None
        ci_no = ""
    
    is_hk_reg, hk_idate, hk_ci, br_no = False, None, "", ""
    if inc_place == "HK":
        st.markdown("⚠️ HK BR Number (8-digit) :red[(Required!)]")
        br_no = st.text_input("BR", value=d['br'], label_visibility="collapsed", help="只須輸入首 8 位數字。分行號碼將於分行管理中自動結合。")
    elif inc_place in ["BVI", "Cayman Island", "Others"]:
        st.write("---")
        is_hk_reg = st.checkbox("Registered as Non-Hong Kong Company in HK (Part 16)?", value=d['is_hk_reg'])
        if is_hk_reg:
            st.info("📌 Hong Kong Registration Details")
            hk1, hk2 = st.columns(2)
            with hk1: st.markdown("⚠️ HK Incorp Date :red[(Required!)]"); hk_idate = st.date_input("HK_Date", value=to_date(d['hk_idate']), min_value=MIN_DATE, label_visibility="collapsed", format="YYYY/MM/DD")
            with hk2: st.markdown("⚠️ HK CI Number :red[(Required!)]"); hk_ci = st.text_input("HK_CI", value=d['hk_ci'], label_visibility="collapsed")
            st.markdown("⚠️ HK BR Number (8-digit) :red[(Required!)]")
            br_no = st.text_input("BR", value=d['br'], label_visibility="collapsed", help="只須輸入首 8 位數字。分行號碼將於分行管理中自動結合。")

    st.write("---") 
    type_options = ["", "Private Company", "Public Company", "Guarantee", "Individual Business", "Non-Hong Kong Company"]
    st.markdown("⚠️ Company Type :red[(Required!)]"); co_type = st.selectbox("Type", type_options, index=(type_options.index(d['type']) if d['type'] in type_options else 0), label_visibility="collapsed")

    # ==================== 📅 Dynamic Annual Obligations ====================
    updated_comp_json = {}
    if inc_place == "HK" or is_hk_reg or is_bvi:
        st.write("---"); st.header("📅 Annual Obligations")
        base = hk_idate if is_hk_reg and not is_bvi else inc_date
        comp_json_load = d.get('comp_rec_dict', {})
        incorp_year = base.year if base else None
        is_hybrid_ui = is_hk_reg and is_bvi
        
        if base:
            today_cal = datetime.now(HKT).date()
            for k, v in comp_json_load.items(): updated_comp_json[k] = v
                
            disp_tabs = [current_system_year - 1, current_system_year, current_system_year + 1]

            for target_yr in disp_tabs:
                with st.expander(f"📌 Year {target_yr} Compliance (FY {target_yr})", expanded=(target_yr == current_system_year)):
                    fy_main = target_yr 
                    fy_afr = target_yr - 1 if is_bvi else target_yr 
                    
                    data_main = updated_comp_json.get(str(fy_main), {})
                    data_afr = updated_comp_json.get(str(fy_afr), {})
                    
                    prev_main = updated_comp_json.get(str(fy_main - 1), {})
                    prev_afr_data = updated_comp_json.get(str(fy_afr - 1), {})
                    
                    pay_opts = ["Firm", "Client", "N/A"]
                    cr_opts = ["Pending", "Processing", "Returned", "Completed", "Exempt (Dormant)", "Exempt"]
                    
                    def render_offshore_block(y, y_afr, base_dt, c_data, p_data, afr_data, afr_p_data):
                        val_fee_by = c_data.get('br_paid_by', c_data.get('fee_by', p_data.get('br_paid_by', 'Firm')))
                        val_afr_fee_by = afr_data.get('afr_fee_by', afr_p_data.get('afr_fee_by', 'Firm'))
                        val_es_fee_by = c_data.get('es_fee_by', p_data.get('es_fee_by', 'Firm'))
                        
                        inc_yr = base_dt.year if base_dt else None
                        if inc_yr and y < inc_yr:
                            val_fee_by, val_afr_fee_by, val_es_fee_by = 'N/A', 'N/A', 'N/A'
                            
                        nxt_br = calc_bvi_fee_deadline(base_dt, y)
                        nxt_ar = calc_afr_deadline(year_end_val, y_afr)
                        nxt_es = calc_es_deadline(base_dt, y)
                        
                        st.markdown(f"##### 🌴 Offshore Obligations (Year {y})")
                        bvi_r1 = st.columns(3)
                        with bvi_r1[0]:
                            if inc_yr and y == inc_yr: fee_by = st.selectbox(f"Annual Fee Paid By ({y})", [val_fee_by], index=0, disabled=True, key=f"os_f_by_d_{y}")
                            else: fee_by = st.selectbox(f"Annual Fee Paid By ({y})", pay_opts, index=(pay_opts.index(val_fee_by) if val_fee_by in pay_opts else 0), key=f"os_f_by_{y}")
                        with bvi_r1[1]:
                            if inc_yr and y == inc_yr:
                                st.text_input(f"Annual Fee Paid Date ({y})", value="Exempt (1st Year)", disabled=True, key=f"os_f_dt_d1_{y}"); l_fee = None
                            elif fee_by == "N/A":
                                st.text_input(f"Annual Fee Paid Date ({y})", value="N/A", disabled=True, key=f"os_f_dt_d2_{y}"); l_fee = None
                            else:
                                l_fee = st.date_input(f"Annual Fee Paid Date ({y})", value=to_date(c_data.get('fee_date', c_data.get('br_date'))), min_value=MIN_DATE, key=f"os_f_dt_{y}", format="YYYY/MM/DD")
                        with bvi_r1[2]: st.info(f"Deadline: {nxt_br.strftime('%Y/%m/%d') if nxt_br else 'N/A'}")
                        
                        bvi_r2 = st.columns(3)
                        is_all_in = 'All-in' in billing_val
                        with bvi_r2[0]:
                            if inc_yr and y == inc_yr:
                                afr_f_by = fee_by
                                st.selectbox(f"AFR Fee Paid By ({y})", [afr_f_by], index=0, disabled=True, key=f"os_afr_by_d1_{y}")
                            elif is_all_in:
                                afr_f_by = fee_by
                                st.selectbox(f"AFR Fee Paid By ({y})", [afr_f_by], index=0, disabled=True, key=f"os_afr_by_d2_{y}")
                            else:
                                afr_f_by = st.selectbox(f"AFR Fee Paid By ({y})", pay_opts, index=(pay_opts.index(val_afr_fee_by) if val_afr_fee_by in pay_opts else 0), key=f"os_afr_by_{y}")
                        with bvi_r2[1]:
                            if inc_yr and y == inc_yr:
                                st.text_input(f"AFR Fee Paid Date ({y})", value="Exempt (1st Year)", disabled=True, key=f"os_afr_fdt_d1_{y}"); l_afr_fee = None
                            elif is_all_in:
                                if l_fee:
                                    st.date_input(f"AFR Fee Paid Date ({y})", value=l_fee, disabled=True, key=f"os_afr_fdt_d2_{y}", format="YYYY/MM/DD")
                                    l_afr_fee = l_fee
                                else:
                                    st.text_input(f"AFR Fee Paid Date ({y})", value="N/A" if fee_by == "N/A" else "", disabled=True, key=f"os_afr_fdt_d3_{y}"); l_afr_fee = None
                            else:
                                if afr_f_by == "N/A":
                                    st.text_input(f"AFR Fee Paid Date ({y})", value="N/A", disabled=True, key=f"os_afr_fdt_d4_{y}"); l_afr_fee = None
                                else:
                                    l_afr_fee = st.date_input(f"AFR Fee Paid Date ({y})", value=to_date(afr_data.get('afr_fee_date')), min_value=MIN_DATE, key=f"os_afr_fdt_{y}", format="YYYY/MM/DD")
                        with bvi_r2[2]:
                            if inc_yr and y == inc_yr:
                                st.text_input(f"AFR Filed Date ({y})", value="Exempt (1st Year)", disabled=True, key=f"os_afr_dt_d1_{y}"); l_afr = None
                            else:
                                l_afr = st.date_input(f"AFR Filed Date ({y})", value=to_date(afr_data.get('ar_date')), min_value=MIN_DATE, key=f"os_afr_dt_{y}", format="YYYY/MM/DD")
                                st.info(f"Deadline: {nxt_ar.strftime('%Y/%m/%d') if nxt_ar else 'N/A'}")
                                
                        bvi_r3 = st.columns(3)
                        with bvi_r3[0]:
                            if inc_yr and y == inc_yr: es_f_by = st.selectbox(f"ES Fee Paid By ({y})", [val_es_fee_by], index=0, disabled=True, key=f"os_es_by_d1_{y}")
                            else: es_f_by = st.selectbox(f"ES Fee Paid By ({y})", pay_opts, index=(pay_opts.index(val_es_fee_by) if val_es_fee_by in pay_opts else 2), key=f"os_es_by_{y}")
                        with bvi_r3[1]:
                            if inc_yr and y == inc_yr:
                                st.text_input(f"ES Fee Paid Date ({y})", value="Exempt (1st Year)", disabled=True, key=f"os_es_fdt_d1_{y}"); l_es_fee = None
                            elif es_f_by == "N/A":
                                st.text_input(f"ES Fee Paid Date ({y})", value="N/A", disabled=True, key=f"os_es_fdt_d2_{y}"); l_es_fee = None
                            else:
                                l_es_fee = st.date_input(f"ES Fee Paid Date ({y})", value=to_date(c_data.get('es_fee_date')), min_value=MIN_DATE, key=f"os_es_fdt_{y}", format="YYYY/MM/DD")
                        with bvi_r3[2]:
                            if inc_yr and y == inc_yr:
                                st.text_input(f"ES Filed Date ({y})", value="Exempt (1st Year)", disabled=True, key=f"os_es_dt_d1_{y}"); l_es = None
                            else:
                                l_es = st.date_input(f"ES Filed Date ({y})", value=to_date(c_data.get('es_date')), min_value=MIN_DATE, key=f"os_es_dt_{y}", format="YYYY/MM/DD")
                                st.info(f"Deadline: {nxt_es.strftime('%Y/%m/%d') if nxt_es else 'N/A'}")
                                
                        fin_afr_st = "Completed" if l_afr else "Pending"
                        fin_es_st = "Completed" if l_es else "Pending"
                        if inc_yr and y == inc_yr: fin_afr_st, fin_es_st = "Exempt", "Exempt"
                        
                        return fee_by, l_fee, afr_f_by, l_afr_fee, l_afr, fin_afr_st, es_f_by, l_es_fee, l_es, fin_es_st

                    def render_hk_block(y, base_dt, c_data, p_data):
                        val_br_by = c_data.get('hk_br_by' if is_hybrid_ui else 'br_paid_by', p_data.get('hk_br_by' if is_hybrid_ui else 'br_paid_by', 'Firm'))
                        val_ar_fee_by = c_data.get('hk_ar_fee_by', p_data.get('hk_ar_fee_by', 'Firm'))
                        
                        inc_yr = base_dt.year if base_dt else None
                        if inc_yr and y < inc_yr: 
                            val_br_by = 'N/A'
                            val_ar_fee_by = 'N/A'
                        
                        nxt_br = get_anniv(y, br_ref_date.month, br_ref_date.day) if br_ref_date else get_anniv(y, base_dt.month, base_dt.day) if base_dt else None
                        nxt_ar = calc_ar_deadline(base_dt, ar_ref_date, y)
                        
                        st.markdown(f"##### 🇭🇰 HK Part 16 Obligations (Year {y})" if is_hybrid_ui else f"##### 🇭🇰 HK Obligations (Year {y})")
                        hk_r1 = st.columns(3)
                        with hk_r1[0]:
                            if inc_yr and y == inc_yr: br_by = st.selectbox(f"BR Paid By ({y})", [val_br_by], index=0, disabled=True, key=f"hk_br_by_d1_{y}")
                            else: br_by = st.selectbox(f"BR Paid By ({y})", pay_opts, index=(pay_opts.index(val_br_by) if val_br_by in pay_opts else 0), key=f"hk_br_by_{y}")
                        with hk_r1[1]:
                            if br_by == "N/A":
                                st.text_input(f"BR Paid Date ({y})", value="N/A", disabled=True, key=f"hk_br_dt_d2_{y}"); l_br = None
                            else:
                                saved_br = to_date(c_data.get('hk_br_date' if is_hybrid_ui else 'br_date'))
                                l_br = st.date_input(f"BR Paid Date ({y})", value=saved_br, min_value=MIN_DATE, key=f"hk_br_dt_{y}", format="YYYY/MM/DD")
                        with hk_r1[2]: st.info(f"Deadline: {nxt_br.strftime('%Y/%m/%d') if nxt_br else 'N/A'}")
                        
                        hk_r2 = st.columns(3)
                        with hk_r2[0]:
                            if inc_yr and y == inc_yr: ar_fee_by = st.selectbox(f"AR Fee Paid By ({y})", [val_ar_fee_by], index=0, disabled=True, key=f"hk_ar_f_by_d1_{y}")
                            else: ar_fee_by = st.selectbox(f"AR Fee Paid By ({y})", pay_opts, index=(pay_opts.index(val_ar_fee_by) if val_ar_fee_by in pay_opts else 0), key=f"hk_ar_f_by_{y}")
                        with hk_r2[1]:
                            if inc_yr and y == inc_yr:
                                st.text_input(f"AR Fee Paid Date ({y})", value="Exempt (1st Year)", disabled=True, key=f"hk_ar_f_dt_d1_{y}"); l_ar_fee = None
                            elif ar_fee_by == "N/A":
                                st.text_input(f"AR Fee Paid Date ({y})", value="N/A", disabled=True, key=f"hk_ar_f_dt_d2_{y}"); l_ar_fee = None
                            else:
                                saved_ar_f_dt = to_date(c_data.get('hk_ar_fee_date'))
                                l_ar_fee = st.date_input(f"AR Fee Paid Date ({y})", value=saved_ar_f_dt, min_value=MIN_DATE, key=f"hk_ar_f_dt_{y}", format="YYYY/MM/DD")
                        with hk_r2[2]: st.write("")
                        
                        hk_r3 = st.columns(3)
                        with hk_r3[0]:
                            saved_ar_st = str(c_data.get('hk_ar_status' if is_hybrid_ui else 'ar_cr_status', 'Pending'))
                            if inc_yr and y == inc_yr:
                                st.text_input(f"AR Filed Date ({y})", value="Exempt (1st Year)", disabled=True, key=f"hk_ar_dt_d1_{y}"); l_ar = None
                            elif saved_ar_st == 'Exempt (Dormant)':
                                st.text_input(f"AR Filed Date ({y})", value="N/A (Dormant)", disabled=True, key=f"hk_ar_dt_d2_{y}"); l_ar = None
                            else:
                                saved_ar = to_date(c_data.get('hk_ar_date' if is_hybrid_ui else 'ar_date'))
                                l_ar = st.date_input(f"AR Filed Date ({y})", value=saved_ar, min_value=MIN_DATE, key=f"hk_ar_dt_{y}", format="YYYY/MM/DD")
                        with hk_r3[1]:
                            if inc_yr and y == inc_yr:
                                st.text_input(f"AR CR Status ({y})", value="Exempt (1st Year)", disabled=True, key=f"hk_ar_st_d1_{y}"); fin_cr = "Exempt"
                            else:
                                if l_ar:
                                    st.selectbox(f"AR CR Status ({y})", ["Completed"], disabled=True, key=f"hk_ar_st_d2_{y}"); fin_cr = "Completed"
                                else:
                                    cr_idx = cr_opts.index(saved_ar_st) if saved_ar_st in cr_opts else 0
                                    fin_cr = st.selectbox(f"AR CR Status ({y})", cr_opts, index=cr_idx, key=f"hk_ar_st_{y}")
                        with hk_r3[2]: st.info(f"Deadline: {nxt_ar.strftime('%Y/%m/%d') if nxt_ar else 'N/A'}")
                        
                        return br_by, l_br, ar_fee_by, l_ar_fee, l_ar, fin_cr

                    if is_hybrid_ui:
                        t_os, t_hk = st.tabs(["🌴 Offshore", "🇭🇰 HK Part 16"])
                        with t_os:
                            fee_by, l_fee, afr_f_by, l_afr_fee, l_afr, fin_afr_st, es_f_by, l_es_fee, l_es, fin_es_st = render_offshore_block(fy_main, fy_afr, to_date(d['idate']), data_main, prev_main, data_afr, prev_afr_data)
                        with t_hk:
                            hk_br_by, hk_l_br, hk_ar_fee_by, hk_l_ar_fee, hk_l_ar, hk_fin_cr = render_hk_block(fy_main, hk_idate, data_main, prev_main)
                    elif is_bvi:
                        fee_by, l_fee, afr_f_by, l_afr_fee, l_afr, fin_afr_st, es_f_by, l_es_fee, l_es, fin_es_st = render_offshore_block(fy_main, fy_afr, base, data_main, prev_main, data_afr, prev_afr_data)
                        hk_br_by, hk_l_br, hk_ar_fee_by, hk_l_ar_fee, hk_l_ar, hk_fin_cr = 'N/A', None, 'N/A', None, None, 'N/A'
                    else:
                        hk_br_by, hk_l_br, hk_ar_fee_by, hk_l_ar_fee, hk_l_ar, hk_fin_cr = render_hk_block(fy_main, base, data_main, prev_main)
                        fee_by, l_fee, afr_f_by, l_afr_fee, l_afr, fin_afr_st, es_f_by, l_es_fee, l_es, fin_es_st = 'N/A', None, 'N/A', None, None, 'N/A', 'N/A', None, None, 'N/A'

                    if str(fy_main) not in updated_comp_json: updated_comp_json[str(fy_main)] = {}
                    if str(fy_afr) not in updated_comp_json: updated_comp_json[str(fy_afr)] = {}

                    inv_st_pres = str(data_main.get('inv_status', '⏳ Pending'))
                    inv_no_pres = str(data_main.get('inv_no', ''))
                    hk_inv_st_pres = str(data_main.get('hk_inv_status', '⏳ Pending'))
                    hk_inv_no_pres = str(data_main.get('hk_inv_no', ''))
                    es_inv_st_pres = str(data_main.get('es_inv_status', '⏳ Pending'))
                    es_inv_no_pres = str(data_main.get('es_inv_no', ''))

                    if is_hybrid_ui:
                        updated_comp_json[str(fy_main)]["hk_br_by"] = hk_br_by
                        updated_comp_json[str(fy_main)]["hk_br_date"] = hk_l_br.strftime('%Y-%m-%d') if hk_l_br else None
                        updated_comp_json[str(fy_main)]["hk_ar_fee_by"] = hk_ar_fee_by
                        updated_comp_json[str(fy_main)]["hk_ar_fee_date"] = hk_l_ar_fee.strftime('%Y-%m-%d') if hk_l_ar_fee else None
                        updated_comp_json[str(fy_main)]["hk_ar_date"] = hk_l_ar.strftime('%Y-%m-%d') if hk_l_ar else None
                        updated_comp_json[str(fy_main)]["hk_ar_status"] = hk_fin_cr
                        
                        updated_comp_json[str(fy_main)]["br_paid_by"] = fee_by
                        updated_comp_json[str(fy_main)]["br_date"] = l_fee.strftime('%Y-%m-%d') if l_fee else None
                        updated_comp_json[str(fy_main)]["es_fee_by"] = es_f_by
                        updated_comp_json[str(fy_main)]["es_fee_date"] = l_es_fee.strftime('%Y-%m-%d') if l_es_fee else None
                        updated_comp_json[str(fy_main)]["es_date"] = l_es.strftime('%Y-%m-%d') if l_es else None
                        updated_comp_json[str(fy_main)]["es_status"] = fin_es_st
                        
                        updated_comp_json[str(fy_afr)]["afr_fee_by"] = afr_f_by
                        updated_comp_json[str(fy_afr)]["afr_fee_date"] = l_afr_fee.strftime('%Y-%m-%d') if l_afr_fee else None
                        updated_comp_json[str(fy_afr)]["ar_date"] = l_afr.strftime('%Y-%m-%d') if l_afr else None
                        updated_comp_json[str(fy_afr)]["ar_cr_status"] = fin_afr_st
                    else:
                        updated_comp_json[str(fy_main)]["br_paid_by"] = fee_by if is_bvi else hk_br_by
                        updated_comp_json[str(fy_main)]["br_date"] = (l_fee.strftime('%Y-%m-%d') if l_fee else None) if is_bvi else (hk_l_br.strftime('%Y-%m-%d') if hk_l_br else None)
                        
                        if is_bvi:
                            updated_comp_json[str(fy_main)]["es_fee_by"] = es_f_by
                            updated_comp_json[str(fy_main)]["es_fee_date"] = l_es_fee.strftime('%Y-%m-%d') if l_es_fee else None
                            updated_comp_json[str(fy_main)]["es_date"] = l_es.strftime('%Y-%m-%d') if l_es else None
                            updated_comp_json[str(fy_main)]["es_status"] = fin_es_st
                            
                            updated_comp_json[str(fy_afr)]["afr_fee_by"] = afr_f_by
                            updated_comp_json[str(fy_afr)]["afr_fee_date"] = l_afr_fee.strftime('%Y-%m-%d') if l_afr_fee else None
                            updated_comp_json[str(fy_afr)]["ar_date"] = l_afr.strftime('%Y-%m-%d') if l_afr else None
                            updated_comp_json[str(fy_afr)]["ar_cr_status"] = fin_afr_st
                        else:
                            updated_comp_json[str(fy_main)]["hk_ar_fee_by"] = hk_ar_fee_by
                            updated_comp_json[str(fy_main)]["hk_ar_fee_date"] = hk_l_ar_fee.strftime('%Y-%m-%d') if hk_l_ar_fee else None
                            updated_comp_json[str(fy_main)]["ar_date"] = hk_l_ar.strftime('%Y-%m-%d') if hk_l_ar else None
                            updated_comp_json[str(fy_main)]["ar_cr_status"] = hk_fin_cr
                            
                    updated_comp_json[str(fy_main)]["inv_status"] = inv_st_pres
                    updated_comp_json[str(fy_main)]["inv_no"] = inv_no_pres
                    updated_comp_json[str(fy_main)]["hk_inv_status"] = hk_inv_st_pres
                    updated_comp_json[str(fy_main)]["hk_inv_no"] = hk_inv_no_pres
                    updated_comp_json[str(fy_main)]["es_inv_status"] = es_inv_st_pres
                    updated_comp_json[str(fy_main)]["es_inv_no"] = es_inv_no_pres
                    
                    updated_comp_json[str(fy_main)]["hk_agent_dl"] = data_main.get('hk_agent_dl', '')
                    updated_comp_json[str(fy_main)]["agent_dl"] = data_main.get('agent_dl', '')
                    updated_comp_json[str(fy_main)]["es_agent_dl"] = data_main.get('es_agent_dl', '')

    n2e, n2f, n2d = d['n2e'], d['n2f'], d['n2d']
    n4e, n4f, n4d = d['n4e'], d['n4f'], d['n4d']
    nn6_e, nn6_f, nn6_d = d['nn6_e'], d['nn6_f'], d['nn6_d']

    if inc_place == "HK":
        st.write("---"); st.header("📝 Compliance Filings (Local Company)")
        st.subheader("📑 Company Secretary Appointment (ND2A)")
        cc1, cc2, cc3, cc4 = st.columns([3, 3, 3, 1])
        with cc1: n2e = st.date_input("Effective Date (Appt)", value=to_date(d['n2e']), min_value=MIN_DATE, key="n2e_v240", format="YYYY/MM/DD")
        with cc2: n2f = st.date_input("Filing Date (ND2A)", value=to_date(d['n2f']), min_value=MIN_DATE, key="n2f_v240", format="YYYY/MM/DD")
        with cc3:
            st.info("Statutory Period: 15 days")
            if n2e: n2_deadline = (n2e + timedelta(days=15)); st.markdown(f"**Deadline: :red[{n2_deadline.strftime('%Y/%m/%d')}]**") 
        with cc4: n2d = st.checkbox("Downloaded", value=d['n2d'], key="n2d_v240")
        
        st.subheader("📑 Company Secretary Resignation (ND4)")
        cc5, cc6, cc7, cc8 = st.columns([3, 3, 3, 1])
        with cc5: n4e = st.date_input("Effective Date (Resign)", value=to_date(d['n4e']), min_value=MIN_DATE, key="n4e_v240", format="YYYY/MM/DD")
        with cc6: n4f = st.date_input("Filing Date (ND4)", value=to_date(d['n4f']), min_value=MIN_DATE, key="n4f_v240", format="YYYY/MM/DD")
        with cc7:
            st.info("Statutory Period: 15 days")
            if n4e: n4_deadline = (n4e + timedelta(days=15)); st.markdown(f"**Deadline: :red[{n4_deadline.strftime('%Y/%m/%d')}]**") 
        with cc8: n4d = st.checkbox("Downloaded", value=d['n4d'], key="n4d_v240")
        
    elif is_hk_reg:
        st.write("---"); st.header("📝 Compliance Filings (Non-HK Company)")
        st.subheader("📑 Secretary & Director Changes (NN6)")
        c_nn1, c_nn2, c_nn3, c_nn4 = st.columns([3, 3, 3, 1])
        with c_nn1: nn6_e = st.date_input("Effective Date", value=to_date(d['nn6_e']), min_value=MIN_DATE, key="nn6_e_v240", format="YYYY/MM/DD")
        with c_nn2: nn6_f = st.date_input("Filing Date (NN6)", value=to_date(d['nn6_f']), min_value=MIN_DATE, key="nn6_f_v240", format="YYYY/MM/DD")
        with c_nn3:
            st.info("Statutory Period: 1 Month")
            if nn6_e:
                nn6_deadline = add_one_month(nn6_e)
                st.markdown(f"**Deadline: :red[{nn6_deadline.strftime('%Y/%m/%d')}]**")
        with c_nn4: nn6_d = st.checkbox("Downloaded", value=d['nn6_d'], key="nn6_d_v240")

    st.write("---"); st.subheader("📍 Address & Contact")
    ca1, ca2 = st.columns(2)
    with ca1: st.markdown("⚠️ Registered Office Address :red[(Required!)]"); reg_addr = st.text_area("Reg", value=d['ra'], label_visibility="collapsed")
    with ca2: st.markdown("⚠️ Correspondence Address :red[(Required!)]"); corres_addr = st.text_area("Corres", value=d['ca'], label_visibility="collapsed")
    st.subheader("📔 Seal Storage")
    l1, l2, l3 = st.columns(3)
    with l1: st.markdown("⚠️ Round Chop Location :red[(Required!)]"); round_l = st.text_input("Round", value=d['rl'], label_visibility="collapsed")
    with l2: st.markdown("⚠️ Signature Chop Location :red[(Required!)]"); sign_l = st.text_input("Sign", value=d['sl'], label_visibility="collapsed")
    with l3: st.markdown("⚠️ Common Seal Location :red[(Required!)]"); common_l = st.text_input("Seal", value=d['cl'], label_visibility="collapsed")
    st.write("---"); st.markdown("Company Dissolution Date"); dis_date = st.date_input("Dissolution", value=to_date(d['dis']), min_value=MIN_DATE, label_visibility="collapsed", format="YYYY/MM/DD")
    
    st.write("---"); st.subheader("📌 Remarks")
    remark_input = st.text_area("Remark", value=d['rem'], help="If filled, this remark will show up on reports and dashboards.")
    
    row_v240 = {'client_group': client_group, 'name_en': name_en, 'name_ch': name_ch, 'biz_name': biz_name, 'branch_code': '000', 'br_ref_date': br_ref_date, 'ar_ref_date': ar_ref_date, 'cessation_date': None, 'incorp_place': inc_place, 'incorp_place_others': place_others, 'incorp_date': inc_date, 'ci_no': ci_no, 'is_hk_registered': is_hk_reg, 'hk_incorp_date': hk_idate, 'hk_ci_no': hk_ci, 'br_no': br_no, 'co_type': co_type, 'reg_addr': reg_addr, 'corres_addr': corres_addr, 'round_loc': round_l, 'sign_loc': sign_l, 'seal_loc': common_l, 'agent': agent_val, 'year_end': year_end_val, 'billing_mode': billing_val, 'nd2a_eff_date': n2e, 'nd2a_file_date': n2f, 'nd2a_download': n2d, 'nd4_eff_date': n4e, 'nd4_file_date': n4f, 'nd4_download': n4d, 'nn6_eff_date': nn6_e, 'nn6_file_date': nn6_f, 'nn6_download': nn6_d, 'dissolution_date': dis_date, 'remark': remark_input, 'compliance_records': json.dumps(updated_comp_json)}
    
    updated_branch_biz = {}
    if mode == "✏️ Edit Existing" and target_name:
        st.write("---")
        st.header("🏢 Branches Management")
        st.info("💡 The main branch and sub-branches share core data like registered address and incorp date. Updating the main branch below will automatically sync to all branches.")
        
        branches_df = df_all[(df_all['name_en'] == target_name) & (df_all['branch_code'] != '000')].copy()
        
        if not branches_df.empty:
            for _, br in branches_df.iterrows():
                b_code = str(br['branch_code']).strip()
                b_biz = str(br.get('biz_name', ''))
                b_br_ref = to_date(br.get('br_ref_date'))
                b_cess = to_date(br.get('cessation_date'))
                
                col1, col2, col3, col4, col5 = st.columns([1.5, 2.5, 2.5, 2, 1.5])
                col1.markdown(f"**Branch: -{b_code}**")
                with col2:
                    new_b_biz = st.text_input(f"Business Name", value=b_biz if (b_biz and b_biz != 'None') else '', key=f"edit_bbiz_{b_code}", label_visibility="collapsed", placeholder="Business Name")
                    updated_branch_biz[b_code] = new_b_biz
                col3.markdown(f"BR Ref Date: **{b_br_ref.strftime('%Y/%m/%d') if b_br_ref else 'Default'}**")
                col4.markdown(f"Cessed: **{b_cess.strftime('%Y/%m/%d') if b_cess else 'N/A'}**")
                with col5:
                    if st.button(f"🗑️ Delete", key=f"del_br_{b_code}"):
                        try:
                            with engine.begin() as conn:
                                conn.execute(
                                    text("DELETE FROM companies WHERE name_en = :n AND branch_code = :b"),
                                    {"n": target_name, "b": b_code}
                                )
                            st.success(f"Branch {b_code} deleted!")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Delete Error: {e}")
                            
        with st.expander("➕ Add New Branch"):
            b_c1, b_c2, b_c3, b_c4 = st.columns(4)
            with b_c1: new_bcode = st.text_input("Branch Code (e.g. 001)")
            with b_c2: new_bbiz = st.text_input("Business Name")
            with b_c3: new_br_ref = st.date_input("BR Ref Date", value=None, min_value=MIN_DATE)
            with b_c4: new_cess = st.date_input("Cessation Date", value=None, min_value=MIN_DATE)

            if st.button("Save New Branch", key="btn_add_new_branch"):
                clean_bcode = new_bcode.strip()
                if not clean_bcode or clean_bcode == '000':
                    st.error("❌ Please enter a valid branch code (e.g. 001)")
                else:
                    new_br_row = row_v240.copy()
                    new_br_row['branch_code'] = clean_bcode
                    new_br_row['biz_name'] = new_bbiz.strip()
                    new_br_row['br_ref_date'] = new_br_ref
                    new_br_row['cessation_date'] = new_cess
                    new_br_row['ar_ref_date'] = None
                    new_br_row['compliance_records'] = "{}"
                    try:
                        safe_to_sql(pd.DataFrame([new_br_row]), 'companies', engine, if_exists='append')
                        st.success(f"✅ Branch {clean_bcode} Added successfully!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Save Failed: {e}")

    mandatory_fields = {"Client Group": client_group, "English Name": name_en, "Place": inc_place, "Company Type": co_type, "Registered Address": reg_addr, "Correspondence Address": corres_addr, "Round Chop Location": round_l, "Signature Chop Location": sign_l, "Common Seal Location": common_l}
    
    if inc_place:
        mandatory_fields[f"{inc_place} Incorp Date"] = inc_date
        mandatory_fields[f"{inc_place} CI Number"] = ci_no
        if inc_place == "Others": mandatory_fields["Specify Others"] = place_others
        if inc_place == "HK": mandatory_fields["BR Number (8-digit)"] = br_no
        
    if is_hk_reg:
        mandatory_fields["HK Incorp Date"] = hk_idate
        mandatory_fields["HK CI Number"] = hk_ci
        mandatory_fields["HK BR Number (8-digit)"] = br_no
        
    missing = [k for k, v in mandatory_fields.items() if not v or str(v).strip() == ""]

    st.write("---")
    if mode in ["🆕 Add New", "📋 Copy Existing"]:
        if st.button("💾 Save To Cloud", key="btn_save_v240"):
            if missing: st.error(f"❌ Missing mandatory fields: {', '.join(missing)}")
            else:
                try:
                    safe_to_sql(pd.DataFrame([row_v240]), 'companies', engine, if_exists='append')
                    st.success("✅ Success!"); st.rerun()
                except Exception as save_err:
                    st.error(f"❌ Save Failed! Error details: {save_err}")
    else:
        u_col, d_col = st.columns(2)
        with u_col.popover("🆙 Update"):
            if st.button("Confirm Update (Sync Main & Branches)", key="btn_update_v240"):
                if missing: st.error(f"❌ Missing mandatory fields: {', '.join(missing)}")
                else:
                    try:
                        df_backup = df_all.copy() 
                        existing_branches = df_all[(df_all['name_en'] == target_name) & (df_all['branch_code'] != '000')].to_dict('records')
                        
                        df_remaining = df_all[df_all['name_en'] != target_name]
                        
                        insert_list = [row_v240]
                        for br in existing_branches:
                            b_code = str(br.get('branch_code')).strip()
                            br_updated = row_v240.copy()
                            br_updated['branch_code'] = b_code
                            br_updated['biz_name'] = updated_branch_biz.get(b_code, br.get('biz_name'))
                            br_updated['br_ref_date'] = br.get('br_ref_date')
                            br_updated['cessation_date'] = br.get('cessation_date')
                            br_updated['ar_ref_date'] = None
                            br_updated['compliance_records'] = br.get('compliance_records', '{}')
                            insert_list.append(br_updated)
                            
                        df_merged = pd.concat([df_remaining, pd.DataFrame(insert_list)], ignore_index=True)
                        safe_to_sql(df_merged, 'companies', engine, if_exists='replace')
                        st.success("✅ Updated Company & Synchronized all Branches!"); st.rerun()
                    except Exception as trans_err:
                        try:
                            safe_to_sql(df_backup, 'companies', engine, if_exists='replace')
                        except Exception:
                            pass
                        st.error(f"🛑 SQL Error Detected! Rollback completed. Details: {trans_err}")
        with d_col.popover("🚨 DELETE"):
            st.error(f"Delete {target_name} and ALL its branches?"); conf_s = st.text_input("Type DELETE", key="single_del_v240")
            if st.button("Confirm Delete Record", disabled=(conf_s != "DELETE"), key="btn_del_single_v240"):
                try:
                    with engine.begin() as conn:
                        conn.execute(text("DELETE FROM companies WHERE name_en = :n"), {"n": target_name})
                    st.success("✅ Deleted successfully!"); st.rerun()
                except Exception as del_err:
                    st.error(f"❌ Delete failed: {del_err}")

# --- 7. Group Management ---
elif choice == "⚙️ Group Management":
    st.header("⚙️ Group Management")
    new_g = st.text_input("New Group Name", key="new_group_input_v240")
    if st.button("Add Group", key="btn_add_group_v240"):
        if new_g.strip():
            safe_to_sql(pd.DataFrame([{'group_name': new_g.strip()}]), 'client_groups', engine, if_exists='append')
            st.rerun()
    st.write("---")
    g_df = pd.read_sql("SELECT * FROM client_groups", engine)
    if not g_df.empty:
        g_df = g_df.sort_values(by=['group_name'], na_position='last')
        target = st.selectbox("Select Group", g_df['group_name'].tolist(), key="select_group_manage_v240")
        c1, c2 = st.columns(2)
        with c1.popover("✏️ Rename Group"):
            ren = st.text_input("New Name:", key="rename_input_v240")
            conf_r = st.text_input("Type RENAME", key="rename_confirm_text_v240")
            if st.button("Confirm Rename", disabled=(conf_r != "RENAME"), key="btn_group_rename_v240"):
                if ren.strip():
                    with engine.begin() as conn:
                        conn.execute(text("UPDATE companies SET client_group = :new WHERE client_group = :old"), {"new": ren.strip(), "old": target})
                        conn.execute(text("UPDATE client_groups SET group_name = :new WHERE group_name = :old"), {"new": ren.strip(), "old": target})
                    st.rerun()
        with c2.popover("🗑️ Delete Group"):
            if st.button("Confirm Delete Group", key="btn_group_delete_v240"): 
                with engine.begin() as conn:
                    conn.execute(text("DELETE FROM client_groups WHERE group_name = :old"), {"old": target})
                st.rerun()

# --- 8. Data Exchange ---
elif choice == "📤 Data Exchange":
    st.header("📤 Data Exchange")
    c1, c2 = st.columns(2)
    now_dx = datetime.now(HKT).strftime('%Y%m%d')
    
    base_cols_t = [c for c in TEMPLATE_COLS if c != 'remark']
    dyn_cols_t = []
    for y in report_years:
        dyn_cols_t.extend([f"{y} Fee Paid By", f"{y} Fee Paid Date", f"{y} AR/AFR Fee Paid By", f"{y} AR/AFR Fee Paid Date", f"{y} AR/AFR Filed Date", f"{y} AR/AFR Status", f"{y} ES Fee Paid By", f"{y} ES Fee Paid Date", f"{y} ES Filed Date", f"{y} ES Status"])
    ordered_cols = base_cols_t + dyn_cols_t + ['remark']
    
    df_template = pd.DataFrame(columns=ordered_cols)
    df_template.rename(columns=EXCHANGE_COL_MAPPING, inplace=True)
    
    buf_t = io.BytesIO(); df_template.to_excel(buf_t, index=False)
    c1.download_button(label="📥 Template", data=buf_t.getvalue(), file_name=f"Template_{now_dx}.xlsx")
    
    df_db = pd.read_sql("SELECT * FROM companies", engine)
    df_db['branch_code'] = df_db['branch_code'].fillna('000').astype(str).replace(['', 'None', 'nan', '<NA>'], '000')
    df_db['biz_name'] = df_db['biz_name'].fillna('').astype(str).replace(['None', 'nan', '<NA>'], '')
    
    sort_cols = [c for c in ['client_group', 'name_en', 'branch_code', 'incorp_place'] if c in df_db.columns]
    df_db = df_db.sort_values(by=sort_cols, na_position='last')
    
    export_records = df_db.to_dict('records')
    for row in export_records:
        base_date = get_base_date(row)
        if not base_date and row.get('incorp_place') not in ['HK', '']: base_date = to_date(row.get('incorp_date'))
        incorp_year = base_date.year if base_date else None
        
        branch = str(row.get('branch_code', '000')).strip()
        is_branch = branch != '000'
        cess_date = to_date(row.get('cessation_date'))
        
        comp_rec_str = str(row.get('compliance_records', '{}'))
        try: rec_dict = json.loads(comp_rec_str)
        except: rec_dict = {}
        if not isinstance(rec_dict, dict): rec_dict = {}
        
        prev_br_by = 'Firm'
        prev_afr_fee_by = 'Firm'
        prev_es_fee_by = 'Firm'
        prev_hk_ar_fee_by = 'Firm'
        is_bvi = str(row.get('incorp_place', '')) not in ['HK', ''] and not str(row.get('is_hk_registered', 'False')).strip().lower() in ['true', 'yes', '1']
        
        for y in report_years:
            y_str = str(y)
            y_data = rec_dict.get(y_str, {})
            
            raw_br_by = str(y_data.get('fee_by', y_data.get('br_paid_by', ''))).strip()
            if raw_br_by: br_by = raw_br_by
            else: br_by = prev_br_by if prev_br_by != 'N/A' else 'Firm'
            
            raw_afr_fee_by = str(y_data.get('afr_fee_by', '')).strip()
            if raw_afr_fee_by: afr_fee_by = raw_afr_fee_by
            else: afr_fee_by = prev_afr_fee_by if prev_afr_fee_by != 'N/A' else 'Firm'
            
            raw_es_fee_by = str(y_data.get('es_fee_by', '')).strip()
            if raw_es_fee_by: es_fee_by = raw_es_fee_by
            else: es_fee_by = prev_es_fee_by if prev_es_fee_by != 'N/A' else 'Firm'
            
            raw_hk_ar_fee_by = str(y_data.get('hk_ar_fee_by', '')).strip()
            if raw_hk_ar_fee_by: hk_ar_fee_by = raw_hk_ar_fee_by
            else: hk_ar_fee_by = prev_hk_ar_fee_by if prev_hk_ar_fee_by != 'N/A' else 'Firm'
            
            if is_branch and cess_date and y >= cess_date.year:
                br_by = "N/A"
                
            prev_br_by, prev_afr_fee_by, prev_es_fee_by, prev_hk_ar_fee_by = br_by, afr_fee_by, es_fee_by, hk_ar_fee_by
            
            if incorp_year and y < incorp_year:
                row[f'{y} Fee Paid By'] = 'N/A'; row[f'{y} Fee Paid Date'] = ''
                row[f'{y} AR/AFR Fee Paid By'] = 'N/A'; row[f'{y} AR/AFR Fee Paid Date'] = ''
                row[f'{y} AR/AFR Filed Date'] = ''; row[f'{y} AR/AFR Status'] = 'N/A'
                row[f'{y} ES Fee Paid By'] = 'N/A'; row[f'{y} ES Fee Paid Date'] = ''
                row[f'{y} ES Filed Date'] = ''; row[f'{y} ES Status'] = 'N/A'
                continue
            elif incorp_year and y == incorp_year:
                br_dt_val = to_date(y_data.get('fee_date', y_data.get('br_date')))
                row[f'{y} Fee Paid By'] = br_by; row[f'{y} Fee Paid Date'] = br_dt_val.strftime('%Y/%m/%d') if br_dt_val else ('Pending' if not is_bvi else 'Exempt (1st Year)')
                row[f'{y} AR/AFR Fee Paid By'] = afr_fee_by if is_bvi else hk_ar_fee_by; row[f'{y} AR/AFR Fee Paid Date'] = 'Exempt (1st Year)' if is_bvi else 'N/A (Exempt)'
                row[f'{y} AR/AFR Filed Date'] = 'Exempt (1st Year)'; row[f'{y} AR/AFR Status'] = 'Exempt'
                row[f'{y} ES Fee Paid By'] = es_fee_by if is_bvi else 'N/A'; row[f'{y} ES Fee Paid Date'] = 'Exempt (1st Year)' if is_bvi else 'N/A'
                row[f'{y} ES Filed Date'] = 'Exempt (1st Year)' if is_bvi else 'N/A'; row[f'{y} ES Status'] = 'Exempt' if is_bvi else 'N/A'
                continue
            elif is_branch and cess_date and y >= cess_date.year:
                row[f'{y} Fee Paid By'] = 'N/A'; row[f'{y} Fee Paid Date'] = ''
                row[f'{y} AR/AFR Fee Paid By'] = 'N/A'; row[f'{y} AR/AFR Fee Paid Date'] = ''
                row[f'{y} AR/AFR Filed Date'] = ''; row[f'{y} AR/AFR Status'] = 'N/A (Branch)'
                row[f'{y} ES Fee Paid By'] = 'N/A'; row[f'{y} ES Fee Paid Date'] = ''
                row[f'{y} ES Filed Date'] = ''; row[f'{y} ES Status'] = 'N/A (Branch)'
                continue
                
            ar_dt_val = to_date(y_data.get('ar_date'))
            es_dt_val = to_date(y_data.get('es_date'))
            
            ar_cr_status = str(y_data.get('ar_cr_status', '')).strip()
            if ar_dt_val: ar_cr_status = 'Completed'
            elif not ar_cr_status or ar_cr_status == 'Exempt': ar_cr_status = 'Pending'
            
            es_status = str(y_data.get('es_status', '')).strip()
            if es_dt_val: es_status = 'Completed'
            elif not es_status or es_status == 'Exempt': es_status = 'Pending'
            
            br_d_val = to_date(y_data.get('fee_date', y_data.get('br_date')))
            afr_fee_dt_val = to_date(y_data.get('afr_fee_date'))
            hk_ar_fee_dt_val = to_date(y_data.get('hk_ar_fee_date'))
            es_fee_dt_val = to_date(y_data.get('es_fee_date'))
            
            row[f'{y} Fee Paid By'] = br_by
            row[f'{y} Fee Paid Date'] = br_d_val.strftime('%Y/%m/%d') if br_d_val else 'Pending'
            
            if is_branch:
                row[f'{y} AR/AFR Fee Paid By'] = 'N/A'; row[f'{y} AR/AFR Fee Paid Date'] = ''; row[f'{y} AR/AFR Filed Date'] = ''; row[f'{y} AR/AFR Status'] = 'N/A (Branch)'
                row[f'{y} ES Fee Paid By'] = 'N/A'; row[f'{y} ES Fee Paid Date'] = ''; row[f'{y} ES Filed Date'] = ''; row[f'{y} ES Status'] = 'N/A (Branch)'
            else:
                row[f'{y} AR/AFR Fee Paid By'] = afr_fee_by if is_bvi else hk_ar_fee_by
                row[f'{y} AR/AFR Fee Paid Date'] = afr_fee_dt_val.strftime('%Y/%m/%d') if is_bvi and afr_fee_dt_val else (hk_ar_fee_dt_val.strftime('%Y/%m/%d') if not is_bvi and hk_ar_fee_dt_val else '')
                if ar_cr_status in ['Exempt (Dormant)', 'Included in Agent Fee']: row[f'{y} AR/AFR Filed Date'] = ''
                else: row[f'{y} AR/AFR Filed Date'] = ar_dt_val.strftime('%Y/%m/%d') if ar_dt_val else 'Pending'
                row[f'{y} AR/AFR Status'] = ar_cr_status
                
                row[f'{y} ES Fee Paid By'] = es_fee_by if is_bvi else 'N/A'
                row[f'{y} ES Fee Paid Date'] = es_fee_dt_val.strftime('%Y/%m/%d') if es_fee_dt_val and is_bvi else ''
                if es_status == 'Exempt' or not is_bvi: row[f'{y} ES Filed Date'] = ''
                else: row[f'{y} ES Filed Date'] = es_dt_val.strftime('%Y/%m/%d') if es_dt_val else 'Pending'
                row[f'{y} ES Status'] = es_status if is_bvi else 'N/A'

    df_export = pd.DataFrame(export_records)
    df_export = df_export.reindex(columns=ordered_cols)
    
    for col in ["incorp_date", "hk_incorp_date", "br_ref_date", "ar_ref_date", "cessation_date", "nd2a_eff_date", "nd2a_file_date", "nd4_eff_date", "nd4_file_date", "nn6_eff_date", "nn6_file_date", "dissolution_date"]:
        if col in df_export.columns: df_export[col] = pd.to_datetime(df_export[col], errors='coerce').dt.strftime('%Y/%m/%d')
    
    df_export.rename(columns=EXCHANGE_COL_MAPPING, inplace=True)
    
    buf_e = io.BytesIO()
    df_export.to_excel(buf_e, index=False)
    c2.download_button(label="📦 Export All", data=buf_e.getvalue(), file_name=f"Backup_{now_dx}.xlsx", key="btn_export_all_v240")
    
    st.write("---")
    
    up = st.file_uploader("Upload XLSX to Review Changes", type=["xlsx"], key="file_uploader_v240")
    if up:
        try:
            up_df = pd.read_excel(up, engine='openpyxl', keep_default_na=False)
            up_df.rename(columns=REVERSE_EXCHANGE_MAPPING, inplace=True)
            
            existing_df = pd.read_sql("SELECT * FROM companies", engine)
            
            def clean_branch_code(v):
                v_str = str(v).strip()
                if v_str in ['', 'None', 'nan', '<NA>']: return '000'
                if v_str.endswith('.0'): v_str = v_str[:-2]
                if v_str.isdigit(): return v_str.zfill(3)
                return v_str

            def clean_br_no(v):
                v_str = str(v).strip()
                if not v_str or v_str.lower() in ['none', 'nan', '<na>']: return ''
                if v_str.endswith('.0'): v_str = v_str[:-2]
                if v_str.isdigit() and len(v_str) < 8: return v_str.zfill(8)
                return v_str

            def clean_ci_no(v):
                v_str = str(v).strip()
                if not v_str or v_str.lower() in ['none', 'nan', '<na>']: return ''
                if v_str.endswith('.0'): v_str = v_str[:-2]
                if v_str.isdigit() and len(v_str) < 7: return v_str.zfill(7)
                return v_str

            if 'branch_code' not in up_df.columns: up_df['branch_code'] = '000'
            up_df['branch_code'] = up_df['branch_code'].apply(clean_branch_code)
            existing_df['branch_code'] = existing_df['branch_code'].apply(clean_branch_code)
            if 'br_no' in up_df.columns: up_df['br_no'] = up_df['br_no'].apply(clean_br_no)
            if 'br_no' in existing_df.columns: existing_df['br_no'] = existing_df['br_no'].apply(clean_br_no)
            if 'ci_no' in up_df.columns: up_df['ci_no'] = up_df['ci_no'].apply(clean_ci_no)
            if 'ci_no' in existing_df.columns: existing_df['ci_no'] = existing_df['ci_no'].apply(clean_ci_no)
            if 'hk_ci_no' in up_df.columns: up_df['hk_ci_no'] = up_df['hk_ci_no'].apply(clean_ci_no)
            if 'hk_ci_no' in existing_df.columns: existing_df['hk_ci_no'] = existing_df['hk_ci_no'].apply(clean_ci_no)

            for col in ["incorp_date", "hk_incorp_date", "br_ref_date", "ar_ref_date", "cessation_date", "nd2a_eff_date", "nd2a_file_date", "nd4_eff_date", "nd4_file_date", "nn6_eff_date", "nn6_file_date", "dissolution_date"]:
                if col in up_df.columns: up_df[col] = pd.to_datetime(up_df[col], errors='coerce').dt.date
                if col in existing_df.columns: existing_df[col] = pd.to_datetime(existing_df[col], errors='coerce').dt.date

            validation_errors = []
            for idx, row_new in up_df.iterrows():
                excel_row = idx + 2 
                name_en = str(row_new.get('name_en', 'Unknown')).strip()
                place = str(row_new.get('incorp_place', '')).strip()
                
                missing_fields = []
                if not str(row_new.get('client_group', '')).strip(): missing_fields.append("Client Group")
                if not name_en: missing_fields.append("English Name")
                if not place: missing_fields.append("Place of Incorporation")
                
                if missing_fields:
                    validation_errors.append(f"**Row {excel_row} ({name_en})** - Missing/Invalid fields: :red[{', '.join(missing_fields)}]")

            if validation_errors:
                st.error("🛑 **Upload Failed: Please correct the Excel file and re-upload.**")
                for err in validation_errors:
                    st.markdown(f"- {err}")
            else:
                def get_anchor(r):
                    place = str(r.get('incorp_place', '')).strip()
                    name = str(r.get('name_en', '')).strip()
                    branch = clean_branch_code(r.get('branch_code', '000'))
                    return f"NAME_{name}_BRANCH_{branch}_PLACE_{place}"

                up_df['_anchor'] = up_df.apply(get_anchor, axis=1)
                existing_df['_anchor'] = existing_df.apply(get_anchor, axis=1)
                
                diff_list = []
                for _, row_new in up_df.iterrows():
                    anchor_val = row_new['_anchor']
                    en_name = row_new.get('name_en', 'Unknown')
                    branch_code = clean_branch_code(row_new.get('branch_code', '000'))
                    
                    disp_name = en_name if branch_code == '000' else f"{en_name} [Branch: {branch_code}]"
                    old_row = existing_df[existing_df['_anchor'] == anchor_val]
                    
                    if not old_row.empty:
                        old_row = old_row.iloc[0]
                        for col in TEMPLATE_COLS:
                            if col == 'compliance_records': continue
                            old_v = clean_val(old_row.get(col, ""))
                            new_v = clean_val(row_new.get(col, ""))
                            if old_v != new_v:
                                clean_col_name = EXCHANGE_COL_MAPPING.get(col, col)
                                diff_list.append({"Company": disp_name, "Field": clean_col_name, "Old Value": old_v if old_v else "N/A", "New Value": new_v if new_v else "N/A"})
                                
                        comp_rec_str = str(old_row.get('compliance_records', '{}'))
                        try: rec_dict = json.loads(comp_rec_str)
                        except: rec_dict = {}
                        
                        prev_br_by = 'Firm'
                        is_bvi = str(old_row.get('incorp_place', '')) not in ['HK', ''] and not str(old_row.get('is_hk_registered', 'False')).strip().lower() in ['true', 'yes', '1']
                        
                        for y in report_years:
                            y_str = str(y)
                            y_data = rec_dict.get(y_str, {})
                            
                            old_ar_cr = str(y_data.get('ar_cr_status', ''))
                            old_ar_dt = str(y_data.get('ar_date', ''))
                            if old_ar_dt in ['None', 'nan', '<NA>']: old_ar_dt = ''
                            
                            old_afr_fee_by = str(y_data.get('afr_fee_by', ''))
                            old_afr_fee_dt = str(y_data.get('afr_fee_date', ''))
                            if old_afr_fee_dt in ['None', 'nan', '<NA>']: old_afr_fee_dt = ''
                            
                            old_hk_ar_fee_by = str(y_data.get('hk_ar_fee_by', ''))
                            old_hk_ar_fee_dt = str(y_data.get('hk_ar_fee_date', ''))
                            if old_hk_ar_fee_dt in ['None', 'nan', '<NA>']: old_hk_ar_fee_dt = ''
                            
                            old_es_fee_by = str(y_data.get('es_fee_by', ''))
                            old_es_fee_dt = str(y_data.get('es_fee_date', ''))
                            if old_es_fee_dt in ['None', 'nan', '<NA>']: old_es_fee_dt = ''
                            
                            old_es_dt = str(y_data.get('es_date', ''))
                            if old_es_dt in ['None', 'nan', '<NA>']: old_es_dt = ''
                            
                            base_dt = get_base_date(old_row)
                            inc_yr = base_dt.year if base_dt else None
                            
                            if inc_yr and y < inc_yr: old_br_by = 'N/A'
                            else: old_br_by = y_data.get('fee_by', y_data.get('br_paid_by', prev_br_by if prev_br_by != 'N/A' else 'Firm'))
                            prev_br_by = old_br_by
                            
                            old_br_dt = str(y_data.get('fee_date', y_data.get('br_date', '')))
                            if old_br_dt in ['None', 'nan', '<NA>']: old_br_dt = ''
                            
                            new_br_by = str(row_new.get(f'{y} Fee Paid By', row_new.get(f'{y} BR Paid By', ''))).strip()
                            if new_br_by == '': new_br_by = 'Firm'
                            
                            new_ar_cr = str(row_new.get(f'{y} AR/AFR Status', row_new.get(f'{y} AR CR Status', ''))).strip()
                            if new_ar_cr not in ["Pending", "Processing", "Returned", "Completed", "Exempt", "Exempt (Dormant)", "Included in Agent Fee"]: new_ar_cr = "Pending"
                            
                            new_combo_ar_by = str(row_new.get(f'{y} AR/AFR Fee Paid By', '')).strip()
                            if new_combo_ar_by == '': new_combo_ar_by = 'N/A'
                            
                            if is_bvi:
                                new_afr_fee_by = new_combo_ar_by
                                new_hk_ar_fee_by = 'N/A'
                            else:
                                new_afr_fee_by = 'N/A'
                                new_hk_ar_fee_by = new_combo_ar_by
                            
                            new_es_fee_by = str(row_new.get(f'{y} ES Fee Paid By', '')).strip()
                            if new_es_fee_by == '': new_es_fee_by = 'N/A'
                            
                            br_date_val = row_new.get(f'{y} Fee Paid Date', row_new.get(f'{y} BR Paid Date', row_new.get(f'{y} BR Date')))
                            combo_ar_fee_dt_val = row_new.get(f'{y} AR/AFR Fee Paid Date', '')
                            ar_date_val = row_new.get(f'{y} AR/AFR Filed Date', row_new.get(f'{y} AR Filed Date', row_new.get(f'{y} AR Date')))
                            es_fee_date_val = row_new.get(f'{y} ES Fee Paid Date', '')
                            es_date_val = row_new.get(f'{y} ES Filed Date', '')
                            
                            raw_br_dt = to_date(br_date_val)
                            new_br_dt = raw_br_dt.strftime('%Y-%m-%d') if raw_br_dt else ''
                            raw_combo_fee_dt = to_date(combo_ar_fee_dt_val)
                            
                            if is_bvi:
                                new_afr_fee_dt = raw_combo_fee_dt.strftime('%Y-%m-%d') if raw_combo_fee_dt else ''
                                new_hk_ar_fee_dt = ''
                            else:
                                new_afr_fee_dt = ''
                                new_hk_ar_fee_dt = raw_combo_fee_dt.strftime('%Y-%m-%d') if raw_combo_fee_dt else ''
                            
                            raw_ar_dt = to_date(ar_date_val)
                            new_ar_dt = raw_ar_dt.strftime('%Y-%m-%d') if raw_ar_dt else ''
                            raw_es_fee_dt = to_date(es_fee_date_val)
                            new_es_fee_dt = raw_es_fee_dt.strftime('%Y-%m-%d') if raw_es_fee_dt else ''
                            raw_es_dt = to_date(es_date_val)
                            new_es_dt = raw_es_dt.strftime('%Y-%m-%d') if raw_es_dt else ''
                            
                            if old_br_by != new_br_by: diff_list.append({"Company": disp_name, "Field": f"{y} Fee Paid By", "Old Value": old_br_by, "New Value": new_br_by})
                            if old_br_dt != new_br_dt: diff_list.append({"Company": disp_name, "Field": f"{y} Fee Paid Date", "Old Value": old_br_dt.replace('-','/') if old_br_dt else '', "New Value": new_br_dt.replace('-','/') if new_br_dt else ''})
                            
                            if old_afr_fee_by != new_afr_fee_by and is_bvi: diff_list.append({"Company": disp_name, "Field": f"{y} AR/AFR Fee Paid By", "Old Value": old_afr_fee_by, "New Value": new_afr_fee_by})
                            if old_afr_fee_dt != new_afr_fee_dt and is_bvi: diff_list.append({"Company": disp_name, "Field": f"{y} AR/AFR Fee Paid Date", "Old Value": old_afr_fee_dt.replace('-','/') if old_afr_fee_dt else '', "New Value": new_afr_fee_dt.replace('-','/') if new_afr_fee_dt else ''})
                            
                            if old_hk_ar_fee_by != new_hk_ar_fee_by and not is_bvi: diff_list.append({"Company": disp_name, "Field": f"{y} AR/AFR Fee Paid By", "Old Value": old_hk_ar_fee_by, "New Value": new_hk_ar_fee_by})
                            if old_hk_ar_fee_dt != new_hk_ar_fee_dt and not is_bvi: diff_list.append({"Company": disp_name, "Field": f"{y} AR/AFR Fee Paid Date", "Old Value": old_hk_ar_fee_dt.replace('-','/') if old_hk_ar_fee_dt else '', "New Value": new_hk_ar_fee_dt.replace('-','/') if new_hk_ar_fee_dt else ''})
                            
                            if old_ar_dt != new_ar_dt: diff_list.append({"Company": disp_name, "Field": f"{y} AR/AFR Filed Date", "Old Value": old_ar_dt.replace('-','/') if old_ar_dt else '', "New Value": new_ar_dt.replace('-','/') if new_ar_dt else ''})
                            if old_ar_cr != new_ar_cr: diff_list.append({"Company": disp_name, "Field": f"{y} AR/AFR Status", "Old Value": old_ar_cr, "New Value": new_ar_cr})
                            if old_es_fee_by != new_es_fee_by: diff_list.append({"Company": disp_name, "Field": f"{y} ES Fee Paid By", "Old Value": old_es_fee_by, "New Value": new_es_fee_by})
                            if old_es_fee_dt != new_es_fee_dt: diff_list.append({"Company": disp_name, "Field": f"{y} ES Fee Paid Date", "Old Value": old_es_fee_dt.replace('-','/') if old_es_fee_dt else '', "New Value": new_es_fee_dt.replace('-','/') if new_es_fee_dt else ''})
                            if old_es_dt != new_es_dt: diff_list.append({"Company": disp_name, "Field": f"{y} ES Filed Date", "Old Value": old_es_dt.replace('-','/') if old_es_dt else '', "New Value": new_es_dt.replace('-','/') if new_es_dt else ''})
                            
                    else:
                        diff_list.append({"Company": disp_name, "Field": "NEW RECORD", "Old Value": "N/A", "New Value": "Will be added"})

                if diff_list or True: 
                    st.subheader("🔍 Review Changes")
                    if diff_list: st.table(pd.DataFrame(diff_list))
                    else: st.info("No changes detected in the file. Click Sync to proceed anyway.")
                    
                    if st.button("🚀 Confirm & Apply Changes", key="btn_final_sync_v240"):
                        new_comp_records = []
                        for idx, row_new in up_df.iterrows():
                            anchor_val = row_new['_anchor']
                            old_row_df = existing_df[existing_df['_anchor'] == anchor_val]
                            try: old_comp_dict = json.loads(old_row_df.iloc[0].get('compliance_records', '{}')) if not old_row_df.empty else {}
                            except: old_comp_dict = {}
                            if not isinstance(old_comp_dict, dict): old_comp_dict = {}
                            
                            base_dt = get_base_date(row_new)
                            inc_yr = base_dt.year if base_dt else None
                            is_bvi = str(row_new.get('incorp_place', '')) not in ['HK', ''] and not str(row_new.get('is_hk_registered', 'False')).strip().lower() in ['true', 'yes', '1']
                            
                            comp_dict = {}
                            prev_br_by = 'Firm'
                            
                            for y in active_years:
                                y_str = str(y)
                                old_y_data = old_comp_dict.get(y_str, {})
                                inv_st_pres = str(old_y_data.get('inv_status', '⏳ Pending'))
                                inv_no_pres = str(old_y_data.get('inv_no', ''))
                                hk_inv_st_pres = str(old_y_data.get('hk_inv_status', '⏳ Pending'))
                                hk_inv_no_pres = str(old_y_data.get('hk_inv_no', ''))
                                es_inv_st_pres = str(old_y_data.get('es_inv_status', '⏳ Pending'))
                                es_inv_no_pres = str(old_y_data.get('es_inv_no', ''))
                                
                                raw_br_by = str(row_new.get(f'{y} Fee Paid By', row_new.get(f'{y} BR Paid By', ''))).strip()
                                
                                if inc_yr and y < inc_yr: br_by = 'N/A'
                                elif inc_yr and y == inc_yr: br_by = raw_br_by if raw_br_by else 'Firm'
                                else: br_by = raw_br_by if raw_br_by else (prev_br_by if prev_br_by != 'N/A' else 'Firm')
                                prev_br_by = br_by
                                
                                new_ar_cr = str(row_new.get(f'{y} AR/AFR Status', row_new.get(f'{y} AR CR Status', ''))).strip()
                                if new_ar_cr not in ["Pending", "Processing", "Returned", "Completed", "Exempt", "Exempt (Dormant)", "Included in Agent Fee"]: new_ar_cr = "Pending"
                                
                                combo_ar_by = str(row_new.get(f'{y} AR/AFR Fee Paid By', '')).strip()
                                if combo_ar_by == '': combo_ar_by = 'N/A'
                                
                                if is_bvi:
                                    afr_fee_by = combo_ar_by
                                    hk_ar_fee_by = 'N/A'
                                else:
                                    afr_fee_by = 'N/A'
                                    hk_ar_fee_by = combo_ar_by
                                
                                es_fee_by = str(row_new.get(f'{y} ES Fee Paid By', '')).strip()
                                if es_fee_by == '': es_fee_by = 'N/A'
                                
                                new_es_st = str(row_new.get(f'{y} ES Status', '')).strip()
                                if new_es_st not in ["Pending", "Completed", "Exempt"]: new_es_st = "Pending"
                                
                                br_date_val = row_new.get(f'{y} Fee Paid Date', row_new.get(f'{y} BR Paid Date', row_new.get(f'{y} BR Date')))
                                combo_f_dt_val = row_new.get(f'{y} AR/AFR Fee Paid Date', '')
                                ar_date_val = row_new.get(f'{y} AR/AFR Filed Date', row_new.get(f'{y} AR Filed Date', row_new.get(f'{y} AR Date')))
                                es_fee_date_val = row_new.get(f'{y} ES Fee Paid Date', '')
                                es_date_val = row_new.get(f'{y} ES Filed Date', '')
                                
                                raw_br = to_date(br_date_val)
                                raw_combo_f = to_date(combo_f_dt_val)
                                raw_ar = to_date(ar_date_val)
                                raw_es_fee = to_date(es_fee_date_val)
                                raw_es = to_date(es_date_val)
                                
                                if is_bvi:
                                    raw_afr_fee = raw_combo_f
                                    raw_hk_ar_fee = None
                                else:
                                    raw_afr_fee = None
                                    raw_hk_ar_fee = raw_combo_f
                                
                                if inc_yr and y < inc_yr:
                                    br_by, afr_fee_by, es_fee_by, hk_ar_fee_by = 'N/A', 'N/A', 'N/A', 'N/A'
                                    raw_br, raw_afr_fee, raw_ar, raw_es_fee, raw_es, raw_hk_ar_fee = None, None, None, None, None, None
                                    new_ar_cr, new_es_st = 'N/A', 'N/A'
                                elif inc_yr and y == inc_yr:
                                    raw_ar, raw_es = None, None
                                    new_ar_cr, new_es_st = 'Exempt', 'Exempt'
                                    
                                if br_by == 'N/A': raw_br = None
                                if afr_fee_by == 'N/A': raw_afr_fee = None
                                if hk_ar_fee_by == 'N/A': raw_hk_ar_fee = None
                                if es_fee_by == 'N/A': raw_es_fee = None
                                if new_ar_cr in ['Exempt (Dormant)', 'Included in Agent Fee']: raw_ar = None
                                
                                if raw_ar: new_ar_cr = 'Completed'
                                elif new_ar_cr not in ['Exempt', 'Exempt (Dormant)', 'Included in Agent Fee', 'Processing', 'Returned']: new_ar_cr = 'Pending'
                                
                                if raw_es: new_es_st = 'Completed'
                                elif new_es_st != 'Exempt': new_es_st = 'Pending'
                                    
                                comp_dict[y_str] = {
                                    "br_paid_by": br_by,
                                    "br_date": raw_br.strftime('%Y-%m-%d') if raw_br else None,
                                    "afr_fee_by": afr_fee_by,
                                    "afr_fee_date": raw_afr_fee.strftime('%Y-%m-%d') if raw_afr_fee else None,
                                    "hk_ar_fee_by": hk_ar_fee_by,
                                    "hk_ar_fee_date": raw_hk_ar_fee.strftime('%Y-%m-%d') if raw_hk_ar_fee else None,
                                    "ar_date": raw_ar.strftime('%Y-%m-%d') if raw_ar else None,
                                    "ar_cr_status": new_ar_cr,
                                    "es_fee_by": es_fee_by,
                                    "es_fee_date": raw_es_fee.strftime('%Y-%m-%d') if raw_es_fee else None,
                                    "es_date": raw_es.strftime('%Y-%m-%d') if raw_es else None,
                                    "es_status": new_es_st,
                                    "inv_status": inv_st_pres,
                                    "inv_no": inv_no_pres,
                                    "hk_inv_status": hk_inv_st_pres,
                                    "hk_inv_no": hk_inv_no_pres,
                                    "es_inv_status": es_inv_st_pres,
                                    "es_inv_no": es_inv_no_pres,
                                    "hk_agent_dl": old_y_data.get('hk_agent_dl', ''),
                                    "agent_dl": old_y_data.get('agent_dl', ''),
                                    "es_agent_dl": old_y_data.get('es_agent_dl', '')
                                }
                            new_comp_records.append(json.dumps(comp_dict))
                            
                        up_df['compliance_records'] = new_comp_records
                        up_df['branch_code'] = up_df['branch_code'].apply(clean_branch_code)
                        
                        cols_to_drop = []
                        for y in report_years: cols_to_drop.extend([f"{y} Fee Paid By", f"{y} Fee Paid Date", f"{y} AR/AFR Fee Paid By", f"{y} AR/AFR Fee Paid Date", f"{y} AR/AFR Filed Date", f"{y} AR/AFR Status", f"{y} ES Fee Paid By", f"{y} ES Fee Paid Date", f"{y} ES Filed Date", f"{y} BR Paid By", f"{y} BR Paid Date", f"{y} BR Date", f"{y} AR Filed Date", f"{y} AR Date", f"{y} AR CR Status", f"{y} ES Status"])
                        up_df = up_df.drop(columns=cols_to_drop, errors='ignore')
                        combined_df = pd.concat([existing_df, up_df], ignore_index=True).drop_duplicates(subset=['_anchor'], keep='last')
                        combined_df = combined_df.drop(columns=['_anchor'], errors='ignore')
                            
                        safe_to_sql(combined_df, 'companies', engine, if_exists='replace')
                        st.success("✅ Sync Completed!")
                        st.balloons()
                        st.rerun()
        except Exception as e: st.error(f"Error: {e}")
