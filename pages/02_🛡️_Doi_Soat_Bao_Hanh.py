import streamlit as st
import pandas as pd
import numpy as np
import io
import re
import hashlib
from streamlit_gsheets import GSheetsConnection

st.set_page_config(
    page_title="Kiểm Soát Quyết Toán Bảo Hành (VinFast)",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==============================================================================
# CUSTOM CSS - TRÀN VIỀN 100% & HIỂN THỊ ĐẦY ĐỦ THANH CÔNG CỤ BẢNG
# ==============================================================================
st.markdown("""
<style>
    [data-testid="stAppViewContainer"] {
        background-color: #F8FAFC;
    }
    [data-testid="stHeader"] {
        background-color: rgba(248, 250, 252, 0.85);
        backdrop-filter: blur(8px);
    }
    [data-testid="stSidebar"] {
        background-color: #FFFFFF;
        border-right: 1px solid #E2E8F0;
    }
    .block-container {
        padding-top: 1.2rem !important;
        padding-bottom: 2.5rem !important;
        max-width: 100% !important;
        padding-left: 1.6rem !important;
        padding-right: 1.6rem !important;
    }

    /* Hero Header */
    .hero-card {
        background: linear-gradient(135deg, #0F172A 0%, #1E3A8A 100%);
        border-radius: 14px;
        padding: 18px 24px;
        color: #FFFFFF;
        margin-bottom: 16px;
        box-shadow: 0 4px 14px rgba(15, 23, 42, 0.08);
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 12px;
    }
    .hero-title {
        font-size: 1.4rem;
        font-weight: 700;
        margin: 0;
        letter-spacing: -0.02em;
        color: #FFFFFF;
    }
    .hero-sub {
        font-size: 0.86rem;
        color: #CBD5E1;
        margin-top: 4px;
    }
    .hero-badge {
        background: rgba(255, 255, 255, 0.12);
        border: 1px solid rgba(255, 255, 255, 0.22);
        padding: 6px 14px;
        border-radius: 999px;
        font-size: 0.8rem;
        font-weight: 600;
        color: #E2E8F0;
        display: inline-flex;
        align-items: center;
        gap: 6px;
    }
    .dot-online {
        width: 8px;
        height: 8px;
        background-color: #34D399;
        border-radius: 50%;
        display: inline-block;
        box-shadow: 0 0 0 3px rgba(52, 211, 153, 0.25);
    }

    .filter-title {
        font-size: 0.78rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        color: #64748B;
        margin-bottom: 6px;
    }

    [data-baseweb="tag"] {
        background-color: #EFF6FF !important;
        border: 1px solid #BFDBFE !important;
        color: #1E3A8A !important;
        border-radius: 6px !important;
        font-weight: 500 !important;
    }
    [data-baseweb="tag"] span[role="presentation"] svg {
        fill: #3B82F6 !important;
    }

    /* KPI Cards */
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 14px 16px;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
        transition: transform 0.15s ease, box-shadow 0.15s ease;
        position: relative;
        overflow: hidden;
        height: 100%;
    }
    .kpi-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 16px rgba(15, 23, 42, 0.07);
    }
    .kpi-accent {
        position: absolute;
        top: 0; left: 0; right: 0;
        height: 3.5px;
    }
    .kpi-top {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 6px;
    }
    .kpi-label {
        font-size: 0.82rem;
        font-weight: 600;
        color: #475569;
    }
    .kpi-pill {
        font-size: 0.72rem;
        font-weight: 600;
        padding: 2px 8px;
        border-radius: 999px;
    }
    .kpi-value {
        font-size: 1.65rem;
        font-weight: 800;
        color: #0F172A;
        line-height: 1.2;
        letter-spacing: -0.02em;
    }
    .kpi-money {
        font-size: 0.82rem;
        font-weight: 600;
        color: #334155;
        margin-top: 6px;
        padding-top: 6px;
        border-top: 1px dashed #E2E8F0;
        display: flex;
        justify-content: space-between;
    }

    /* Progress Bar */
    .progress-box {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 12px 16px;
        margin-top: 12px;
        margin-bottom: 14px;
    }
    .progress-header {
        display: flex;
        justify-content: space-between;
        font-size: 0.8rem;
        font-weight: 600;
        color: #334155;
        margin-bottom: 8px;
        flex-wrap: wrap;
        gap: 8px;
    }
    .progress-track {
        width: 100%;
        height: 10px;
        background: #F1F5F9;
        border-radius: 999px;
        overflow: hidden;
        display: flex;
    }

    /* Tabs */
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        background-color: #FFFFFF;
        padding: 6px 8px;
        border-radius: 10px;
        border: 1px solid #E2E8F0;
        margin-bottom: 12px;
        flex-wrap: wrap;
    }
    .stTabs [data-baseweb="tab"] {
        height: 38px;
        border-radius: 8px;
        padding: 0 12px;
        font-size: 0.84rem;
        font-weight: 600;
        color: #475569;
        background-color: transparent;
        border: none;
    }
    .stTabs [data-baseweb="tab"]:hover {
        background-color: #F1F5F9;
        color: #0F172A;
    }
    .stTabs [aria-selected="true"] {
        background-color: #EFF6FF !important;
        color: #1D4ED8 !important;
    }
    .stTabs [data-baseweb="tab-highlight"] {
        display: none;
    }

    [data-testid="stDataFrame"] {
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        background: #FFFFFF;
    }

    [data-testid="stElementToolbar"] {
        opacity: 1 !important;
        visibility: visible !important;
        display: flex !important;
    }

    [data-testid="stSidebar"] [data-testid="stFileUploader"] section {
        padding: 8px 10px;
        background-color: #F8FAFC;
        border: 1px dashed #CBD5E1;
    }
</style>
""", unsafe_allow_html=True)

conn = st.connection("gsheets", type=GSheetsConnection)

# ==============================================================================
# CÁC NHÓM TRẠNG THÁI DUYỆT CỐ ĐỊNH
# ==============================================================================
TT_CHUA_UP = "Chưa up đề xuất bảo hành"
TT_CHUA_DUYET = "Chưa duyệt"
TT_TRA_LAI = "Trả lại cấp 1/2/3"
TT_DA_DUYET = "Đã phê duyệt"
TT_BO_QUA = "Bỏ qua / Từ chối"

DANH_SACH_TRANG_THAI_CO_DINH = [
    TT_CHUA_UP,
    TT_CHUA_DUYET,
    TT_TRA_LAI,
    TT_DA_DUYET,
    TT_BO_QUA
]

# ==============================================================================
# CÁC HÀM XỬ LÝ DỮ LIỆU & CHUẨN HÓA
# ==============================================================================
def doc_file_linh_hoat(file_obj):
    if file_obj is None:
        return pd.DataFrame()
    file_name = file_obj.name.lower()
    raw_bytes = file_obj.getvalue()

    if file_name.endswith(('.xlsx', '.xls')):
        try:
            return pd.read_excel(io.BytesIO(raw_bytes), dtype=str)
        except Exception:
            pass

    encodings = ['utf-8-sig', 'utf-8', 'utf-16', 'utf-16le', 'utf-16be', 'cp1252', 'latin1']
    for enc in encodings:
        try:
            df = pd.read_csv(io.BytesIO(raw_bytes), encoding=enc, sep=None, engine='python', dtype=str)
            if df is not None and not df.empty:
                return df
        except Exception:
            try:
                df = pd.read_csv(io.BytesIO(raw_bytes), encoding=enc, low_memory=False, dtype=str)
                if df is not None and not df.empty:
                    return df
            except Exception:
                continue

    try:
        return pd.read_excel(io.BytesIO(raw_bytes), dtype=str)
    except Exception as e:
        raise ValueError(f"Không thể đọc được định dạng tệp '{file_obj.name}'. Chi tiết: {e}")

def norm_lsc_key(val):
    if pd.isna(val) or val is None:
        return ""
    s = str(val).split('(')[0].strip().upper()
    return re.sub(r'[^A-Z0-9]', '', s)

def clean_text_strict(v):
    if pd.isna(v) or v is None:
        return ""
    s = str(v).strip()
    if s.lower() in ['', 'nan', 'none', 'nat']:
        return ""
    if s.endswith('.0') and s[:-2].isdigit():
        s = s[:-2]
    return s

def clean_num_bh(val, is_sl=False):
    if pd.isna(val) or val is None:
        return 0.0
    if isinstance(val, (int, float, np.integer, np.floating)):
        if np.isnan(val) or np.isinf(val):
            return 0.0
        return float(val)

    s = str(val).replace('đ', '').replace('₫', '').replace(' ', '').strip()
    if not s or s.lower() in ['nan', 'none', 'nat', '-']:
        return 0.0
    if re.match(r'^\d+(\.\d+)?[eE][+-]?\d+$', s):
        return 0.0

    if '.' in s and ',' in s:
        if s.rfind(',') > s.rfind('.'):
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '')
    elif '.' in s:
        parts = s.split('.')
        if len(parts) > 2 and all(len(p) == 3 for p in parts[1:]):
            s = ''.join(parts)
        elif not is_sl and len(parts) == 2 and len(parts[1]) == 3 and parts[0].isdigit():
            s = ''.join(parts)
    elif ',' in s:
        parts = s.split(',')
        if len(parts) > 2 and all(len(p) == 3 for p in parts[1:]):
            s = ''.join(parts)
        elif not is_sl and len(parts) == 2 and len(parts[1]) == 3 and parts[0].isdigit():
            s = ''.join(parts)
        else:
            s = s.replace(',', '.')

    try:
        num = float(s)
        return 0.0 if (np.isnan(num) or np.isinf(num)) else num
    except Exception:
        return 0.0

def is_datetime_like_sl(s):
    return bool(re.search(r'(1899|1900|1970)|\d{1,2}/\d{1,2}/\d{2,4}|T\d{2}:\d{2}', s))

def lam_sach_cot_sl_gsheet(series_s):
    def _one(v):
        if pd.isna(v) or v is None:
            return 0.0
        s = str(v).strip()
        if not s or is_datetime_like_sl(s):
            return 0.0
        return clean_num_bh(s, is_sl=True)
    return series_s.apply(_one)

def format_sl_gio(val):
    if pd.isna(val) or val is None:
        return "0"
    s = str(val).strip()
    if not s or s.lower() in ['nan', 'none', 'nat', '-'] or is_datetime_like_sl(s):
        return "0"
    num = clean_num_bh(s, is_sl=True)
    if num == 0 and not re.match(r'^0([.,]0+)?$', s):
        return "0"
    if float(num).is_integer():
        return f"{int(num)}"
    return f"{num:.2f}".rstrip('0').rstrip('.')

def format_sl_co_don_vi(val, loai_sp=""):
    sl_txt = format_sl_gio(val)
    loai_l = str(loai_sp or "").lower()
    if "công" in loai_l or "labor" in loai_l:
        return f"{sl_txt} giờ"
    return f"{sl_txt} SL"

def format_vnd(val):
    try:
        return f"{int(round(float(val))):,} đ"
    except Exception:
        return "0 đ"

def chuan_hoa_ky_thang(val):
    if pd.isna(val) or val is None:
        return ""
    s = str(val).strip()
    if not s or s.lower() in ['nan', 'none', 'nat']:
        return ""
    def _repl(m):
        mm = int(m.group(1))
        yy = m.group(2)
        if len(yy) == 4:
            yy = yy[-2:]
        return f"Tháng {mm:02d}/{yy}"
    res = re.sub(r'[Tt]háng\s*(\d{1,2})\s*/\s*(\d{2,4})', _repl, s)
    parts = [p.strip() for p in res.split('|') if p.strip()]
    return " | ".join(dict.fromkeys(parts))

def trich_xuat_ma_wcs(text_val):
    if pd.isna(text_val) or text_val is None:
        return []
    matches = re.findall(r'[A-Z0-9]+-WCS-\d{2}-\d{2}-\d{4}', str(text_val).upper())
    return list(dict.fromkeys(matches))

def la_dong_khong_claim(r):
    nhan = str(r.get('Nhãn Trạng Thái', '') or '').lower()
    tt_dx = str(r.get('Trạng thái', '') or '').lower()
    if any(k in nhan for k in ['không claim', 'từ chối', 'không duyệt', 'bỏ qua', 'chưa up']):
        return True
    if any(k in tt_dx for k in ['không claim', 'từ chối', 'không duyệt', 'bỏ qua', 'huỷ', 'hủy']):
        return True
    return False

def ap_dung_wcs_len_df(df_base, up_wcs):
    if df_base is None or df_base.empty or up_wcs is None:
        return df_base
    if up_wcs.name.lower().endswith(('.xlsx', '.xls')):
        xls_w = pd.ExcelFile(io.BytesIO(up_wcs.getvalue()))
        sheet_w_target = 'Chi tiết_Đối soát' if 'Chi tiết_Đối soát' in xls_w.sheet_names else xls_w.sheet_names[0]
        df_wcs_raw = pd.read_excel(xls_w, sheet_name=sheet_w_target, dtype=str)
    else:
        df_wcs_raw = doc_file_linh_hoat(up_wcs)
    if df_wcs_raw is None or df_wcs_raw.empty:
        return df_base

    df_wcs_raw.columns = [str(c).strip() for c in df_wcs_raw.columns]
    col_wcs_wo = next((c for c in df_wcs_raw.columns if c.upper() == 'WO' or 'lệnh' in c.lower()), 'WO')
    col_wcs_mat = next((c for c in df_wcs_raw.columns if 'material1' in c.lower() or 'mã vật tư' in c.lower() or 'mã sản phẩm' in c.lower()), 'Material1')
    col_wcs_sl = next((c for c in df_wcs_raw.columns if c.upper() == 'SL' or 'số lượng' in c.lower()), 'SL')
    col_wcs_amt = next((c for c in df_wcs_raw.columns if c.lower() == 'amount' or 'amount' in c.lower() or 'tiền' in c.lower()), 'Amount')
    col_wcs_bk = next((c for c in df_wcs_raw.columns if 'số bảng kê' in c.lower() or 'mã đl' in c.lower() or 'wcs' in c.lower()), 'Mã ĐL & Số bảng kê')

    df_wcs_raw['lsc_norm'] = df_wcs_raw[col_wcs_wo].apply(norm_lsc_key)
    df_wcs_raw['mavt_norm'] = df_wcs_raw[col_wcs_mat].apply(norm_lsc_key)
    df_wcs_raw['SL_WCS_NEW'] = lam_sach_cot_sl_gsheet(df_wcs_raw[col_wcs_sl]) if col_wcs_sl in df_wcs_raw.columns else 0.0
    df_wcs_raw['Tien_WCS_NEW'] = df_wcs_raw[col_wcs_amt].apply(clean_num_bh) if col_wcs_amt in df_wcs_raw.columns else 0.0

    wcs_codes_by_pair, wcs_codes_by_wo, wcs_sl_by_pair, wcs_amt_by_pair = {}, {}, {}, {}
    for _, r in df_wcs_raw.iterrows():
        wo_k, mat_k = r['lsc_norm'], r['mavt_norm']
        if not wo_k:
            continue
        codes = trich_xuat_ma_wcs(r.get(col_wcs_bk, ''))
        if codes:
            b_wo = wcs_codes_by_wo.setdefault(wo_k, [])
            for c in codes:
                if c not in b_wo:
                    b_wo.append(c)
        if mat_k:
            pair = (wo_k, mat_k)
            wcs_sl_by_pair[pair] = wcs_sl_by_pair.get(pair, 0.0) + clean_num_bh(r.get('SL_WCS_NEW', 0.0), is_sl=True)
            wcs_amt_by_pair[pair] = wcs_amt_by_pair.get(pair, 0.0) + clean_num_bh(r.get('Tien_WCS_NEW', 0.0))
            if codes:
                b_p = wcs_codes_by_pair.setdefault(pair, [])
                for c in codes:
                    if c not in b_p:
                        b_p.append(c)

    df_out = df_base.copy()
    col_lsc = next((c for c in df_out.columns if 'lệnh sửa chữa' in c.lower()), 'Lệnh sửa chữa')
    col_mavt = next((c for c in df_out.columns if 'mã sản phẩm' in c.lower() or 'mã vật tư' in c.lower()), 'Mã sản phẩm')
    df_out['lsc_norm'] = df_out[col_lsc].apply(norm_lsc_key)
    df_out['mavt_norm'] = df_out[col_mavt].apply(norm_lsc_key)
    if 'SL_WCS' not in df_out.columns:
        df_out['SL_WCS'] = 0.0
    if 'Tien_WCS' not in df_out.columns:
        df_out['Tien_WCS'] = 0.0
    if 'WCS Số Kỳ Cụ Thể' not in df_out.columns:
        df_out['WCS Số Kỳ Cụ Thể'] = ''

    wo_total_map, wo_matched_map = {}, {}
    for wo_k, grp in df_out.groupby('lsc_norm', sort=False):
        active_grp = grp[~grp.apply(la_dong_khong_claim, axis=1)]
        target_grp = active_grp if not active_grp.empty else grp
        pairs = [(wo_k, v) for v in target_grp['mavt_norm'] if v]
        wo_total_map[wo_k] = len(pairs)
        wo_matched_map[wo_k] = sum(1 for p in pairs if p in wcs_amt_by_pair or p in wcs_codes_by_pair)

    for idx, r in df_out.iterrows():
        if la_dong_khong_claim(r):
            df_out.at[idx, 'WCS Số Kỳ Cụ Thể'] = ''
            continue
        wo_k, mat_k = r['lsc_norm'], r['mavt_norm']
        pair = (wo_k, mat_k)
        codes_cu = []
        for c in trich_xuat_ma_wcs(r.get('WCS Số Kỳ Cụ Thể', '')):
            if c not in codes_cu:
                codes_cu.append(c)
        for c in wcs_codes_by_pair.get(pair, wcs_codes_by_wo.get(wo_k, [])):
            if c not in codes_cu:
                codes_cu.append(c)
        if pair in wcs_amt_by_pair or pair in wcs_codes_by_pair:
            df_out.at[idx, 'SL_WCS'] = wcs_sl_by_pair.get(pair, clean_num_bh(r.get('SL_WCS', 0.0), is_sl=True))
            df_out.at[idx, 'Tien_WCS'] = wcs_amt_by_pair.get(pair, clean_num_bh(r.get('Tien_WCS', 0.0)))
            cur_nhan = str(r.get('Nhãn Trạng Thái', '')).lower()
            if 'bỏ qua' not in cur_nhan and 'không claim' not in cur_nhan:
                df_out.at[idx, 'Nhãn Trạng Thái'] = 'ĐÃ DUYỆT (Chốt Bảng Kê WCS)'
        tot_m, ok_m = wo_total_map.get(wo_k, 0), wo_matched_map.get(wo_k, 0)
        if codes_cu:
            chain = ' + '.join(codes_cu)
            df_out.at[idx, 'WCS Số Kỳ Cụ Thể'] = f"{chain} ({ok_m}/{tot_m} mục)" if (tot_m > 0 and ok_m < tot_m) else chain
    return df_out
    with st.sidebar:
    st.markdown("### 📥 Nạp Tệp Đối Soát")
    up_bh_ct = st.file_uploader("2. Chi Tiết Lệnh DMS *(Bắt buộc)*", type=['csv', 'xlsx', 'xls'], key="bh_up_ct")
    up_bh_dx = st.file_uploader("3. Cổng Đề Xuất BH *(Bắt buộc)*", type=['csv', 'xlsx', 'xls'], key="bh_up_dx")
    up_bh_wcs = st.file_uploader("4. Bảng Kê Nhà Máy Duyệt (WCS)", type=['xlsx', 'xls', 'csv'], key="bh_up_wcs")
    with st.expander("➕ Tệp tùy chọn (Database Tổng)", expanded=False):
        up_bh_db = st.file_uploader("1. Database Tổng", type=['csv', 'xlsx', 'xls'], key="bh_up_db")
    if up_bh_wcs is not None and "gsheet_bh_cache_df" in st.session_state and not st.session_state["gsheet_bh_cache_df"].empty:
        if st.button("☁️ Lưu kết quả WCS lên Sheets", use_container_width=True):
            conn.update(worksheet="ChiTiet_BaoHanh", data=st.session_state["gsheet_bh_cache_df"])
            st.success("✅ Đã lưu WCS lên ChiTiet_BaoHanh!")
    st.divider()
    if st.button("🔄 Làm mới dữ liệu từ Google Sheets", use_container_width=True):
        st.cache_data.clear()
        st.session_state.pop("gsheet_bh_cache_df", None)
        st.session_state.pop("last_wcs_only_sig", None)
        st.rerun()

df_bh_active = None
if "gsheet_bh_cache_df" in st.session_state and not st.session_state["gsheet_bh_cache_df"].empty:
    df_bh_active = st.session_state["gsheet_bh_cache_df"].copy()
else:
    try:
        df_bh_active = conn.read(worksheet="ChiTiet_BaoHanh", ttl=60)
        if df_bh_active is not None and not df_bh_active.empty:
            df_bh_active.columns = [str(c).strip() for c in df_bh_active.columns]
            st.session_state["gsheet_bh_cache_df"] = df_bh_active.copy()
    except Exception:
        df_bh_active = pd.DataFrame()

if up_bh_wcs is not None and df_bh_active is not None and not df_bh_active.empty:
    wcs_sig = f"{up_bh_wcs.name}_{up_bh_wcs.size}"
    if st.session_state.get("last_wcs_only_sig") != wcs_sig:
        df_bh_active = ap_dung_wcs_len_df(df_bh_active, up_bh_wcs)
        st.session_state["gsheet_bh_cache_df"] = df_bh_active.copy()
        st.session_state["last_wcs_only_sig"] = wcs_sig
        st.toast(f"✅ Đã áp dụng {up_bh_wcs.name}", icon="🛡️")

if df_bh_active is not None and not df_bh_active.empty:
    col_b_ct_lsc = next((c for c in df_bh_active.columns if 'lệnh sửa chữa' in c.lower()), 'Lệnh sửa chữa')
    col_b_ct_mavt = next((c for c in df_bh_active.columns if 'mã sản phẩm' in c.lower() or 'mã vật tư' in c.lower()), 'Mã sản phẩm')
    col_b_mota = next((c for c in df_bh_active.columns if 'mô tả sản phẩm' in c.lower()), 'Mô tả sản phẩm')
    col_b_ct_loai = next((c for c in df_bh_active.columns if 'loại sản phẩm' in c.lower()), 'Loại sản phẩm')
    df_bh_m = df_bh_active.copy()
    df_bh_m['lsc_norm'] = df_bh_m[col_b_ct_lsc].apply(norm_lsc_key)
    df_bh_m['mavt_norm'] = df_bh_m[col_b_ct_mavt].apply(norm_lsc_key)
    df_bh_m['SL_DMS'] = lam_sach_cot_sl_gsheet(df_bh_m.get('SL_DMS', pd.Series(0, index=df_bh_m.index)))
    df_bh_m['SL_WCS'] = lam_sach_cot_sl_gsheet(df_bh_m.get('SL_WCS', pd.Series(0, index=df_bh_m.index)))
    st.dataframe(df_bh_m, use_container_width=True, hide_index=True, height=620)
else:
    st.info("👈 Chưa có dữ liệu trên `ChiTiet_BaoHanh`. Hãy mở Sidebar bên trái để nạp tệp.")
