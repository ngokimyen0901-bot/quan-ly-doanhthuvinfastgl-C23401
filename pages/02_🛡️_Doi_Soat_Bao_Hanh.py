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

if up_bh_wcs is not None and df_bh_active is not None and not df_bh_active.empty:
    wcs_sig = f"{up_bh_wcs.name}_{up_bh_wcs.size}"
    if st.session_state.get("last_wcs_only_sig") != wcs_sig:
        try:
            with st.spinner(f"⏳ Đang đối soát độc lập bảng kê {up_bh_wcs.name}..."):
                df_bh_active = ap_dung_wcs_len_df(df_bh_active, up_bh_wcs)
                st.session_state["gsheet_bh_cache_df"] = df_bh_active.copy()
                st.session_state["last_wcs_only_sig"] = wcs_sig
                st.toast(f"✅ Đã áp dụng {up_bh_wcs.name} (nối lũy kế WCS & đếm mục/WO).", icon="🛡️")
        except Exception as e_wcs_only:
            st.warning(f"⚠️ Lỗi khi áp dụng WCS độc lập: {e_wcs_only}")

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
    """Ép chuỗi sạch cho Biển số / Số HĐ / Ngày HĐ (chống .0, scientific notation, nan)."""
    if pd.isna(v) or v is None:
        return ""
    s = str(v).strip()
    if s.lower() in ['', 'nan', 'none', 'nat']:
        return ""
    if s.endswith('.0') and s[:-2].isdigit():
        s = s[:-2]
    return s

def clean_num_bh(val, is_sl=False):
    """Hàm ép số an toàn: phân biệt rõ dấu phẩy/chấm thập phân vs phân cách nghìn."""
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
    """Chỉ định dạng số lượng / giờ công (KHÔNG bao giờ gọi pd.to_datetime)."""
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

def lay_khoang_ngay_ky_phe_duyet(wcs_ky_str):
    if pd.isna(wcs_ky_str) or not str(wcs_ky_str).strip():
        return ""
    s = str(wcs_ky_str).strip()
    if s.lower() in ['chưa duyệt', 'nan', 'none', 'nat']:
        return ""

    matches = re.findall(r'[Tt]háng\s*(\d{1,2})\s*/\s*(\d{2,4})', s)
    if not matches:
        return ""

    khoang_ngay_list = []
    seen = set()
    for mm_str, yy_str in matches:
        thang = int(mm_str)
        nam = int(yy_str)
        if nam < 100:
            nam += 2000
        if (nam, thang) in seen:
            continue
        seen.add((nam, thang))

        if thang == 1:
            thang_truoc, nam_truoc = 12, nam - 1
        else:
            thang_truoc, nam_truoc = thang - 1, nam

        ngay_bd = "29/08/2026" if (nam == 2026 and thang == 9) else f"23/{thang_truoc:02d}/{nam_truoc}"
        ngay_kt = f"22/{thang:02d}/{nam}"
        khoang_ngay_list.append(f"{ngay_bd} – {ngay_kt}")

    return " | ".join(khoang_ngay_list)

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

def gop_wcs_khac_nhau(series_val, max_khac_nhau=3, an_khi_giong_nhau=False):
    ma_list = []
    for v in series_val:
        if pd.isna(v):
            continue
        s = chuan_hoa_ky_thang(v)
        if not s or s.lower() in ['chưa duyệt', 'nan', 'none']:
            continue
        codes = trich_xuat_ma_wcs(s)
        if codes:
            ma_list.extend(codes)
        else:
            ma_list.append(s)

    uniq = list(dict.fromkeys(ma_list))
    if not uniq:
        return ""
    if len(uniq) == 1:
        return "" if an_khi_giong_nhau else uniq[0]
    if 2 <= len(uniq) <= max_khac_nhau:
        return " | ".join(uniq)
    return " | ".join(uniq[:max_khac_nhau]) + f" (+{len(uniq) - max_khac_nhau})"

def to_excel_download(df_in):
    output = io.BytesIO()
    try:
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df_in.to_excel(writer, index=False, sheet_name='DuLieu')
        return output.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx"
    except Exception:
        return df_in.to_csv(index=False).encode('utf-8-sig'), "text/csv", ".csv"

def parse_ngay_vf_chuan(val):
    """Đọc ngày giờ chuẩn Việt Nam (dd/mm/yyyy), loại bỏ mốc 1899/1970 lỗi."""
    if pd.isna(val) or val is None:
        return pd.NaT
    if isinstance(val, (pd.Timestamp, np.datetime64)):
        dt = pd.to_datetime(val, errors='coerce')
        return pd.NaT if (pd.isna(dt) or dt.year <= 1970) else dt
    s = str(val).strip()
    if not s or s.lower() in ['nan', 'none', 'nat', 'chưa duyệt', '-']:
        return pd.NaT

    m_hm_dmy = re.match(r'^(\d{1,2}:\d{2}(?::\d{2})?)\s+(\d{1,2})/(\d{1,2})/(\d{4})$', s)
    if m_hm_dmy:
        gio, d, mo, y = m_hm_dmy.group(1), int(m_hm_dmy.group(2)), int(m_hm_dmy.group(3)), int(m_hm_dmy.group(4))
        if d <= 12 and mo > 12:
            d, mo = mo, d
        dt = pd.to_datetime(f"{y:04d}-{mo:02d}-{d:02d} {gio}", errors='coerce')
        return pd.NaT if (pd.isna(dt) or dt.year <= 1970) else dt

    m_ymd = re.match(r'^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:\s+(.*))?$', s)
    if m_ymd:
        y, mo, d = int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3))
        gio = (m_ymd.group(4) or "00:00").strip()
        dt = pd.to_datetime(f"{y:04d}-{mo:02d}-{d:02d} {gio}", errors='coerce')
        return pd.NaT if (pd.isna(dt) or dt.year <= 1970) else dt

    m_dmy = re.match(r'^(\d{1,2})[/-](\d{1,2})[/-](\d{4})(?:\s+(.*))?$', s)
    if m_dmy:
        d, mo, y = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))
        gio = (m_dmy.group(4) or "00:00").strip()
        if d <= 12 and mo > 12:
            d, mo = mo, d
        dt = pd.to_datetime(f"{y:04d}-{mo:02d}-{d:02d} {gio}", errors='coerce')
        return pd.NaT if (pd.isna(dt) or dt.year <= 1970) else dt

    dt = pd.to_datetime(s, errors='coerce', dayfirst=True)
    return pd.NaT if (pd.isna(dt) or dt.year <= 1970) else dt

def kiem_tra_sau_29082026_bh(lsc_str, ngay_str=""):
    m = re.search(r'WO-(\d{6})-', str(lsc_str).upper())
    if m:
        try:
            return int(m.group(1)) >= 260829
        except Exception:
            pass
    if pd.notna(ngay_str) and str(ngay_str).strip():
        dt = parse_ngay_vf_chuan(ngay_str)
        if pd.notna(dt):
            return dt >= pd.Timestamp("2026-08-29")
    return True

def format_ngay_gio_24h(val):
    dt = parse_ngay_vf_chuan(val)
    if pd.isna(dt):
        return ""
    return dt.strftime('%d/%m/%Y %H:%M')

def tinh_ky_quyet_toan_bh(ngay_val):
    if pd.isna(ngay_val):
        return "Chưa duyệt"
    s = str(ngay_val).strip()
    if not s or s.lower() in ['nan', 'none', 'nat', 'chưa duyệt', '-']:
        return "Chưa duyệt"

    m = re.search(r'(\d{1,2})/(\d{1,2})/(\d{4})', s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if d <= 12 and mo > 12:
            d, mo = mo, d
        dt = pd.Timestamp(year=y, month=mo, day=d)
    else:
        dt = parse_ngay_vf_chuan(s)

    if pd.isna(dt) or dt < pd.Timestamp("2026-08-29"):
        return "Chưa duyệt"

    if dt.day <= 22:
        thang, nam = dt.month, dt.year
    else:
        thang, nam = (1, dt.year + 1) if dt.month == 12 else (dt.month + 1, dt.year)

    if nam < 2026 or (nam == 2026 and thang < 9):
        thang, nam = 9, 2026
    return f"Kỳ Tháng {thang:02d}/{nam}"

def format_ngay_duyet_an_toan(ngay_val):
    dt = parse_ngay_vf_chuan(ngay_val)
    if pd.isna(dt):
        return "Chưa duyệt"
    return dt.strftime('%d/%m/%Y %H:%M')

def xoa_sach_emoji(val):
    if pd.isna(val) or val is None:
        return ""
    s = str(val)
    if s.strip().lower() in ['nan', 'none', 'nat']:
        return ""
    return re.sub(r'[🔴🔵🟢⚪⏳⌛🚨💡🛠️🧾📋🔄🔎📌🚗🚕❌⚠️✅🔻↳🗑️]', '', s).strip()

def quy_doi_trang_thai_co_dinh(nhan_raw):
    s = str(nhan_raw or "").lower()
    if any(k in s for k in ['bỏ qua', 'từ chối', 'không duyệt', 'không claim']):
        return TT_BO_QUA
    if any(k in s for k in ['trả về', 'trả lại', 'reject']):
        return TT_TRA_LAI
    if any(k in s for k in ['đã duyệt', 'đã phê duyệt', 'duyệt cổng']):
        return TT_DA_DUYET
    if any(k in s for k in ['chưa upload', 'chưa đề xuất', 'chưa tạo đề xuất', 'chưa up']):
        return TT_CHUA_UP
    if any(k in s for k in ['hủy', 'huỷ']) and 'đã duyệt' not in s:
        return TT_CHUA_UP
    return TT_CHUA_DUYET

def xep_hang_uu_tien_dxbh(tt_str):
    s = str(tt_str or "").lower()
    if 'huỷ' in s or 'hủy' in s:
        return 0
    if 'từ chối' in s or 'không duyệt' in s:
        return 1
    if 'trả về' in s or 'trả lại' in s or 'reject' in s:
        return 2
    if 'chờ' in s or 'hậu kiểm' in s:
        return 3
    if 'phê duyệt' in s or 'đã duyệt' in s:
        return 4
    return 2

def chuan_hoa_cot_text(df_in):
    if df_in is None or df_in.empty:
        return df_in
    df_out = df_in.copy()
    col_bs_raw = next((c for c in df_out.columns if 'biển số' in c.lower()), None)
    if col_bs_raw:
        df_out['Biển số'] = df_out[col_bs_raw].apply(clean_text_strict)
    col_shd_raw = next((c for c in df_out.columns if any(k in c.lower() for k in ['số hđ', 'số hd', 'số hóa đơn'])), None)
    col_nhd_raw = next((c for c in df_out.columns if any(k in c.lower() for k in ['ngày hđ', 'ngày hd', 'ngày hóa đơn'])), None)
    df_out['Số HĐ'] = df_out[col_shd_raw].apply(clean_text_strict) if col_shd_raw else ""
    df_out['Ngày HĐ'] = df_out[col_nhd_raw].apply(clean_text_strict) if col_nhd_raw else ""
    return df_out

def to_mau_trang_thai(val):
    s = str(val).lower()
    if any(k in s for k in ['bỏ qua', 'không duyệt', 'từ chối', 'không claim']):
        return 'background-color: #F1F5F9; color: #475569; font-weight: 600;'
    if any(k in s for k in ['trả về', 'trả lại', 'chưa upload', 'chưa đề xuất', 'chưa tạo đề xuất', 'chưa up']):
        return 'background-color: #FEE2E2; color: #B91C1C; font-weight: 700;'
    if any(k in s for k in ['chờ', 'hậu kiểm', 'chưa duyệt']):
        return 'background-color: #DBEAFE; color: #1D4ED8; font-weight: 600;'
    if any(k in s for k in ['đã duyệt', 'đã phê duyệt', 'duyệt cổng']):
        return 'background-color: #DCFCE7; color: #15803D; font-weight: 700;'
    return ''

def style_bac_thang(row):
    if str(row.get('Phân loại', '')) == 'Lệnh tổng':
        return ['background-color: #FEF3C7; color: #0F172A; font-weight: 700;' for _ in row]
    styles = ['background-color: #FFFFFF; color: #475569;' for _ in row]
    if 'Trạng thái' in row.index:
        idx_tt = list(row.index).index('Trạng thái')
        st_css = to_mau_trang_thai(row['Trạng thái'])
        if st_css:
            styles[idx_tt] = st_css
    return styles

def gop_cong_don_chi_tiet_bh(df_cu, df_moi, col_lsc, col_mavt, col_dx=""):
    if df_cu is None or df_cu.empty:
        return df_moi.copy()
    if df_moi is None or df_moi.empty:
        return df_cu.copy()

    df_old = chuan_hoa_cot_text(df_cu.copy())
    df_new = chuan_hoa_cot_text(df_moi.copy())
    df_old.columns = [str(c).strip() for c in df_old.columns]
    df_new.columns = [str(c).strip() for c in df_new.columns]

    def tao_khoa_cap(df_in):
        c_lsc = next((c for c in df_in.columns if 'lệnh sửa chữa' in c.lower() or c == col_lsc), None)
        c_vt = next((c for c in df_in.columns if 'mã sản phẩm' in c.lower() or 'mã vật tư' in c.lower() or c == col_mavt), None)
        c_dx = next((c for c in df_in.columns if 'số đề xuất' in c.lower() or (col_dx and c == col_dx)), None)

        k_lsc = df_in[c_lsc].apply(norm_lsc_key).astype(str) if c_lsc else pd.Series("", index=df_in.index)
        k_vt = df_in[c_vt].apply(norm_lsc_key).astype(str) if c_vt else pd.Series("", index=df_in.index)
        k_dx = df_in[c_dx].apply(norm_lsc_key).astype(str) if c_dx else pd.Series("", index=df_in.index)
        return (k_lsc + "|" + k_vt), (k_lsc + "|" + k_vt + "|" + k_dx), k_dx

    df_old['_key_pair'], df_old['_key'], df_old['_dx_norm'] = tao_khoa_cap(df_old)
    df_new['_key_pair'], df_new['_key'], df_new['_dx_norm'] = tao_khoa_cap(df_new)

    for col_giu in ['Số HĐ', 'Ngày HĐ']:
        if col_giu in df_old.columns:
            df_old_hd = df_old[df_old[col_giu].apply(clean_text_strict) != ''].copy()
            map_giu_full = df_old_hd.drop_duplicates(subset=['_key'], keep='last').set_index('_key')[col_giu].apply(clean_text_strict).to_dict()
            map_giu_pair = df_old_hd.drop_duplicates(subset=['_key_pair'], keep='last').set_index('_key_pair')[col_giu].apply(clean_text_strict).to_dict()
            if col_giu not in df_new.columns:
                df_new[col_giu] = ""
            df_new[col_giu] = df_new.apply(
                lambda r: clean_text_strict(r.get(col_giu, ''))
                if clean_text_strict(r.get(col_giu, '')) != ''
                else (map_giu_full.get(r['_key']) or map_giu_pair.get(r['_key_pair'], '')),
                axis=1
            )

    for col_wcs_num in ['Tien_WCS', 'SL_WCS']:
        if col_wcs_num in df_old.columns:
            df_old_num = df_old.copy()
            df_old_num[col_wcs_num] = lam_sach_cot_sl_gsheet(df_old_num[col_wcs_num]) if col_wcs_num == 'SL_WCS' else df_old_num[col_wcs_num].apply(clean_num_bh)
            map_wcs_old = df_old_num[df_old_num[col_wcs_num] > 0].drop_duplicates(subset=['_key_pair'], keep='last').set_index('_key_pair')[col_wcs_num].to_dict()
            if col_wcs_num not in df_new.columns:
                df_new[col_wcs_num] = 0.0
            df_new[col_wcs_num] = df_new.apply(
                lambda r: clean_num_bh(r.get(col_wcs_num, 0)) if clean_num_bh(r.get(col_wcs_num, 0)) > 0 else map_wcs_old.get(r['_key_pair'], 0.0),
                axis=1
            )

    if 'Nhãn Trạng Thái' in df_old.columns:
        bo_qua_keys = set(df_old[df_old['Nhãn Trạng Thái'].astype(str).str.lower().str.contains('bỏ qua', na=False)]['_key_pair'])
        if bo_qua_keys and 'Nhãn Trạng Thái' in df_new.columns:
            df_new.loc[df_new['_key_pair'].isin(bo_qua_keys), 'Nhãn Trạng Thái'] = 'BỎ QUA (Không theo dõi)'
            df_new.loc[df_new['_key_pair'].isin(bo_qua_keys), 'WCS Số Kỳ Cụ Thể'] = ''

    new_pairs_set = set(df_new['_key_pair'])
    df_old_keep = df_old[~df_old['_key_pair'].isin(new_pairs_set)].copy()

    all_cols = list(dict.fromkeys(list(df_new.columns) + list(df_old_keep.columns)))
    all_cols = [c for c in all_cols if c not in ['_key', '_key_pair', '_dx_norm']]

    df_gop = pd.concat([df_old_keep, df_new], ignore_index=True)
    df_gop = df_gop.drop(columns=['_key', '_key_pair', '_dx_norm'], errors='ignore')
    return df_gop[all_cols]

def luu_gsheet_bao_hanh_an_toan(df_target, cong_don=False, col_lsc='Lệnh sửa chữa', col_mavt='Mã sản phẩm', col_dx=''):
    df_save = chuan_hoa_cot_text(df_target.copy())
    if cong_don:
        try:
            df_cu = conn.read(worksheet="ChiTiet_BaoHanh", ttl=0)
        except Exception:
            df_cu = pd.DataFrame()
        df_save = gop_cong_don_chi_tiet_bh(df_cu, df_save, col_lsc=col_lsc, col_mavt=col_mavt, col_dx=col_dx)

    cols_bo_qua = ['lsc_norm', 'mavt_norm', 'is_PDI', '_key', '_key_pair', '_dx_norm', 'Trạng Thái Chuẩn', 'Ngày Kỳ Phê Duyệt', 'Ghi chú kiểm soát', 'Nguồn nhãn']
    df_save = df_save.drop(columns=[c for c in cols_bo_qua if c in df_save.columns])
    if 'SL_DMS' in df_save.columns:
        df_save['SL_DMS'] = lam_sach_cot_sl_gsheet(df_save['SL_DMS'])
    if 'SL_WCS' in df_save.columns:
        df_save['SL_WCS'] = lam_sach_cot_sl_gsheet(df_save['SL_WCS'])
    for c_num in ['Tiền xưởng (DMS)', 'Tien_DXBH', 'Tien_WCS']:
        if c_num in df_save.columns:
            df_save[c_num] = pd.to_numeric(df_save[c_num].apply(clean_num_bh), errors='coerce').fillna(0.0)
    if 'WCS Số Kỳ Cụ Thể' in df_save.columns:
        mask_kc = df_save.apply(la_dong_khong_claim, axis=1)
        df_save.loc[mask_kc, 'WCS Số Kỳ Cụ Thể'] = ''
        df_save.loc[~mask_kc, 'WCS Số Kỳ Cụ Thể'] = df_save.loc[~mask_kc, 'WCS Số Kỳ Cụ Thể'].apply(chuan_hoa_ky_thang)
    for c_txt in df_save.select_dtypes(include='object').columns:
        df_save[c_txt] = df_save[c_txt].fillna('').astype(str).apply(xoa_sach_emoji)
    conn.update(worksheet="ChiTiet_BaoHanh", data=df_save)
    return df_save

if "ds_bo_qua" not in st.session_state:
    st.session_state.ds_bo_qua = set()
if "ds_bo_qua_pair" not in st.session_state:
    st.session_state.ds_bo_qua_pair = set()

@st.cache_data(ttl=60)
def lay_du_lieu_master_data():
    try:
        df_m = conn.read(worksheet="MasterData", ttl=60)
        if df_m is not None and not df_m.empty:
            df_m.columns = [str(c).strip() for c in df_m.columns]
            col_lsc = next((c for c in df_m.columns if any(k in c.lower() for k in ['lệnh sửa chữa', 'lsc', 'wo'])), 'Số lệnh sửa chữa')
            df_m['lsc_norm'] = df_m[col_lsc].apply(norm_lsc_key)
            if 'Biển số' in df_m.columns:
                df_m['Biển số'] = df_m['Biển số'].apply(clean_text_strict)
            return df_m
    except Exception:
        pass
    return pd.DataFrame()

df_master_ref = lay_du_lieu_master_data()

master_bh_lookup = {}
if not df_master_ref.empty and 'lsc_norm' in df_master_ref.columns:
    for _, r_m in df_master_ref.drop_duplicates(subset=['lsc_norm']).iterrows():
        k_m = r_m['lsc_norm']
        if not k_m:
            continue
        pdbh_m = str(r_m.get('Phê duyệt bảo hành', '')).strip()
        wcs_m = str(r_m.get('Bảng kê (WCS)', '')).strip()
        ky_m = chuan_hoa_ky_thang(r_m.get('Kỳ phê duyệt', ''))
        tien_bh_m = clean_num_bh(r_m.get('BH hãng thanh toán', 0))
        master_bh_lookup[k_m] = {
            'pdbh': '' if pdbh_m.lower() in ['nan', 'none'] else pdbh_m,
            'wcs': '' if wcs_m.lower() in ['nan', 'none'] else wcs_m,
            'ky': '' if ky_m.lower() in ['nan', 'none'] else ky_m,
            'tien_bh': tien_bh_m
        }


def ap_dung_wcs_len_df(df_base, up_wcs):
    """Áp dụng file bảng kê WCS (độc lập hoặc kèm bộ tệp) lên df_base theo (lsc_norm, mavt_norm) và nối lũy kế mã WCS bằng ' + '."""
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

    def _extract_codes(v):
        return trich_xuat_ma_wcs(v)

    wcs_codes_by_pair = {}
    wcs_codes_by_wo = {}
    wcs_sl_by_pair = {}
    wcs_amt_by_pair = {}

    for _, r in df_wcs_raw.iterrows():
        wo_k = r['lsc_norm']
        mat_k = r['mavt_norm']
        if not wo_k:
            continue
        codes = _extract_codes(r.get(col_wcs_bk, ''))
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

    # Đếm tổng mục & mục đã khớp WCS theo WO (không so tiền bán lẻ/buôn)
    wo_total_map = {}
    wo_matched_map = {}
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
        wo_k = r['lsc_norm']
        mat_k = r['mavt_norm']
        pair = (wo_k, mat_k)

        codes_cu = []
        for c in trich_xuat_ma_wcs(r.get('WCS Số Kỳ Cụ Thể', '')):
            if c not in codes_cu:
                codes_cu.append(c)
        for c in wcs_codes_by_pair.get(pair, wcs_codes_by_wo.get(wo_k, [])):
            if c not in codes_cu:
                codes_cu.append(c)

        matched = pair in wcs_amt_by_pair or pair in wcs_codes_by_pair
        if matched:
            df_out.at[idx, 'SL_WCS'] = wcs_sl_by_pair.get(pair, clean_num_bh(r.get('SL_WCS', 0.0), is_sl=True))
            df_out.at[idx, 'Tien_WCS'] = wcs_amt_by_pair.get(pair, clean_num_bh(r.get('Tien_WCS', 0.0)))
            cur_nhan = str(r.get('Nhãn Trạng Thái', '')).lower()
            if 'bỏ qua' not in cur_nhan and 'không claim' not in cur_nhan:
                df_out.at[idx, 'Nhãn Trạng Thái'] = 'ĐÃ DUYỆT (Chốt Bảng Kê WCS)'

        tot_m = wo_total_map.get(wo_k, 0)
        ok_m = wo_matched_map.get(wo_k, 0)
        if codes_cu:
            chain = ' + '.join(codes_cu)
            if tot_m > 0 and ok_m < tot_m:
                df_out.at[idx, 'WCS Số Kỳ Cụ Thể'] = f"{chain} ({ok_m}/{tot_m} mục)"
            else:
                df_out.at[idx, 'WCS Số Kỳ Cụ Thể'] = chain

    return df_out

def ap_dung_dong_bo_tu_master(df_target):
    if df_target is None or df_target.empty or not master_bh_lookup:
        return df_target
    df_out = df_target.copy()
    if 'WCS Số Kỳ Cụ Thể' in df_out.columns:
        df_out['WCS Số Kỳ Cụ Thể'] = df_out['WCS Số Kỳ Cụ Thể'].apply(chuan_hoa_ky_thang)

    for idx, r in df_out.iterrows():
        if la_dong_khong_claim(r):
            df_out.at[idx, 'WCS Số Kỳ Cụ Thể'] = ""
            continue
        k_norm = r.get('lsc_norm', '')
        info_m = master_bh_lookup.get(k_norm)
        if not info_m:
            continue
        wcs_m = info_m['wcs']
        ky_m = chuan_hoa_ky_thang(info_m['ky'])
        pdbh_m = info_m['pdbh']
        cur_wcs_col = chuan_hoa_ky_thang(r.get('WCS Số Kỳ Cụ Thể', ''))
        cur_nhan = str(r.get('Nhãn Trạng Thái', '')).strip()

        if wcs_m or pdbh_m == 'Đã duyệt':
            if not cur_wcs_col or cur_wcs_col in ['Chưa duyệt', 'nan', 'None'] or 'Chờ WCS' in cur_wcs_col:
                if wcs_m and ky_m:
                    df_out.at[idx, 'WCS Số Kỳ Cụ Thể'] = f"Bảng kê {wcs_m} ({ky_m})"
                elif wcs_m:
                    df_out.at[idx, 'WCS Số Kỳ Cụ Thể'] = f"Bảng kê {wcs_m}"
                elif ky_m:
                    df_out.at[idx, 'WCS Số Kỳ Cụ Thể'] = f"Đã duyệt ({ky_m})"
            if not any(k in cur_nhan.lower() for k in ['bỏ qua', 'từ chối', 'không duyệt', 'không claim']):
                if clean_num_bh(r.get('Tien_WCS', 0)) > 0:
                    df_out.at[idx, 'Nhãn Trạng Thái'] = "ĐÃ DUYỆT (Chốt Bảng Kê WCS)"
                elif wcs_m:
                    df_out.at[idx, 'Nhãn Trạng Thái'] = f"ĐÃ DUYỆT ({wcs_m})"
                else:
                    df_out.at[idx, 'Nhãn Trạng Thái'] = "ĐÃ DUYỆT (MasterData)"
        elif pdbh_m == 'Từ chối':
            df_out.at[idx, 'Nhãn Trạng Thái'] = "TỪ CHỐI (MasterData)"
    return df_out

# ==============================================================================
# HERO HEADER
# ==============================================================================
st.markdown(f"""
<div class="hero-card">
    <div>
        <div class="hero-title">🛡️ Kiểm Soát Đề Xuất Bảo Hành & Quyết Toán VinFast</div>
        <div class="hero-sub">Đối soát DMS ↔ Cổng Đề Xuất Bảo Hành ↔ Bảng Kê WCS (Chu kỳ 23 – 22)</div>
    </div>
    <div style="display:flex; gap:8px; flex-wrap:wrap;">
        <span class="hero-badge"><span class="dot-online"></span> Google Sheets: VinFast_Master_Database</span>
        <span class="hero-badge">MasterData: {len(df_master_ref):,} dòng</span>
    </div>
</div>
""", unsafe_allow_html=True)

# ==============================================================================
# SIDEBAR
# ==============================================================================
with st.sidebar:
    st.markdown("### 📥 Nạp Tệp Đối Soát")
    st.caption("Nạp **tệp 2 & 3** để đối soát cơ bản; đính kèm thêm **tệp 4 (WCS)** để hiển thị đầy đủ giá tiền nhà máy duyệt.")

    up_bh_ct = st.file_uploader("2. Chi Tiết Lệnh DMS *(Bắt buộc)*", type=['csv', 'xlsx', 'xls'], key="bh_up_ct")
    up_bh_dx = st.file_uploader("3. Cổng Đề Xuất BH *(Bắt buộc)*", type=['csv', 'xlsx', 'xls'], key="bh_up_dx")
    up_bh_wcs = st.file_uploader("4. Bảng Kê Nhà Máy Duyệt (WCS)", type=['xlsx', 'xls', 'csv'], key="bh_up_wcs")

    with st.expander("➕ Tệp tùy chọn (Database Tổng)", expanded=False):
        up_bh_db = st.file_uploader("1. Database Tổng (mặc định lấy MasterData)", type=['csv', 'xlsx', 'xls'], key="bh_up_db")

    if up_bh_wcs is not None and "gsheet_bh_cache_df" in st.session_state and not st.session_state["gsheet_bh_cache_df"].empty:
        if st.button("☁️ Lưu kết quả WCS lên Sheets", use_container_width=True):
            try:
                luu_gsheet_bao_hanh_an_toan(st.session_state["gsheet_bh_cache_df"])
                st.success("✅ Đã lưu WCS lên ChiTiet_BaoHanh!")
            except Exception as e_sw:
                st.error(f"❌ Lỗi lưu WCS: {e_sw}")
    st.divider()
    if st.button("🔄 Làm mới dữ liệu từ Google Sheets", use_container_width=True):
        st.cache_data.clear()
        st.session_state.pop("gsheet_bh_cache_df", None)
        st.session_state.pop("last_wcs_only_sig", None)
        st.rerun()

# ==============================================================================
# XỬ LÝ & ĐỌC DỮ LIỆU
# ==============================================================================
df_bh_active = None
is_bh_from_gsheets = False

if up_bh_ct and up_bh_dx:
    try:
        df_b_db = doc_file_linh_hoat(up_bh_db) if up_bh_db else df_master_ref.copy()
        df_b_ct = doc_file_linh_hoat(up_bh_ct)
        df_b_dx = doc_file_linh_hoat(up_bh_dx)

        df_b_db.columns = [str(c).strip() for c in df_b_db.columns]
        df_b_ct.columns = [str(c).strip() for c in df_b_ct.columns]
        df_b_dx.columns = [str(c).strip() for c in df_b_dx.columns]

        col_b_db_lsc = next((c for c in df_b_db.columns if any(k in c.lower() for k in ['lệnh sửa chữa', 'lsc', 'wo'])), 'Số lệnh sửa chữa')
        col_b_ct_lsc = next((c for c in df_b_ct.columns if any(k in c.lower() for k in ['lệnh sửa chữa', 'lsc', 'wo'])), 'Lệnh sửa chữa')
        col_b_dx_lsc = next((c for c in df_b_dx.columns if any(k in c.lower() for k in ['lệnh sửa chữa', 'lsc', 'wo'])), 'Lệnh sửa chữa')

        df_b_db['lsc_norm'] = df_b_db[col_b_db_lsc].apply(norm_lsc_key) if not df_b_db.empty else pd.Series(dtype=str)
        df_b_ct['lsc_norm'] = df_b_ct[col_b_ct_lsc].apply(norm_lsc_key)
        df_b_dx['lsc_norm'] = df_b_dx[col_b_dx_lsc].apply(norm_lsc_key)

        col_b_bs = next((c for c in df_b_db.columns if 'biển số' in c.lower()), 'Biển số')
        col_b_cv = next((c for c in df_b_db.columns if 'cố vấn' in c.lower() and 'id' not in c.lower()), 'Cố vấn dịch vụ')
        col_b_tg = next((c for c in df_b_db.columns if 'thời gian đóng' in c.lower()), 'Thời gian đóng LSC')
        col_b_sk = next((c for c in df_b_db.columns if 'khung' in c.lower() or 'vin' in c.lower()), 'Số khung')

        col_b_mota = next((c for c in df_b_ct.columns if 'mô tả sản phẩm' in c.lower()), 'Mô tả sản phẩm')
        col_b_masp = next((c for c in df_b_ct.columns if 'mã sản phẩm' in c.lower() or 'mã vật tư' in c.lower()), 'Mã sản phẩm')
        df_b_ct['is_PDI'] = (df_b_ct[col_b_mota].astype(str).str.contains('Pre-delivery', case=False, na=False)) | (df_b_ct[col_b_masp].astype(str).str.strip() == '5301003')

        col_b_st = next((c for c in df_b_db.columns if any(k in c.lower() for k in ['trạng thái lệnh', 'trạng thái lsc', 'trạng thái sửa chữa', 'status']) or c.lower().strip() == 'trạng thái'), None)
        if not df_b_db.empty and col_b_st and col_b_st in df_b_db.columns:
            map_b_status = df_b_db.drop_duplicates(subset=['lsc_norm']).set_index('lsc_norm')[col_b_st].to_dict()
            df_b_ct['Trạng thái DMS'] = df_b_ct['lsc_norm'].map(map_b_status).fillna('Đã đóng')
        else:
            df_b_ct['Trạng thái DMS'] = 'Đã đóng'

        col_b_pb = next((c for c in df_b_ct.columns if 'classification' in c.lower() or 'p/bill' in c.lower()), 'P/bill classification')
        df_b_w = df_b_ct[(df_b_ct[col_b_pb].astype(str).str.strip().str.upper() == 'W') & (~df_b_ct['is_PDI'])].copy()
        df_b_w = df_b_w[df_b_w[col_b_ct_lsc].apply(kiem_tra_sau_29082026_bh)].copy()

        col_b_ct_mavt = next((c for c in df_b_w.columns if 'mã sản phẩm' in c.lower() or 'mã vật tư' in c.lower()), 'Mã sản phẩm')
        col_b_dx_mavt = next((c for c in df_b_dx.columns if 'mã vật tư' in c.lower() or 'mã sản phẩm' in c.lower()), 'Mã vật tư')
        df_b_w['mavt_norm'] = df_b_w[col_b_ct_mavt].apply(norm_lsc_key)
        df_b_dx['mavt_norm'] = df_b_dx[col_b_dx_mavt].apply(norm_lsc_key)

        col_b_ct_loai = next((c for c in df_b_w.columns if 'loại sản phẩm' in c.lower()), 'Loại sản phẩm')
        col_b_ct_sl = next((c for c in df_b_w.columns if 'số lượng' in c.lower()), 'Số lượng/Nhân công')
        col_b_ct_tien_pt = next((c for c in df_b_w.columns if 'tiền phụ tùng' in c.lower()), 'Tổng tiền phụ tùng')
        col_b_ct_tien_nc = next((c for c in df_b_w.columns if 'tiền nhân công' in c.lower()), 'Tổng tiền nhân công')

        df_b_w['SL_DMS'] = lam_sach_cot_sl_gsheet(df_b_w[col_b_ct_sl])
        df_b_w['TienCong_DMS'] = df_b_w[col_b_ct_tien_nc].apply(clean_num_bh)
        df_b_w['Tiền xưởng (DMS)'] = df_b_w.apply(
            lambda r: clean_num_bh(r.get(col_b_ct_tien_pt, 0)) if clean_num_bh(r.get(col_b_ct_tien_pt, 0)) > 0 else clean_num_bh(r.get(col_b_ct_tien_nc, 0)), axis=1
        )

        col_b_dx_sl = next((c for c in df_b_dx.columns if 'số lượng' in c.lower()), 'Số lượng/số giờ thực tế')
        col_b_dx_tien = next((c for c in df_b_dx.columns if 'tổng số tiền' in c.lower() or 'thanh toán trước vat' in c.lower() or 'số tiền phê duyệt' in c.lower()), 'Tổng số tiền')
        col_b_dx_so_dx = next((c for c in df_b_dx.columns if 'số đề xuất' in c.lower() or 'đề xuất bảo hành' in c.lower()), 'Số đề xuất bảo hành')
        col_b_dx_tt = next((c for c in df_b_dx.columns if 'trạng thái' in c.lower() and 'phê duyệt' not in c.lower()), 'Trạng thái')
        col_b_dx_ngay_pd = next((c for c in df_b_dx.columns if 'ngày phê duyệt' in c.lower()), 'Ngày phê duyệt')
        col_b_dx_ngay_sua = next((c for c in df_b_dx.columns if 'ngày chỉnh sửa' in c.lower() or 'ngày tạo' in c.lower()), None)

        if col_b_dx_so_dx not in df_b_dx.columns:
            df_b_dx[col_b_dx_so_dx] = ""
        if col_b_dx_tt not in df_b_dx.columns:
            df_b_dx[col_b_dx_tt] = ""
        if col_b_dx_ngay_pd not in df_b_dx.columns:
            df_b_dx[col_b_dx_ngay_pd] = ""

        df_b_dx['SL_DXBH'] = lam_sach_cot_sl_gsheet(df_b_dx[col_b_dx_sl]) if col_b_dx_sl in df_b_dx.columns else 0.0
        df_b_dx['Tien_DXBH'] = df_b_dx[col_b_dx_tien].apply(clean_num_bh) if col_b_dx_tien in df_b_dx.columns else 0.0
        df_b_dx['Kỳ_Tính_Toán_DXBH'] = df_b_dx[col_b_dx_ngay_pd].apply(tinh_ky_quyet_toan_bh)
        df_b_dx['Ngày_Duyệt_Format'] = df_b_dx[col_b_dx_ngay_pd].apply(format_ngay_duyet_an_toan)

        df_b_dx['_rank_tt'] = df_b_dx[col_b_dx_tt].apply(xep_hang_uu_tien_dxbh)
        df_b_dx['_sort_dt'] = df_b_dx[col_b_dx_ngay_pd].apply(parse_ngay_vf_chuan)
        if col_b_dx_ngay_sua:
            df_b_dx['_sort_dt'] = df_b_dx['_sort_dt'].fillna(df_b_dx[col_b_dx_ngay_sua].apply(parse_ngay_vf_chuan))
        df_b_dx['_sort_dt'] = df_b_dx['_sort_dt'].fillna(pd.Timestamp("1900-01-01"))

        df_b_dx_best = (
            df_b_dx.sort_values(by=['_rank_tt', '_sort_dt'], ascending=[False, False])
            .drop_duplicates(subset=['lsc_norm', 'mavt_norm'], keep='first')
            .copy()
        )
        df_b_dx_sub = df_b_dx_best[[
            'lsc_norm', 'mavt_norm', col_b_dx_so_dx, col_b_dx_tt,
            'Ngày_Duyệt_Format', 'Kỳ_Tính_Toán_DXBH', 'SL_DXBH', 'Tien_DXBH'
        ]].copy()

        df_b_merged = pd.merge(df_b_w, df_b_dx_sub, on=['lsc_norm', 'mavt_norm'], how='left')
        df_b_merged['Ngày_Duyệt_Format'] = df_b_merged['Ngày_Duyệt_Format'].fillna('Chưa duyệt')
        df_b_merged['Kỳ_Tính_Toán_DXBH'] = df_b_merged['Kỳ_Tính_Toán_DXBH'].fillna('Chưa duyệt')

        ky_wcs_ten_txt = ""
        if up_bh_wcs:
            if up_bh_wcs.name.lower().endswith(('.xlsx', '.xls')):
                xls_w = pd.ExcelFile(io.BytesIO(up_bh_wcs.getvalue()))
                sheet_w_target = 'Chi tiết_Đối soát' if 'Chi tiết_Đối soát' in xls_w.sheet_names else xls_w.sheet_names[0]
                df_b_wcs_raw = pd.read_excel(xls_w, sheet_name=sheet_w_target, dtype=str)
            else:
                df_b_wcs_raw = doc_file_linh_hoat(up_bh_wcs)
            df_b_wcs_raw.columns = [str(c).strip() for c in df_b_wcs_raw.columns]

            col_wcs_wo = next((c for c in df_b_wcs_raw.columns if c.upper() == 'WO' or 'lệnh' in c.lower()), 'WO')
            col_wcs_mat = next((c for c in df_b_wcs_raw.columns if 'material1' in c.lower() or 'mã vật tư' in c.lower() or 'mã sản phẩm' in c.lower()), 'Material1')
            col_wcs_sl = next((c for c in df_b_wcs_raw.columns if c.upper() == 'SL' or 'số lượng' in c.lower()), 'SL')
            col_wcs_amt = next((c for c in df_b_wcs_raw.columns if c.lower() == 'amount' or 'amount' in c.lower() or 'tiền' in c.lower()), 'Amount')
            col_wcs_bk = next((c for c in df_b_wcs_raw.columns if 'số bảng kê' in c.lower() or 'mã đl' in c.lower() or 'wcs' in c.lower()), 'Mã ĐL & Số bảng kê')

            df_b_wcs_raw['lsc_norm'] = df_b_wcs_raw[col_wcs_wo].apply(norm_lsc_key)
            df_b_wcs_raw['mavt_norm'] = df_b_wcs_raw[col_wcs_mat].apply(norm_lsc_key)
            df_b_wcs_raw['SL_WCS'] = lam_sach_cot_sl_gsheet(df_b_wcs_raw[col_wcs_sl]) if col_wcs_sl in df_b_wcs_raw.columns else 0.0
            df_b_wcs_raw['Tien_WCS'] = df_b_wcs_raw[col_wcs_amt].apply(clean_num_bh) if col_wcs_amt in df_b_wcs_raw.columns else 0.0

            def parse_ten_bang_ke(val_bk):
                s_bk = str(val_bk).strip()
                if not s_bk or s_bk.lower() in ['nan', 'none']:
                    return ""
                m_ky = re.search(r'WCS-(\d{2})-(\d{2})-(\d{4})', s_bk)
                if m_ky:
                    return f"Bảng kê {s_bk} (Tháng {int(m_ky.group(2)):02d}/{m_ky.group(1)})"
                return f"Bảng kê {s_bk}"

            if col_wcs_bk in df_b_wcs_raw.columns:
                df_b_wcs_raw['Kỳ_WCS_Duyệt'] = df_b_wcs_raw[col_wcs_bk].apply(parse_ten_bang_ke)
                non_empty_ky = [x for x in df_b_wcs_raw['Kỳ_WCS_Duyệt'].unique() if x]
                ky_wcs_ten_txt = non_empty_ky[0] if non_empty_ky else ""
            else:
                df_b_wcs_raw['Kỳ_WCS_Duyệt'] = ""

            df_b_wcs_sub = df_b_wcs_raw.groupby(['lsc_norm', 'mavt_norm'], as_index=False).agg({
                'SL_WCS': 'sum',
                'Tien_WCS': 'sum',
                'Kỳ_WCS_Duyệt': lambda x: gop_wcs_khac_nhau(x, max_khac_nhau=3, an_khi_giong_nhau=False)
            })
            df_b_merged = pd.merge(df_b_merged, df_b_wcs_sub, on=['lsc_norm', 'mavt_norm'], how='left')
            df_b_merged['SL_WCS'] = df_b_merged['SL_WCS'].fillna(0.0)
            df_b_merged['Tien_WCS'] = df_b_merged['Tien_WCS'].fillna(0.0)
            df_b_merged['Kỳ_WCS_Duyệt'] = df_b_merged['Kỳ_WCS_Duyệt'].fillna('')
        else:
            df_b_merged['SL_WCS'] = 0.0
            df_b_merged['Tien_WCS'] = 0.0
            df_b_merged['Kỳ_WCS_Duyệt'] = ""

        if not df_b_db.empty:
            df_b_db_info = df_b_db[['lsc_norm'] + [c for c in [col_b_bs, col_b_cv, col_b_tg, col_b_sk] if c in df_b_db.columns]].drop_duplicates(subset=['lsc_norm']).copy()
            if col_b_bs in df_b_db_info.columns:
                df_b_merged['Biển số'] = df_b_merged['lsc_norm'].map(df_b_db_info.set_index('lsc_norm')[col_b_bs].apply(clean_text_strict).to_dict()).fillna('')
            if col_b_cv in df_b_db_info.columns:
                df_b_merged['Cố vấn dịch vụ'] = df_b_merged['lsc_norm'].map(df_b_db_info.set_index('lsc_norm')[col_b_cv].to_dict()).fillna('')
            if col_b_tg in df_b_db_info.columns:
                df_b_merged['Thời gian đóng LSC'] = df_b_merged['lsc_norm'].map(df_b_db_info.set_index('lsc_norm')[col_b_tg].to_dict()).fillna('')
            if col_b_sk in df_b_db_info.columns:
                df_b_merged['Số khung'] = df_b_merged['lsc_norm'].map(df_b_db_info.set_index('lsc_norm')[col_b_sk].to_dict()).fillna('')

        for col_extra in ['Biển số', 'Cố vấn dịch vụ', 'Thời gian đóng LSC', 'Số khung']:
            if col_extra not in df_b_merged.columns:
                df_b_merged[col_extra] = ''

        ro_da_tung_claim_set = set(df_b_merged[df_b_merged[col_b_dx_so_dx].notna() & (df_b_merged[col_b_dx_so_dx].astype(str).str.strip() != '')]['lsc_norm'])

        def gan_nhan_chuyen_sau_bh(r):
            lsc = r.get('lsc_norm')
            mavt = r.get('mavt_norm')
            if lsc in st.session_state.ds_bo_qua or (lsc, mavt) in st.session_state.ds_bo_qua_pair:
                return "BỎ QUA (Không theo dõi)"
            tt_dx = str(r.get(col_b_dx_tt, '')).strip()
            tt_lower = tt_dx.lower()
            if any(k in tt_lower for k in ['không duyệt', 'từ chối', 'bỏ qua']):
                return f"TỪ CHỐI ({tt_dx.upper()})"
            if 'huỷ' in tt_lower or 'hủy' in tt_lower:
                return "CHƯA UP ĐỀ XUẤT BẢO HÀNH (Bản cũ đã hủy)"
            if pd.isna(r.get(col_b_dx_so_dx)) or not str(r.get(col_b_dx_so_dx)).strip():
                if lsc in ro_da_tung_claim_set:
                    return "KHÔNG CLAIM (Xưởng tự chịu)"
                return "CHƯA UP ĐỀ XUẤT BẢO HÀNH"
            if 'trả về' in tt_lower or 'trả lại' in tt_lower:
                return f"TRẢ LẠI ({tt_dx.upper()})"
            if clean_num_bh(r.get('Tien_WCS', 0)) > 0:
                return "ĐÃ DUYỆT (Chốt Bảng Kê WCS)"
            if "cấp 3" in tt_lower and "chờ" in tt_lower:
                return "Chờ phê duyệt cấp 3"
            if "cấp 2" in tt_lower and "chờ" in tt_lower:
                return "Chờ phê duyệt cấp 2"
            if "cấp 1" in tt_lower and "chờ" in tt_lower:
                return "Chờ phê duyệt cấp 1"
            if "hậu kiểm" in tt_lower:
                return "Chờ hậu kiểm"
            if tt_lower in ["phê duyệt", "đã phê duyệt"] or ("phê duyệt" in tt_lower and "chờ" not in tt_lower):
                ky_tinh = str(r.get('Kỳ_Tính_Toán_DXBH', 'Chưa duyệt'))
                m_t = re.search(r'Tháng \d{1,2}/\d{4}', ky_tinh)
                t_str = chuan_hoa_ky_thang(m_t.group(0)) if m_t else ky_tinh
                return f"ĐÃ DUYỆT CỔNG ({t_str})"
            return tt_dx or "Chờ duyệt"

        df_b_merged['Nhãn Trạng Thái'] = df_b_merged.apply(gan_nhan_chuyen_sau_bh, axis=1)

        def dinh_danh_ky_cu_the_bh(r):
            if la_dong_khong_claim(r):
                return ""
            tien_wcs = clean_num_bh(r.get('Tien_WCS', 0))
            val_ky_wcs = chuan_hoa_ky_thang(r.get('Kỳ_WCS_Duyệt', '') or ky_wcs_ten_txt)
            if tien_wcs > 0 or trich_xuat_ma_wcs(val_ky_wcs):
                return val_ky_wcs
            ky_dx = str(r.get('Kỳ_Tính_Toán_DXBH', 'Chưa duyệt')).strip()
            if ky_dx and ky_dx not in ['Chưa duyệt', 'nan', 'None']:
                m_t = re.search(r'Tháng \d{1,2}/\d{4}', ky_dx)
                t_str = chuan_hoa_ky_thang(m_t.group(0)) if m_t else ky_dx
                return f"Duyệt cổng - Chờ WCS ({t_str})"
            return "Chưa duyệt"

        df_b_merged['WCS Số Kỳ Cụ Thể'] = df_b_merged.apply(dinh_danh_ky_cu_the_bh, axis=1)
        df_b_merged = ap_dung_dong_bo_tu_master(df_b_merged)
        df_bh_active = df_b_merged.copy()

        hash_str = (
            f"{up_bh_ct.name}_{up_bh_ct.size}_"
            f"{up_bh_dx.name}_{up_bh_dx.size}_"
            f"{up_bh_wcs.name}_{up_bh_wcs.size}" if up_bh_wcs else f"{up_bh_ct.name}_{up_bh_ct.size}_{up_bh_dx.name}_{up_bh_dx.size}_no_wcs"
        )
        current_bh_hash = hashlib.md5(hash_str.encode()).hexdigest()

        if "last_bh_sync_hash" not in st.session_state:
            st.session_state.last_bh_sync_hash = ""

        if st.session_state.last_bh_sync_hash != current_bh_hash:
            try:
                with st.spinner("⏳ Đang gộp cộng dồn vào kho ChiTiet_BaoHanh..."):
                    cols_bh_sync = [
                        col_b_ct_lsc, 'Biển số', 'Số khung', 'Cố vấn dịch vụ', 'Trạng thái DMS', 'Thời gian đóng LSC',
                        col_b_ct_loai, col_b_ct_mavt, col_b_mota, 'SL_DMS', 'SL_WCS',
                        'Tiền xưởng (DMS)', 'Tien_DXBH', 'Tien_WCS',
                        'Ngày_Duyệt_Format', 'WCS Số Kỳ Cụ Thể', 'Kỳ_Tính_Toán_DXBH', 'Nhãn Trạng Thái', col_b_dx_so_dx,
                        'Số HĐ', 'Ngày HĐ'
                    ]
                    cols_valid_sync = [c for c in cols_bh_sync if c in df_b_merged.columns]
                    df_sau_gop = luu_gsheet_bao_hanh_an_toan(
                        df_b_merged[cols_valid_sync],
                        cong_don=True,
                        col_lsc=col_b_ct_lsc,
                        col_mavt=col_b_ct_mavt,
                        col_dx=col_b_dx_so_dx
                    )
                    df_bh_active = chuan_hoa_cot_text(df_sau_gop.copy())
                    df_bh_active['lsc_norm'] = df_bh_active[col_b_ct_lsc].apply(norm_lsc_key)
                    df_bh_active = ap_dung_dong_bo_tu_master(df_bh_active)
                    st.session_state["gsheet_bh_cache_df"] = df_bh_active.copy()
                    st.session_state.last_bh_sync_hash = current_bh_hash
                    st.toast(f"✅ Đã cộng dồn xong vào ChiTiet_BaoHanh! Tổng kho: {len(df_sau_gop)} dòng.", icon="🚀")
            except Exception as e_gs_bh:
                st.warning(f"⚠️ Chưa ghi được lên Google Sheets: {e_gs_bh}")

    except Exception as e_proc_bh:
        st.error(f"❌ Có lỗi khi phân tích: {str(e_proc_bh)}")

if df_bh_active is None:
    if "gsheet_bh_cache_df" in st.session_state and not st.session_state["gsheet_bh_cache_df"].empty:
        df_bh_active = st.session_state["gsheet_bh_cache_df"].copy()
        is_bh_from_gsheets = True
    else:
        try:
            with st.spinner("🔄 Đang đồng bộ dữ liệu từ ChiTiet_BaoHanh..."):
                df_bh_from_gsheet = conn.read(worksheet="ChiTiet_BaoHanh", ttl=60)
                if df_bh_from_gsheet is not None and not df_bh_from_gsheet.empty:
                    df_bh_active = chuan_hoa_cot_text(df_bh_from_gsheet.copy())
                    df_bh_active.columns = [str(c).strip() for c in df_bh_active.columns]
                    is_bh_from_gsheets = True
                    st.session_state["gsheet_bh_cache_df"] = df_bh_active.copy()
        except Exception:
            pass

if df_bh_active is not None and not df_bh_active.empty:
    col_b_ct_lsc = next((c for c in df_bh_active.columns if 'lệnh sửa chữa' in c.lower()), 'Lệnh sửa chữa')
    col_b_ct_mavt = next((c for c in df_bh_active.columns if 'mã sản phẩm' in c.lower() or 'mã vật tư' in c.lower()), 'Mã sản phẩm')
    col_b_mota = next((c for c in df_bh_active.columns if 'mô tả sản phẩm' in c.lower()), 'Mô tả sản phẩm')
    col_b_ct_loai = next((c for c in df_bh_active.columns if 'loại sản phẩm' in c.lower()), 'Loại sản phẩm')
    col_b_dx_so_dx = next((c for c in df_bh_active.columns if 'số đề xuất' in c.lower()), 'Số đề xuất bảo hành')
    col_b_dx_tt = next((c for c in df_bh_active.columns if c.lower().strip() == 'trạng thái'), 'Trạng thái')

    df_bh_m = chuan_hoa_cot_text(df_bh_active.copy())
    df_bh_m['lsc_norm'] = df_bh_m[col_b_ct_lsc].apply(norm_lsc_key)
    df_bh_m['mavt_norm'] = df_bh_m[col_b_ct_mavt].apply(norm_lsc_key)

    for c_req, default_v in [
        ('Trạng thái DMS', 'Đã đóng'),
        ('Biển số', ''),
        ('Cố vấn dịch vụ', ''),
        ('Thời gian đóng LSC', ''),
        ('WCS Số Kỳ Cụ Thể', ''),
        ('Kỳ_Tính_Toán_DXBH', 'Chưa duyệt'),
        ('Nhãn Trạng Thái', 'Chưa duyệt'),
        ('Ngày_Duyệt_Format', 'Chưa duyệt'),
        ('Tiền xưởng (DMS)', 0.0),
        ('Tien_DXBH', 0.0),
        ('Tien_WCS', 0.0),
        ('SL_DMS', 0.0),
        ('SL_WCS', 0.0),
        ('TienCong_DMS', 0.0),
    ]:
        if c_req not in df_bh_m.columns:
            df_bh_m[c_req] = default_v

    df_bh_m['SL_DMS'] = lam_sach_cot_sl_gsheet(df_bh_m['SL_DMS'])
    df_bh_m['SL_WCS'] = lam_sach_cot_sl_gsheet(df_bh_m['SL_WCS'])
    df_bh_m['Thời gian đóng LSC'] = df_bh_m['Thời gian đóng LSC'].apply(format_ngay_gio_24h)
    df_bh_m['Ngày_Duyệt_Format'] = df_bh_m['Ngày_Duyệt_Format'].apply(
        lambda s: ", ".join(dict.fromkeys([
            format_ngay_duyet_an_toan(p.strip()) for p in str(s).split(',')
            if p.strip() and format_ngay_duyet_an_toan(p.strip()) != 'Chưa duyệt'
        ])) or 'Chưa duyệt'
    )

    def _cap_nhat_ky_neu_bi_sai(r):
        if la_dong_khong_claim(r):
            return ""
        cur_wcs = chuan_hoa_ky_thang(r.get('WCS Số Kỳ Cụ Thể', ''))
        if cur_wcs and trich_xuat_ma_wcs(cur_wcs):
            return cur_wcs
        ngay_d = str(r.get('Ngày_Duyệt_Format', '')).strip()
        if ngay_d and ngay_d.lower() not in ['chưa duyệt', 'nan', 'none']:
            ky_tinh = tinh_ky_quyet_toan_bh(ngay_d.split(',')[0].strip())
            if ky_tinh != 'Chưa duyệt':
                m_t = re.search(r'Tháng \d{1,2}/\d{4}', ky_tinh)
                t_str = chuan_hoa_ky_thang(m_t.group(0)) if m_t else ky_tinh
                return f"Duyệt cổng - Chờ WCS ({t_str})"
        return cur_wcs if cur_wcs else 'Chưa duyệt'

    df_bh_m['WCS Số Kỳ Cụ Thể'] = df_bh_m.apply(_cap_nhat_ky_neu_bi_sai, axis=1)
    df_bh_m['Trạng Thái Chuẩn'] = df_bh_m['Nhãn Trạng Thái'].apply(quy_doi_trang_thai_co_dinh)
    df_bh_m['Ngày Kỳ Phê Duyệt'] = df_bh_m['WCS Số Kỳ Cụ Thể'].apply(lay_khoang_ngay_ky_phe_duyet)
    df_bh_m['Nguồn nhãn'] = df_bh_m['Nhãn Trạng Thái'].apply(
        lambda s: "Thủ công (Bỏ qua)" if "bỏ qua" in str(s).lower()
        else ("Tự động (Không claim)" if "không claim" in str(s).lower() else "Hệ thống")
    )
    df_bh_m['Ghi chú kiểm soát'] = df_bh_m.apply(
        lambda r: "Bỏ qua theo dõi" if "bỏ qua" in str(r.get('Nhãn Trạng Thái', '')).lower()
        else ("Xưởng tự chịu (Không claim)" if "không claim" in str(r.get('Nhãn Trạng Thái', '')).lower()
        else ("Chờ duyệt / Chưa lên WCS" if str(r.get('Ngày_Duyệt_Format', '')).strip() in ['', 'Chưa duyệt'] else "Đã có ngày duyệt")),
        axis=1
    )

with st.sidebar:
    if df_bh_active is not None and not df_bh_active.empty:
        nguon_txt = "File mới (đã cộng dồn)" if not is_bh_from_gsheets else "Google Sheets (ChiTiet_BaoHanh)"
        st.success(f"📊 **Đang hoạt động:** {nguon_txt}\n\n• {df_bh_m['lsc_norm'].nunique():,} RO | {len(df_bh_m):,} hạng mục")

# ==============================================================================
# NỘI DUNG CHÍNH
# ==============================================================================
if df_bh_active is not None and not df_bh_active.empty:
    df_wcs_hop_le = df_bh_m[~df_bh_m.apply(la_dong_khong_claim, axis=1)]
    sorted_wcs_codes = sorted({
        code for val_w in df_wcs_hop_le['WCS Số Kỳ Cụ Thể'].dropna().unique()
        for code in trich_xuat_ma_wcs(val_w)
    }, reverse=True)

    st.markdown('<div class="filter-title">🎛️ Bộ Lọc & Tìm Kiếm Nhanh</div>', unsafe_allow_html=True)
    fl_b1, fl_b2, fl_b3, fl_b4, fl_b5, fl_b6 = st.columns([1.4, 1.6, 1.8, 2.0, 1.7, 1.5])
    with fl_b1:
        list_b_tt = ["Tất cả trạng thái"] + sorted(list(df_bh_m['Trạng thái DMS'].dropna().unique()))
        sel_b_tt = st.selectbox("1. Trạng Thái LSC:", list_b_tt, index=list_b_tt.index("Đã đóng") if "Đã đóng" in list_b_tt else 0)
    with fl_b2:
        ky_set = set()
        for v in list(df_bh_m['Kỳ_Tính_Toán_DXBH'].dropna().unique()) + list(df_wcs_hop_le['WCS Số Kỳ Cụ Thể'].dropna().unique()):
            m_ky = re.search(r'Tháng (\d{1,2})/(\d{2,4})', str(v))
            if m_ky:
                mm = int(m_ky.group(1))
                yy = int(m_ky.group(2))
                yy = 2000 + yy if yy < 100 else yy
                if (yy > 2026) or (yy == 2026 and mm >= 9):
                    ky_set.add((yy, mm))
        list_b_ky = ["Tất cả các kỳ"] + [f"Kỳ Tháng {m:02d}/{y}" for (y, m) in sorted(ky_set, reverse=True)] + ["Chưa duyệt"]
        sel_b_ky = st.selectbox("2. Kỳ Quyết Toán:", list_b_ky, index=0)
    with fl_b3:
        sel_b_wcs = st.multiselect("3. Lọc theo Bảng kê (WCS):", options=sorted_wcs_codes, default=[], placeholder="Tất cả mã WCS...")
    with fl_b4:
        loc_b_nhan = st.multiselect("4. Trạng Thái Duyệt (Cố định):", options=DANH_SACH_TRANG_THAI_CO_DINH, default=DANH_SACH_TRANG_THAI_CO_DINH)
    with fl_b5:
        search_kw = st.text_input("5. Tìm nhanh:", placeholder="Biển số, LSC, WCS, Tháng 09/26...")
    with fl_b6:
        sel_b_che_do_wcs = st.selectbox(
            "6. Trạng thái WCS:",
            ["Tất cả", "Duyệt cổng - Chờ WCS", "Đã có mã WCS", "Chưa có WCS (gồm chờ duyệt)"],
            index=0,
            key="sel_b_che_do_wcs"
        )

    df_b_filtered = df_bh_m.copy()
    if sel_b_tt != "Tất cả trạng thái":
        df_b_filtered = df_b_filtered[df_b_filtered['Trạng thái DMS'] == sel_b_tt]
    if sel_b_ky != "Tất cả các kỳ":
        if sel_b_ky == "Chưa duyệt":
            df_b_filtered = df_b_filtered[(df_b_filtered['Kỳ_Tính_Toán_DXBH'] == "Chưa duyệt") & (df_b_filtered['WCS Số Kỳ Cụ Thể'].isin(["Chưa duyệt", ""]))]
        else:
            m_sub = re.search(r'Tháng (\d{1,2})/(\d{4})', sel_b_ky)
            if m_sub:
                pattern_ky = f"Tháng {int(m_sub.group(1)):02d}/{m_sub.group(2)}|Tháng {int(m_sub.group(1)):02d}/{m_sub.group(2)[-2:]}"
                mask_not_kc = ~df_b_filtered.apply(la_dong_khong_claim, axis=1)
                df_b_filtered = df_b_filtered[mask_not_kc & (
                    df_b_filtered['WCS Số Kỳ Cụ Thể'].astype(str).str.contains(pattern_ky, regex=True, na=False) |
                    df_b_filtered['Kỳ_Tính_Toán_DXBH'].astype(str).str.contains(pattern_ky, regex=True, na=False)
                )]
    if sel_b_wcs:
        pattern_wcs = "|".join([re.escape(w) for w in sel_b_wcs])
        mask_not_kc = ~df_b_filtered.apply(la_dong_khong_claim, axis=1)
        df_b_filtered = df_b_filtered[mask_not_kc & (
            df_b_filtered['WCS Số Kỳ Cụ Thể'].astype(str).str.contains(pattern_wcs, case=False, regex=True, na=False) |
            df_b_filtered['Nhãn Trạng Thái'].astype(str).str.contains(pattern_wcs, case=False, regex=True, na=False)
        )]
    if sel_b_che_do_wcs != "Tất cả":
        mask_not_kc = ~df_b_filtered.apply(la_dong_khong_claim, axis=1)
        has_wcs_code_s = df_b_filtered['WCS Số Kỳ Cụ Thể'].apply(lambda s: bool(trich_xuat_ma_wcs(s)))
        is_duyet_cong_cho_wcs_s = (df_b_filtered['Trạng Thái Chuẩn'] == TT_DA_DUYET) & (~has_wcs_code_s)
        if sel_b_che_do_wcs == "Duyệt cổng - Chờ WCS":
            df_b_filtered = df_b_filtered[mask_not_kc & is_duyet_cong_cho_wcs_s]
        elif sel_b_che_do_wcs == "Đã có mã WCS":
            df_b_filtered = df_b_filtered[mask_not_kc & has_wcs_code_s]
        elif sel_b_che_do_wcs == "Chưa có WCS (gồm chờ duyệt)":
            df_b_filtered = df_b_filtered[mask_not_kc & (~has_wcs_code_s)]
    if loc_b_nhan:
        df_b_filtered = df_b_filtered[df_b_filtered['Trạng Thái Chuẩn'].isin(loc_b_nhan)]
    if search_kw.strip():
        kw = search_kw.strip().lower()
        mask_kw = (
            df_b_filtered[col_b_ct_lsc].astype(str).str.lower().str.contains(kw, na=False) |
            df_b_filtered['Biển số'].astype(str).str.lower().str.contains(kw, na=False) |
            df_b_filtered['Cố vấn dịch vụ'].astype(str).str.lower().str.contains(kw, na=False) |
            df_b_filtered[col_b_ct_mavt].astype(str).str.lower().str.contains(kw, na=False) |
            df_b_filtered[col_b_mota].astype(str).str.lower().str.contains(kw, na=False) |
            df_b_filtered['WCS Số Kỳ Cụ Thể'].astype(str).str.lower().str.contains(kw, na=False)
        )
        matched_lscs = df_b_filtered[mask_kw]['lsc_norm'].unique()
        df_b_filtered = df_b_filtered[df_b_filtered['lsc_norm'].isin(matched_lscs)]

    ro_co_muc_claim_roi = set(df_bh_m[df_bh_m['Trạng Thái Chuẩn'].isin([TT_DA_DUYET, TT_CHUA_DUYET])]['lsc_norm'])
    df_tra_ve_thuc = df_b_filtered[df_b_filtered['Trạng Thái Chuẩn'] == TT_TRA_LAI].copy()
    df_chua_claim_thuc = df_b_filtered[(df_b_filtered['Trạng Thái Chuẩn'] == TT_CHUA_UP) & (~df_b_filtered['lsc_norm'].isin(ro_co_muc_claim_roi))].copy()
    df_duyet_chua_wcs = df_b_filtered[
        (df_b_filtered['Trạng Thái Chuẩn'] == TT_DA_DUYET) &
        (~df_b_filtered.apply(la_dong_khong_claim, axis=1)) &
        (df_b_filtered['WCS Số Kỳ Cụ Thể'].apply(lambda s: not bool(trich_xuat_ma_wcs(s))))
    ].copy()

    df_mask_do = pd.concat([df_tra_ve_thuc, df_chua_claim_thuc], ignore_index=True)
    df_mask_cho = df_b_filtered[df_b_filtered['Trạng Thái Chuẩn'] == TT_CHUA_DUYET]
    df_mask_ok = df_b_filtered[df_b_filtered['Trạng Thái Chuẩn'] == TT_DA_DUYET]

    cnt_b_ro_total = df_b_filtered['lsc_norm'].nunique()
    cnt_b_tra_ve = df_tra_ve_thuc['lsc_norm'].nunique()
    cnt_b_chua_claim = df_chua_claim_thuc['lsc_norm'].nunique()
    cnt_b_duyet_chua_wcs = df_duyet_chua_wcs['lsc_norm'].nunique()
    cnt_b_do = df_mask_do['lsc_norm'].nunique()
    cnt_b_cho = df_mask_cho['lsc_norm'].nunique()
    cnt_b_ok = df_mask_ok['lsc_norm'].nunique()

    tien_total = df_b_filtered['Tiền xưởng (DMS)'].apply(clean_num_bh).sum()
    tien_do = df_mask_do['Tiền xưởng (DMS)'].apply(clean_num_bh).sum()
    tien_cho = df_mask_cho.apply(lambda r: clean_num_bh(r.get('Tien_DXBH', 0)) or clean_num_bh(r.get('Tiền xưởng (DMS)', 0)), axis=1).sum() if not df_mask_cho.empty else 0.0
    tien_ok = df_mask_ok.apply(lambda r: clean_num_bh(r.get('Tien_WCS', 0)) or clean_num_bh(r.get('Tien_DXBH', 0)) or clean_num_bh(r.get('Tiền xưởng (DMS)', 0)), axis=1).sum() if not df_mask_ok.empty else 0.0

    kb1, kb2, kb3, kb4 = st.columns(4)
    with kb1:
        st.markdown(f"""<div class="kpi-card"><div class="kpi-accent" style="background:#3B82F6;"></div><div class="kpi-top"><span class="kpi-label">📌 Tổng RO Bảo Hành</span><span class="kpi-pill" style="background:#EFF6FF; color:#1D4ED8;">{len(df_b_filtered):,} mục</span></div><div class="kpi-value">{cnt_b_ro_total:,} RO</div><div class="kpi-money"><span>Giá trị DMS:</span><span>{format_vnd(tien_total)}</span></div></div>""", unsafe_allow_html=True)
    with kb2:
        st.markdown(f"""<div class="kpi-card"><div class="kpi-accent" style="background:#EF4444;"></div><div class="kpi-top"><span class="kpi-label">🔴 Trả Về / Chưa Upload</span><span class="kpi-pill" style="background:#FEE2E2; color:#B91C1C;">Cần xử lý</span></div><div class="kpi-value" style="color:#B91C1C;">{cnt_b_do:,} RO</div><div class="kpi-money"><span>Tiền chưa claim:</span><span style="color:#B91C1C;">{format_vnd(tien_do)}</span></div></div>""", unsafe_allow_html=True)
    with kb3:
        st.markdown(f"""<div class="kpi-card"><div class="kpi-accent" style="background:#0EA5E9;"></div><div class="kpi-top"><span class="kpi-label">🔵 Chưa Duyệt (Đang chờ)</span><span class="kpi-pill" style="background:#E0F2FE; color:#0369A1;">Cấp 1/2/3</span></div><div class="kpi-value" style="color:#0369A1;">{cnt_b_cho:,} RO</div><div class="kpi-money"><span>Giá trị chờ:</span><span>{format_vnd(tien_cho)}</span></div></div>""", unsafe_allow_html=True)
    with kb4:
        pct_ok = (cnt_b_ok / cnt_b_ro_total * 100) if cnt_b_ro_total > 0 else 0
        st.markdown(f"""<div class="kpi-card"><div class="kpi-accent" style="background:#10B981;"></div><div class="kpi-top"><span class="kpi-label">🟢 Đã Phê Duyệt</span><span class="kpi-pill" style="background:#DCFCE7; color:#15803D;">{pct_ok:.1f}% RO</span></div><div class="kpi-value" style="color:#15803D;">{cnt_b_ok:,} RO</div><div class="kpi-money"><span>Giá trị duyệt:</span><span style="color:#15803D;">{format_vnd(tien_ok)}</span></div></div>""", unsafe_allow_html=True)

    tong_ro_bar = max(cnt_b_ro_total, 1)
    w_ok = round(cnt_b_ok / tong_ro_bar * 100, 1)
    w_cho = round(cnt_b_cho / tong_ro_bar * 100, 1)
    w_do = round(cnt_b_do / tong_ro_bar * 100, 1)
    w_other = max(0.0, round(100 - w_ok - w_cho - w_do, 1))
    st.markdown(f"""<div class="progress-box"><div class="progress-header"><span>📈 Tiến Độ Hoàn Thiện Hồ Sơ Bảo Hành</span><span><span style="color:#15803D;">● Đã phê duyệt: {w_ok}%</span> &nbsp;|&nbsp; <span style="color:#0369A1;">● Chưa duyệt: {w_cho}%</span> &nbsp;|&nbsp; <span style="color:#B91C1C;">● Trả lại / Chưa up: {w_do}%</span> &nbsp;|&nbsp; <span style="color:#64748B;">● Bỏ qua: {w_other}%</span></span></div><div class="progress-track"><div style="width:{w_ok}%; background:#10B981;"></div><div style="width:{w_cho}%; background:#0EA5E9;"></div><div style="width:{w_do}%; background:#EF4444;"></div><div style="width:{w_other}%; background:#CBD5E1;"></div></div></div>""", unsafe_allow_html=True)

    t_tab_do, t_tab_xanh, t_tab_no_wcs, t_b_ro, t_b_split, t_b_detail, t_b_ignore, t_b_inv = st.tabs([
        f"🔴 Trả Lại ({cnt_b_tra_ve})",
        f"🔵 Chưa Up ĐXBH ({cnt_b_chua_claim})",
        f"⏳ Đã Duyệt Chưa WCS ({cnt_b_duyet_chua_wcs})",
        f"📋 Tất Cả LSC ({cnt_b_ro_total})",
        "🔄 Tách Đợt",
        "🔎 Chi Tiết Vật Tư",
        "⚪ Bỏ Qua",
        "🧾 Hóa Đơn NM"
    ])

    @st.fragment
    def render_tree_fragment(df_grouped, df_raw_all, empty_msg, tab_key):
        if df_grouped.empty:
            st.success(empty_msg)
            return
        c_search, c_t1, c_t2, c_t3 = st.columns([3.5, 2.5, 2.5, 1.5])
        with c_search:
            kw_tab = st.text_input("Tìm trong danh sách này:", placeholder="🔍 Nhập Biển số, LSC, mã PT, mô tả...", key=f"search_in_{tab_key}", label_visibility="collapsed")
        with c_t1:
            show_detail = st.toggle("📂 Bung chi tiết bậc thang", value=False, key=f"toggle_tree_{tab_key}")
        with c_t2:
            expand_full = st.toggle("⛶ Mở rộng chiều cao full", value=False, key=f"expand_full_{tab_key}")
        table_height = 820 if expand_full else 520

        df_grp_use = df_grouped.copy()
        if kw_tab.strip():
            kw_l = kw_tab.strip().lower()
            mask_p = (
                df_grp_use[col_b_ct_lsc].astype(str).str.lower().str.contains(kw_l, na=False) |
                df_grp_use['Biển số'].astype(str).str.lower().str.contains(kw_l, na=False) |
                df_grp_use['Cố vấn dịch vụ'].astype(str).str.lower().str.contains(kw_l, na=False)
            )
            mask_c = (
                df_raw_all[col_b_ct_mavt].astype(str).str.lower().str.contains(kw_l, na=False) |
                df_raw_all[col_b_mota].astype(str).str.lower().str.contains(kw_l, na=False)
            )
            lsc_from_c = set(df_raw_all[mask_c][col_b_ct_lsc].unique())
            df_grp_use = df_grp_use[mask_p | df_grp_use[col_b_ct_lsc].isin(lsc_from_c)].copy()

        if df_grp_use.empty:
            st.warning(f"Không tìm thấy lệnh nào khớp với từ khóa '{kw_tab}'.")
            return

        if not show_detail:
            df_g_show = df_grp_use.copy()
            df_g_show.insert(0, 'STT', range(1, len(df_g_show) + 1))
            cols_out = [c for c in ['STT', col_b_ct_lsc, 'Biển số', 'Cố vấn dịch vụ', 'Số mục', 'Tiền xưởng (no VAT)', 'Lý do / Trạng thái'] if c in df_g_show.columns]
            with c_t3:
                b_dl, m_dl, e_dl = to_excel_download(df_g_show[cols_out])
                st.download_button("📥 Xuất File", data=b_dl, file_name=f"baohanh_{tab_key}{e_dl}", mime=m_dl, use_container_width=True, key=f"dl_simple_{tab_key}")
            st_view = df_g_show[cols_out].style.map(to_mau_trang_thai, subset=['Lý do / Trạng thái']) if len(df_g_show) <= 2500 else df_g_show[cols_out]
            st.dataframe(
                st_view,
                use_container_width=True,
                hide_index=True,
                height=table_height,
                column_config={
                    "Biển số": st.column_config.TextColumn("Biển số", width="small"),
                    "Tiền xưởng (no VAT)": st.column_config.NumberColumn(format="%,d đ", width="medium"),
                }
            )
        else:
            rows_tree = []
            for stt_p, (_, r_p) in enumerate(df_grp_use.iterrows(), 1):
                lsc_val = r_p[col_b_ct_lsc]
                rows_tree.append({
                    'STT': str(stt_p),
                    'Lệnh sửa chữa / Chi tiết': str(lsc_val),
                    'Biển số': clean_text_strict(r_p.get('Biển số', '')),
                    'Cố vấn dịch vụ': r_p.get('Cố vấn dịch vụ', ''),
                    'Mã / Tên công việc & Phụ tùng': f"[TỔNG CỘNG {r_p.get('Số mục', 1)} MỤC]",
                    'Phân loại': 'Lệnh tổng',
                    'SL / Giờ': "",
                    'Tiền xưởng (no VAT)': r_p.get('Tiền xưởng (no VAT)', 0),
                    'Trạng thái': r_p.get('Lý do / Trạng thái', '')
                })
                for stt_c, (_, r_c) in enumerate(df_raw_all[df_raw_all[col_b_ct_lsc] == lsc_val].iterrows(), 1):
                    loai_c = str(r_c.get(col_b_ct_loai, '') or '')
                    rows_tree.append({
                        'STT': f"{stt_p}.{stt_c}",
                        'Lệnh sửa chữa / Chi tiết': f"↳ {clean_text_strict(r_c.get(col_b_ct_mavt, ''))}",
                        'Biển số': '',
                        'Cố vấn dịch vụ': '',
                        'Mã / Tên công việc & Phụ tùng': r_c.get(col_b_mota, ''),
                        'Phân loại': loai_c,
                        'SL / Giờ': format_sl_co_don_vi(r_c.get('SL_DMS', 0), loai_c),
                        'Tiền xưởng (no VAT)': r_c.get('Tiền xưởng (DMS)', 0),
                        'Trạng thái': r_c.get('Nhãn Trạng Thái', '')
                    })
            df_tree_view = pd.DataFrame(rows_tree)
            with c_t3:
                b_dl, m_dl, e_dl = to_excel_download(df_tree_view)
                st.download_button("📥 Xuất File", data=b_dl, file_name=f"baohanh_{tab_key}_chitiet{e_dl}", mime=m_dl, use_container_width=True, key=f"dl_tree_{tab_key}")
            st_view = df_tree_view.style.apply(style_bac_thang, axis=1) if len(df_tree_view) <= 2500 else df_tree_view
            st.dataframe(
                st_view,
                use_container_width=True,
                hide_index=True,
                height=table_height,
                column_config={
                    "Biển số": st.column_config.TextColumn("Biển số", width="small"),
                    "SL / Giờ": st.column_config.TextColumn("SL / Giờ", width="small"),
                    "Tiền xưởng (no VAT)": st.column_config.NumberColumn(format="%,d đ", width="medium"),
                }
            )

    with t_tab_do:
        if not df_tra_ve_thuc.empty:
            df_do_grp = df_tra_ve_thuc.groupby(['lsc_norm', col_b_ct_lsc], as_index=False).agg({
                'Biển số': 'first', 'Cố vấn dịch vụ': 'first', col_b_ct_mavt: 'count',
                'Tiền xưởng (DMS)': 'sum', 'Nhãn Trạng Thái': lambda x: " | ".join(sorted(set(x)))
            }).rename(columns={col_b_ct_mavt: 'Số mục', 'Tiền xưởng (DMS)': 'Tiền xưởng (no VAT)', 'Nhãn Trạng Thái': 'Lý do / Trạng thái'})
            render_tree_fragment(df_do_grp, df_bh_m, "🎉 Không có lệnh bị trả lại.", "tab_do")
        else:
            st.success("🎉 Không có lệnh bị trả lại.")

    with t_tab_xanh:
        if not df_chua_claim_thuc.empty:
            df_xanh_grp = df_chua_claim_thuc.groupby(['lsc_norm', col_b_ct_lsc], as_index=False).agg({
                'Biển số': 'first', 'Cố vấn dịch vụ': 'first', col_b_ct_mavt: 'count',
                'Tiền xưởng (DMS)': 'sum', 'Nhãn Trạng Thái': lambda x: " | ".join(sorted(set(x)))
            }).rename(columns={col_b_ct_mavt: 'Số mục', 'Tiền xưởng (DMS)': 'Tiền xưởng (no VAT)', 'Nhãn Trạng Thái': 'Lý do / Trạng thái'})
            render_tree_fragment(df_xanh_grp, df_bh_m, "🎉 Toàn bộ xe đã tạo đề xuất.", "tab_xanh")
        else:
            st.success("🎉 Toàn bộ xe đã tạo đề xuất.")

    with t_tab_no_wcs:
        if not df_duyet_chua_wcs.empty:
            df_nw_grp = df_duyet_chua_wcs.groupby(['lsc_norm', col_b_ct_lsc], as_index=False).agg({
                'Biển số': 'first', 'Cố vấn dịch vụ': 'first',
                'Ngày_Duyệt_Format': lambda x: ", ".join(sorted(set(str(v) for v in x if str(v).strip() not in ['Chưa duyệt', 'nan', 'None', '']))) or 'Chưa rõ',
                'WCS Số Kỳ Cụ Thể': lambda x: gop_wcs_khac_nhau(x, max_khac_nhau=3, an_khi_giong_nhau=False),
                'Ngày Kỳ Phê Duyệt': lambda x: " | ".join(sorted(set(str(v) for v in x if str(v).strip()))),
                col_b_ct_mavt: 'count', 'Tiền xưởng (DMS)': 'sum', 'Tien_DXBH': 'sum',
                'Nhãn Trạng Thái': lambda x: " | ".join(sorted(set(x)))
            }).rename(columns={col_b_ct_mavt: 'Số mục', 'Tiền xưởng (DMS)': 'Tiền xưởng (no VAT)', 'Tien_DXBH': 'Tiền ĐXBH (no VAT)', 'Ngày_Duyệt_Format': 'Ngày duyệt'})
            df_nw_grp.insert(0, 'STT', range(1, len(df_nw_grp) + 1))
            st.dataframe(df_nw_grp, use_container_width=True, hide_index=True, height=540, column_config={"Biển số": st.column_config.TextColumn("Biển số", width="small")})
        else:
            st.success("🎉 Tất cả lệnh đã phê duyệt đều đã có mã WCS.")

    with t_b_ro:
        if not df_b_filtered.empty:
            df_ro_grp = df_b_filtered.groupby(['lsc_norm', col_b_ct_lsc], as_index=False).agg({
                'Biển số': 'first', 'Cố vấn dịch vụ': 'first', 'Trạng thái DMS': 'first', 'Thời gian đóng LSC': 'first',
                'Ngày_Duyệt_Format': lambda x: ", ".join(sorted(set(str(v) for v in x if str(v).strip() not in ['Chưa duyệt', 'nan', 'None', '']))) or 'Chưa duyệt',
                'WCS Số Kỳ Cụ Thể': lambda x: gop_wcs_khac_nhau(x, max_khac_nhau=3, an_khi_giong_nhau=False),
                'Ngày Kỳ Phê Duyệt': lambda x: " | ".join(sorted(set(str(v) for v in x if str(v).strip()))),
                col_b_ct_mavt: 'count', 'Tiền xưởng (DMS)': 'sum', 'Tien_DXBH': 'sum',
                'Tien_WCS': lambda x: sum(clean_num_bh(v) for v in x),
                'Trạng Thái Chuẩn': lambda x: (
                    TT_DA_DUYET if TT_DA_DUYET in set(x)
                    else (TT_TRA_LAI if TT_TRA_LAI in set(x)
                    else (TT_CHUA_DUYET if TT_CHUA_DUYET in set(x)
                    else (TT_CHUA_UP if TT_CHUA_UP in set(x) else TT_BO_QUA)))
                )
            }).rename(columns={
                col_b_ct_mavt: 'Số mục (Part/Công)', 'Tiền xưởng (DMS)': 'Tổng tiền xưởng (no VAT)',
                'Tien_DXBH': 'Tiền ĐXBH (no VAT)', 'Tien_WCS': 'Tiền WCS duyệt (no VAT)', 'Ngày_Duyệt_Format': 'Ngày duyệt lệnh'
            })
            df_ro_grp['WCS Khác Nhau (2-3)'] = df_ro_grp['WCS Số Kỳ Cụ Thể'].apply(lambda s: gop_wcs_khac_nhau([s], max_khac_nhau=3, an_khi_giong_nhau=True))
            df_ro_grp.insert(0, 'STT', range(1, len(df_ro_grp) + 1))
            st_ro_view = df_ro_grp.style.map(to_mau_trang_thai, subset=['Trạng Thái Chuẩn']) if len(df_ro_grp) <= 2500 else df_ro_grp
            st.dataframe(st_ro_view, use_container_width=True, hide_index=True, height=580, column_config={"Biển số": st.column_config.TextColumn("Biển số", width="small")})
        else:
            st.info("Không có dữ liệu phù hợp.")

    with t_b_split:
        ro_b_split = df_bh_m.groupby(['lsc_norm', col_b_ct_lsc], as_index=False).agg({
            'Biển số': 'first', 'Cố vấn dịch vụ': 'first', col_b_ct_mavt: 'count',
            'Tien_WCS': lambda x: sum(1 for v in x if clean_num_bh(v) > 0),
            'Trạng Thái Chuẩn': lambda x: sum(1 for v in x if v == TT_CHUA_DUYET),
            'Tien_DXBH': 'sum'
        }).rename(columns={col_b_ct_mavt: 'Tổng số mục', 'Tien_WCS': 'Số mục đã chốt WCS', 'Trạng Thái Chuẩn': 'Số mục đang chờ duyệt', 'Tien_DXBH': 'Tổng tiền đề xuất'})
        df_sp = ro_b_split[(ro_b_split['Số mục đã chốt WCS'] > 0) & (ro_b_split['Số mục đang chờ duyệt'] > 0)].copy()
        if not df_sp.empty:
            st.dataframe(df_sp, use_container_width=True, hide_index=True)
        else:
            st.success("Không có lệnh nào bị treo duyệt tách đợt.")

    with t_b_detail:
        if not df_b_filtered.empty:
            c_dt1, c_dt2 = st.columns([7.5, 2.5])
            with c_dt1:
                an_bo_qua_dt = st.toggle("🙈 Ẩn dòng Bỏ qua / Không claim", value=False, key="toggle_hide_ignore_dt")
            with c_dt2:
                kw_dt = st.text_input("Lọc nhanh chi tiết:", placeholder="Mã VT, mô tả, RO...", key="kw_dt_fast", label_visibility="collapsed")

            df_dt = df_b_filtered.copy()
            if an_bo_qua_dt:
                df_dt = df_dt[~df_dt.apply(la_dong_khong_claim, axis=1)]
            if kw_dt.strip():
                k = kw_dt.strip().lower()
                df_dt = df_dt[
                    df_dt[col_b_ct_lsc].astype(str).str.lower().str.contains(k, na=False) |
                    df_dt[col_b_ct_mavt].astype(str).str.lower().str.contains(k, na=False) |
                    df_dt[col_b_mota].astype(str).str.lower().str.contains(k, na=False)
                ]

            df_dt['SL_DMS_STR'] = df_dt.apply(lambda r: format_sl_co_don_vi(r.get('SL_DMS', 0), r.get(col_b_ct_loai, '')), axis=1)
            df_dt['SL_WCS_STR'] = df_dt.apply(lambda r: format_sl_co_don_vi(r.get('SL_WCS', 0), r.get(col_b_ct_loai, '')), axis=1)
            df_dt.insert(0, 'STT', range(1, len(df_dt) + 1))
            cols_dt = [c for c in [
                'STT', col_b_ct_lsc, 'Biển số', 'Cố vấn dịch vụ', col_b_ct_mavt, col_b_mota, col_b_ct_loai,
                'SL_DMS_STR', 'SL_WCS_STR', 'Tiền xưởng (DMS)', 'Tien_WCS', 'Ngày_Duyệt_Format',
                'Ghi chú kiểm soát', 'WCS Số Kỳ Cụ Thể', 'Ngày Kỳ Phê Duyệt', 'Trạng Thái Chuẩn'
            ] if c in df_dt.columns]
            st_dt_view = df_dt[cols_dt].style.map(to_mau_trang_thai, subset=['Trạng Thái Chuẩn']) if len(df_dt) <= 2500 else df_dt[cols_dt]
            st.dataframe(st_dt_view, use_container_width=True, hide_index=True, height=580, column_config={
                "Biển số": st.column_config.TextColumn("Biển số", width="small"),
                "SL_DMS_STR": st.column_config.TextColumn("SL DMS", width="small"),
                "SL_WCS_STR": st.column_config.TextColumn("SL WCS", width="small"),
                "Tiền xưởng (DMS)": st.column_config.NumberColumn(format="%,d đ", width="medium"),
                "Tien_WCS": st.column_config.NumberColumn(format="%,d đ", width="medium"),
            })
        else:
            st.info("Không có dữ liệu chi tiết.")

    with t_b_ignore:
        st.markdown("#### ⚪ Chi Tiết Các Hạng Mục Bỏ Qua & Hãng Không Duyệt (Xưởng Tự Chịu)")
        c_in_ig, c_in_vt, c_btn_ig = st.columns([4.5, 3.0, 2.5])
        with c_in_ig:
            nhap_lsc_bo_qua = st.text_input("⚡ Nhập mã LSC:", placeholder="VD: C23401-WO-261010-0041", key="input_nhanh_bo_qua")
        with c_in_vt:
            nhap_vt_bo_qua = st.text_input("Mã phụ tùng/công (bỏ trống = cả lệnh):", placeholder="VD: FLU20050003", key="input_nhanh_vt_bo_qua")
        with c_btn_ig:
            st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
            if st.button("➕ Gán nhãn Bỏ Qua", type="primary", use_container_width=True):
                if nhap_lsc_bo_qua.strip():
                    key_lsc = norm_lsc_key(nhap_lsc_bo_qua)
                    key_vt = norm_lsc_key(nhap_vt_bo_qua) if nhap_vt_bo_qua.strip() else ""
                    mask_lsc = df_bh_m['lsc_norm'].astype(str).str.contains(key_lsc, na=False)
                    mask_target = (mask_lsc & (df_bh_m['mavt_norm'] == key_vt)) if key_vt else mask_lsc
                    if mask_target.any():
                        if key_vt:
                            for l_k, v_k in zip(df_bh_m.loc[mask_target, 'lsc_norm'], df_bh_m.loc[mask_target, 'mavt_norm']):
                                st.session_state.ds_bo_qua_pair.add((l_k, v_k))
                        else:
                            for m_norm in df_bh_m.loc[mask_target, 'lsc_norm'].unique():
                                st.session_state.ds_bo_qua.add(m_norm)
                        df_bh_m.loc[mask_target, 'Nhãn Trạng Thái'] = 'BỎ QUA (Không theo dõi)'
                        df_bh_m.loc[mask_target, 'WCS Số Kỳ Cụ Thể'] = ''
                        try:
                            luu_gsheet_bao_hanh_an_toan(df_bh_m)
                            st.session_state["gsheet_bh_cache_df"] = df_bh_m.copy()
                            st.toast("✅ Đã lưu trạng thái Bỏ Qua lên Google Sheets!", icon="🚀")
                        except Exception as e_save:
                            st.warning(f"Lưu bộ nhớ tạm: {e_save}")
                        st.rerun()
                    else:
                        st.error("❌ Không tìm thấy lệnh / mã phụ tùng tương ứng!")

        pair_mask = pd.Series([(l, v) in st.session_state.ds_bo_qua_pair for l, v in zip(df_bh_m['lsc_norm'], df_bh_m['mavt_norm'])], index=df_bh_m.index)
        df_b_ignored = df_bh_m[df_bh_m['lsc_norm'].isin(st.session_state.ds_bo_qua) | pair_mask | (df_bh_m['Trạng Thái Chuẩn'] == TT_BO_QUA)].copy()

        if not df_b_ignored.empty:
            df_b_ignored['_row_idx'] = df_b_ignored.index
            df_b_ignored['🗑️ Xóa'] = False
            df_b_ignored['SL_DMS_STR'] = df_b_ignored.apply(lambda r: format_sl_co_don_vi(r.get('SL_DMS', 0), r.get(col_b_ct_loai, '')), axis=1)
            df_b_ignored.insert(0, 'STT', range(1, len(df_b_ignored) + 1))
            cols_ig = [c for c in ['🗑️ Xóa', '_row_idx', 'STT', col_b_ct_lsc, 'Biển số', 'Cố vấn dịch vụ', col_b_ct_loai, col_b_ct_mavt, col_b_mota, 'SL_DMS_STR', 'Tiền xưởng (DMS)', 'Nguồn nhãn', 'Nhãn Trạng Thái'] if c in df_b_ignored.columns]
            edited_ig = st.data_editor(
                df_b_ignored[cols_ig],
                use_container_width=True,
                hide_index=True,
                height=500,
                key="editor_bo_qua_thung_rac",
                column_config={
                    "🗑️ Xóa": st.column_config.CheckboxColumn("🗑️ Xóa", width="small"),
                    "_row_idx": None,
                    "Biển số": st.column_config.TextColumn("Biển số", width="small", disabled=True),
                    "SL_DMS_STR": st.column_config.TextColumn("SL / Giờ", width="small", disabled=True),
                    "Tiền xưởng (DMS)": st.column_config.NumberColumn("Tiền xưởng (no VAT)", format="%,d đ", width="medium", disabled=True),
                }
            )
            rows_to_restore = edited_ig[edited_ig['🗑️ Xóa'] == True]
            if st.button(f"🗑️ Gỡ {len(rows_to_restore)} dòng khỏi Bỏ Qua", disabled=rows_to_restore.empty):
                for _, r_del in rows_to_restore.iterrows():
                    r_idx = int(r_del['_row_idx'])
                    if r_idx not in df_bh_m.index:
                        continue
                    l_norm = df_bh_m.at[r_idx, 'lsc_norm']
                    v_norm = df_bh_m.at[r_idx, 'mavt_norm']
                    st.session_state.ds_bo_qua.discard(l_norm)
                    st.session_state.ds_bo_qua_pair.discard((l_norm, v_norm))
                    tien_wcs = clean_num_bh(df_bh_m.at[r_idx, 'Tien_WCS'])
                    ngay_d = str(df_bh_m.at[r_idx, 'Ngày_Duyệt_Format'])
                    if tien_wcs > 0:
                        df_bh_m.at[r_idx, 'Nhãn Trạng Thái'] = 'ĐÃ DUYỆT (Chốt Bảng Kê WCS)'
                    elif ngay_d and ngay_d not in ['Chưa duyệt', '']:
                        ky_t = tinh_ky_quyet_toan_bh(ngay_d.split(',')[0].strip())
                        df_bh_m.at[r_idx, 'Nhãn Trạng Thái'] = f"ĐÃ DUYỆT CỔNG ({chuan_hoa_ky_thang(ky_t)})"
                    else:
                        df_bh_m.at[r_idx, 'Nhãn Trạng Thái'] = 'CHƯA UP ĐỀ XUẤT BẢO HÀNH'
                df_bh_m['WCS Số Kỳ Cụ Thể'] = df_bh_m.apply(_cap_nhat_ky_neu_bi_sai, axis=1)
                try:
                    luu_gsheet_bao_hanh_an_toan(df_bh_m)
                    st.session_state["gsheet_bh_cache_df"] = df_bh_m.copy()
                except Exception as e_save:
                    st.warning(f"Lưu bộ nhớ tạm: {e_save}")
                st.rerun()
        else:
            st.info("Chưa có hạng mục nào trong danh sách Bỏ qua.")

    with t_b_inv:
        df_inv = df_b_filtered[~df_b_filtered.apply(la_dong_khong_claim, axis=1)].copy()
        if not df_inv.empty:
            df_inv_sum = df_inv.groupby(['lsc_norm', col_b_ct_lsc], as_index=False).agg({
                'Biển số': 'first', 'Cố vấn dịch vụ': 'first',
                'WCS Số Kỳ Cụ Thể': lambda x: gop_wcs_khac_nhau(x, max_khac_nhau=3, an_khi_giong_nhau=False),
                'Ngày Kỳ Phê Duyệt': lambda x: " | ".join(sorted(set(str(v) for v in x if str(v).strip()))),
                col_b_ct_mavt: 'count',
                'Tien_WCS': lambda x: sum(clean_num_bh(v) for v in x),
                'Tien_DXBH': 'sum',
                'Số HĐ': lambda x: next((clean_text_strict(v) for v in x if clean_text_strict(v)), ''),
                'Ngày HĐ': lambda x: next((clean_text_strict(v) for v in x if clean_text_strict(v)), ''),
            })
            df_inv_sum['Tiền Quyết Toán'] = df_inv_sum.apply(lambda r: r['Tien_WCS'] or r['Tien_DXBH'] or master_bh_lookup.get(r['lsc_norm'], {}).get('tien_bh', 0), axis=1)
            df_inv_sum.insert(0, 'STT', range(1, len(df_inv_sum) + 1))
            edited_inv = st.data_editor(
                df_inv_sum,
                use_container_width=True,
                hide_index=True,
                height=520,
                key=f"editor_hoa_don_bh_{sel_b_ky}",
                column_config={
                    "Biển số": st.column_config.TextColumn("Biển số", width="small", disabled=True),
                    "Tiền Quyết Toán": st.column_config.NumberColumn(format="%,d đ", width="medium", disabled=True),
                }
            )
            if st.button("☁️ Lưu Hóa Đơn Lên Sheets", type="primary"):
                map_shd = edited_inv.set_index(col_b_ct_lsc)['Số HĐ'].to_dict()
                map_nhd = edited_inv.set_index(col_b_ct_lsc)['Ngày HĐ'].to_dict()
                for idx_r, r_val in df_bh_m.iterrows():
                    lsc_k = r_val.get(col_b_ct_lsc)
                    if lsc_k in map_shd and str(map_shd[lsc_k]).strip():
                        df_bh_m.at[idx_r, 'Số HĐ'] = clean_text_strict(map_shd[lsc_k])
                        df_bh_m.at[idx_r, 'Ngày HĐ'] = clean_text_strict(map_nhd.get(lsc_k, ''))
                luu_gsheet_bao_hanh_an_toan(df_bh_m)
                st.session_state["gsheet_bh_cache_df"] = df_bh_m.copy()
                st.success("✅ Đã lưu Số HĐ lên Google Sheets!")
                st.rerun()
        else:
            st.info("Không có dữ liệu hóa đơn cho kỳ này.")
else:
    st.info("👈 Chưa có dữ liệu trên `ChiTiet_BaoHanh`. Hãy mở Sidebar bên trái để nạp tệp.")
