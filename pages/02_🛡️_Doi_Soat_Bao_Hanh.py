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
    layout="wide"
)

st.title("🛡️ Kiểm Soát Đề Xuất Bảo Hành & Quyết Toán VinFast")
st.caption("☁️ Kết nối trực tiếp Google Sheets: **VinFast_Master_Database**.")

conn = st.connection("gsheets", type=GSheetsConnection)

def doc_file_linh_hoat(file_obj):
    """Tự động nhận diện bảng mã (UTF-8, UTF-16, CP1252, Latin1) hoặc định dạng Excel"""
    if file_obj is None:
        return pd.DataFrame()
    
    file_name = file_obj.name.lower()
    raw_bytes = file_obj.getvalue()

    if file_name.endswith(('.xlsx', '.xls')):
        try:
            return pd.read_excel(io.BytesIO(raw_bytes))
        except Exception:
            pass

    # Thử đọc lần lượt các bảng mã CSV phổ biến xuất ra từ cổng VinFast / Excel
    encodings = ['utf-8-sig', 'utf-8', 'utf-16', 'utf-16le', 'utf-16be', 'cp1252', 'latin1']
    for enc in encodings:
        try:
            # Thử tự động nhận diện dấu phân cách (, hoặc ; hoặc tab)
            df = pd.read_csv(io.BytesIO(raw_bytes), encoding=enc, sep=None, engine='python')
            if df is not None and not df.empty:
                return df
        except Exception:
            try:
                df = pd.read_csv(io.BytesIO(raw_bytes), encoding=enc, low_memory=False)
                if df is not None and not df.empty:
                    return df
            except Exception:
                continue

    # Trường hợp file thực chất là .xlsx nhưng bị lưu dưới đuôi .csv
    try:
        return pd.read_excel(io.BytesIO(raw_bytes))
    except Exception as e:
        raise ValueError(f"Không thể đọc được định dạng tệp '{file_obj.name}'. Chi tiết: {e}")

def norm_lsc_key(val):
    if pd.isna(val) or val is None:
        return ""
    s = str(val).split('(')[0].strip().upper()
    return re.sub(r'[^A-Z0-9]', '', s)

def clean_num_bh(val):
    if pd.isna(val) or val is None:
        return 0.0
    s = str(val).replace(',', '').replace(' ', '').replace('đ', '').strip()
    try:
        return float(s)
    except Exception:
        return 0.0

def kiem_tra_sau_29082026_bh(lsc_str, ngay_str=""):
    m = re.search(r'WO-(\d{6})-', str(lsc_str).upper())
    if m:
        try:
            return int(m.group(1)) >= 260829
        except Exception:
            pass
    if pd.notna(ngay_str) and str(ngay_str).strip():
        dt = pd.to_datetime(ngay_str, errors='coerce', dayfirst=True)
        if pd.notna(dt):
            return dt >= pd.Timestamp("2026-08-29")
    return True

def tinh_ky_quyet_toan_bh(ngay_val):
    """Tính chu kỳ 23-22: Từ 29/08/2026 trở đi tối thiểu là Kỳ Tháng 09/2026"""
    if pd.isna(ngay_val) or not str(ngay_val).strip():
        return "Chưa duyệt"
    dt = pd.to_datetime(ngay_val, errors='coerce')
    if pd.isna(dt):
        return "Chưa duyệt"
    if dt < pd.Timestamp("2026-08-29"):
        return "Chưa duyệt"
    
    if dt.day <= 22:
        thang = dt.month
        nam = dt.year
    else:
        if dt.month == 12:
            thang = 1
            nam = dt.year + 1
        else:
            thang = dt.month + 1
            nam = dt.year
            
    if nam < 2026 or (nam == 2026 and thang < 9):
        thang = 9
        nam = 2026
        
    return f"Kỳ Tháng {thang:02d}/{nam}"

def xoa_sach_emoji(val):
    """Làm sạch emoji khi đẩy dữ liệu lên Google Sheets"""
    if pd.isna(val) or val is None:
        return ""
    s = str(val)
    return re.sub(r'[🔴🔵🟢⚪⏳⌛🚨💡🛠️🧾📋🔄🔎📌🚗🚕❌⚠️✅🔻]', '', s).strip()

def luu_gsheet_bao_hanh_an_toan(df_target):
    """Loại bỏ cột tạm và chuẩn hóa kiểu dữ liệu trước khi lưu lên ChiTiet_BaoHanh"""
    df_save = df_target.copy()
    cols_bo_qua = ['lsc_norm', 'mavt_norm', 'is_PDI']
    df_save = df_save.drop(columns=[c for c in cols_bo_qua if c in df_save.columns])
    for c_num in ['SL_DMS', 'SL_WCS', 'Tiền xưởng (DMS)', 'Tien_DXBH', 'Tien_WCS']:
        if c_num in df_save.columns:
            df_save[c_num] = pd.to_numeric(df_save[c_num], errors='coerce').fillna(0.0)
    for c_txt in df_save.select_dtypes(include='object').columns:
        df_save[c_txt] = df_save[c_txt].fillna('').astype(str).apply(xoa_sach_emoji)
    conn.update(worksheet="ChiTiet_BaoHanh", data=df_save)

def to_mau_trang_thai(val):
    s = str(val).lower()
    if ('trả về' in s or 'chưa upload' in s or 'chưa đề xuất' in s) and not any(k in s for k in ['bỏ qua', 'không duyệt', 'từ chối', 'không claim']):
        return 'background-color: #ffebee; color: #c62828; font-weight: bold;'
    elif any(k in s for k in ['chờ', 'hậu kiểm', 'chờ duyệt']) and not any(k in s for k in ['bỏ qua', 'không duyệt', 'từ chối', 'không claim']):
        return 'background-color: #e3f2fd; color: #1565c0; font-weight: bold;'
    return ''

def style_bac_thang(row):
    """Tô màu bậc thang: Dòng lệnh chính tô vàng nổi bật, dòng con giữ màu nhẹ"""
    cap = row.get('Cấp', '')
    if cap == 'CHA':
        return ['background-color: #fff9c4; font-weight: bold;' for _ in row]
    else:
        return ['color: #555555;' for _ in row]

if "ds_bo_qua" not in st.session_state:
    st.session_state.ds_bo_qua = set()

# ĐỌC MASTERDATA LÀM DỮ LIỆU ĐỒNG BỘ CHÉO
@st.cache_data(ttl=60)
def lay_du_lieu_master_data():
    try:
        df_m = conn.read(worksheet="MasterData", ttl=60)
        if df_m is not None and not df_m.empty:
            df_m.columns = [str(c).strip() for c in df_m.columns]
            col_lsc = next((c for c in df_m.columns if any(k in c.lower() for k in ['lệnh sửa chữa', 'lsc', 'wo'])), 'Số lệnh sửa chữa')
            df_m['lsc_norm'] = df_m[col_lsc].apply(norm_lsc_key)
            return df_m
    except Exception:
        pass
    return pd.DataFrame()

df_master_ref = lay_du_lieu_master_data()
df_bh_active = None
is_bh_from_gsheets = False

with st.expander("📥 Nạp Tệp Dữ Liệu Đối Soát (Chỉ cần nạp 2 tệp số 2 & 3 là chạy mượt mà)", expanded=True):
    st.info("💡 **Gợi ý:** Chỉ cần nạp **2 tệp cốt lõi (Chi tiết lệnh + Cổng ĐXBH)** là hệ thống tự chạy đối soát và lấy thông tin xe từ MasterData.")
    c_up1, c_up2 = st.columns(2)
    with c_up1:
        up_bh_db = st.file_uploader("1. Database Tổng (Tùy chọn - nếu không có sẽ tự lấy từ MasterData):", type=['csv', 'xlsx', 'xls'], key="bh_up_db")
        up_bh_ct = st.file_uploader("2. Chi Tiết Lệnh DMS (Bắt buộc - chitietlenh.csv):", type=['csv', 'xlsx', 'xls'], key="bh_up_ct")
    with c_up2:
        up_bh_dx = st.file_uploader("3. Cổng Đề Xuất BH (Bắt buộc - dexuatbaohanh.csv):", type=['csv', 'xlsx', 'xls'], key="bh_up_dx")
        up_bh_wcs = st.file_uploader("4. Bảng Kê Nhà Máy Duyệt (Tùy chọn khi có WCS):", type=['xlsx', 'xls', 'csv'], key="bh_up_wcs")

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

        df_b_w['SL_DMS'] = df_b_w[col_b_ct_sl].apply(clean_num_bh)
        df_b_w['TienCong_DMS'] = df_b_w[col_b_ct_tien_nc].apply(clean_num_bh)
        df_b_w['Tiền xưởng (DMS)'] = df_b_w.apply(
            lambda r: clean_num_bh(r.get(col_b_ct_tien_pt, 0)) if clean_num_bh(r.get(col_b_ct_tien_pt, 0)) > 0 else clean_num_bh(r.get(col_b_ct_tien_nc, 0)), axis=1
        )

        col_b_dx_sl = next((c for c in df_b_dx.columns if 'số lượng' in c.lower()), 'Số lượng/số giờ thực tế')
        col_b_dx_tien = next((c for c in df_b_dx.columns if 'tổng số tiền' in c.lower()), 'Tổng số tiền')
        col_b_dx_so_dx = next((c for c in df_b_dx.columns if 'số đề xuất' in c.lower()), 'Số đề xuất bảo hành')
        col_b_dx_tt = next((c for c in df_b_dx.columns if 'trạng thái' in c.lower() and 'phê duyệt' not in c.lower()), 'Trạng thái')
        col_b_dx_ngay_pd = next((c for c in df_b_dx.columns if 'ngày phê duyệt' in c.lower()), 'Ngày phê duyệt')

        if col_b_dx_so_dx not in df_b_dx.columns:
            df_b_dx[col_b_dx_so_dx] = ""
        if col_b_dx_tt not in df_b_dx.columns:
            df_b_dx[col_b_dx_tt] = ""
        if col_b_dx_ngay_pd not in df_b_dx.columns:
            df_b_dx[col_b_dx_ngay_pd] = ""

        df_b_dx['SL_DXBH'] = df_b_dx[col_b_dx_sl].apply(clean_num_bh) if col_b_dx_sl in df_b_dx.columns else 0.0
        df_b_dx['Tien_DXBH'] = df_b_dx[col_b_dx_tien].apply(clean_num_bh) if col_b_dx_tien in df_b_dx.columns else 0.0
        df_b_dx['Kỳ_Tính_Toán_DXBH'] = df_b_dx[col_b_dx_ngay_pd].apply(tinh_ky_quyet_toan_bh)
        df_b_dx['Ngày_Duyệt_Format'] = pd.to_datetime(df_b_dx[col_b_dx_ngay_pd], errors='coerce').dt.strftime('%d/%m/%Y %H:%M').fillna('Chưa duyệt')

        df_b_dx_sub = df_b_dx.groupby(['lsc_norm', 'mavt_norm'], as_index=False).agg({
            col_b_dx_so_dx: lambda x: ", ".join(sorted(set(str(v).strip() for v in x if pd.notna(v) and str(v).strip()))),
            col_b_dx_tt: lambda x: " | ".join(sorted(set(str(v).strip() for v in x if pd.notna(v) and str(v).strip()))),
            'Ngày_Duyệt_Format': lambda x: ", ".join(sorted(set(str(v) for v in x if v != 'Chưa duyệt'))) if any(v != 'Chưa duyệt' for v in x) else 'Chưa duyệt',
            'Kỳ_Tính_Toán_DXBH': lambda x: ", ".join(sorted(set(str(v) for v in x if v != 'Chưa duyệt'))) if any(v != 'Chưa duyệt' for v in x) else 'Chưa duyệt',
            'SL_DXBH': 'sum',
            'Tien_DXBH': 'sum'
        })
        df_b_merged = pd.merge(df_b_w, df_b_dx_sub, on=['lsc_norm', 'mavt_norm'], how='left')

        ky_wcs_ten_txt = ""
        if up_bh_wcs:
            if up_bh_wcs.name.lower().endswith(('.xlsx', '.xls')):
                xls_w = pd.ExcelFile(io.BytesIO(up_bh_wcs.getvalue()))
                sheet_w_target = 'Chi tiết_Đối soát' if 'Chi tiết_Đối soát' in xls_w.sheet_names else xls_w.sheet_names[0]
                df_b_wcs_raw = pd.read_excel(xls_w, sheet_name=sheet_w_target)
            else:
                df_b_wcs_raw = doc_file_linh_hoat(up_bh_wcs)
            df_b_wcs_raw.columns = [str(c).strip() for c in df_b_wcs_raw.columns]

            col_wcs_wo = next((c for c in df_b_wcs_raw.columns if c.upper() == 'WO' or 'lệnh' in c.lower()), 'WO')
            col_wcs_mat = next((c for c in df_b_wcs_raw.columns if 'material1' in c.lower() or 'mã' in c.lower()), 'Material1')
            col_wcs_sl = next((c for c in df_b_wcs_raw.columns if c.upper() == 'SL' or 'số lượng' in c.lower()), 'SL')
            col_wcs_amt = next((c for c in df_b_wcs_raw.columns if 'amount' in c.lower() or 'tiền' in c.lower()), 'Amount')
            col_wcs_bk = next((c for c in df_b_wcs_raw.columns if 'số bảng kê' in c.lower() or 'mã đl' in c.lower() or 'wcs' in c.lower()), 'Mã ĐL & Số bảng kê')

            df_b_wcs_raw['lsc_norm'] = df_b_wcs_raw[col_wcs_wo].apply(norm_lsc_key)
            df_b_wcs_raw['mavt_norm'] = df_b_wcs_raw[col_wcs_mat].apply(norm_lsc_key)
            df_b_wcs_raw['SL_WCS'] = df_b_wcs_raw[col_wcs_sl].apply(clean_num_bh) if col_wcs_sl in df_b_wcs_raw.columns else 0.0
            df_b_wcs_raw['Tien_WCS'] = df_b_wcs_raw[col_wcs_amt].apply(clean_num_bh) if col_wcs_amt in df_b_wcs_raw.columns else 0.0

            def parse_ten_bang_ke(val_bk):
                s_bk = str(val_bk).strip()
                if not s_bk or s_bk.lower() in ['nan', 'none']:
                    return ""
                m_ky = re.search(r'WCS-(\d{2})-(\d{2})-(\d{4})', s_bk)
                if m_ky:
                    return f"Bảng kê {s_bk} (Kỳ {int(m_ky.group(3)):02d} - Tháng {m_ky.group(2)}/20{m_ky.group(1)})"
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
                'Kỳ_WCS_Duyệt': lambda x: " | ".join(sorted(set(str(v) for v in x if v)))
            })
            df_b_merged = pd.merge(df_b_merged, df_b_wcs_sub, on=['lsc_norm', 'mavt_norm'], how='left')
        else:
            df_b_merged['SL_WCS'] = np.nan
            df_b_merged['Tien_WCS'] = np.nan
            df_b_merged['Kỳ_WCS_Duyệt'] = ""

        if not df_b_db.empty:
            df_b_db_info = df_b_db[['lsc_norm'] + [c for c in [col_b_bs, col_b_cv, col_b_tg, col_b_sk] if c in df_b_db.columns]].drop_duplicates(subset=['lsc_norm']).copy()
            if 'Biển số' not in df_b_merged.columns and col_b_bs in df_b_db_info.columns:
                df_b_merged['Biển số'] = df_b_merged['lsc_norm'].map(df_b_db_info.set_index('lsc_norm')[col_b_bs].to_dict()).fillna('')
            if 'Cố vấn dịch vụ' not in df_b_merged.columns and col_b_cv in df_b_db_info.columns:
                df_b_merged['Cố vấn dịch vụ'] = df_b_merged['lsc_norm'].map(df_b_db_info.set_index('lsc_norm')[col_b_cv].to_dict()).fillna('')
            if 'Thời gian đóng LSC' not in df_b_merged.columns and col_b_tg in df_b_db_info.columns:
                df_b_merged['Thời gian đóng LSC'] = df_b_merged['lsc_norm'].map(df_b_db_info.set_index('lsc_norm')[col_b_tg].to_dict()).fillna('')
            if 'Số khung' not in df_b_merged.columns and col_b_sk in df_b_db_info.columns:
                df_b_merged['Số khung'] = df_b_merged['lsc_norm'].map(df_b_db_info.set_index('lsc_norm')[col_b_sk].to_dict()).fillna('')

        for col_extra in ['Biển số', 'Cố vấn dịch vụ', 'Thời gian đóng LSC', 'Số khung']:
            if col_extra not in df_b_merged.columns:
                df_b_merged[col_extra] = ''

        def dinh_danh_ky_cu_the_bh(r):
            if pd.notna(r.get('Tien_WCS')) and clean_num_bh(r.get('Tien_WCS')) > 0:
                val_ky_wcs = str(r.get('Kỳ_WCS_Duyệt', '')).strip()
                return val_ky_wcs if val_ky_wcs else ky_wcs_ten_txt
            ky_dx = str(r.get('Kỳ_Tính_Toán_DXBH', 'Chưa duyệt')).strip()
            if ky_dx and ky_dx != 'Chưa duyệt':
                m_t = re.search(r'Tháng \d{1,2}/\d{4}', ky_dx)
                t_str = m_t.group(0) if m_t else ky_dx
                return f"Cổng VF ({t_str} - Chờ WCS)"
            return "Chưa duyệt"

        df_b_merged['WCS Số Kỳ Cụ Thể'] = df_b_merged.apply(dinh_danh_ky_cu_the_bh, axis=1)

        ro_da_tung_claim_set = set(df_b_merged[df_b_merged[col_b_dx_so_dx].notna() & (df_b_merged[col_b_dx_so_dx].astype(str).str.strip() != '')]['lsc_norm'])

        def gan_nhan_chuyen_sau_bh(r):
            lsc = r.get('lsc_norm')
            if lsc in st.session_state.ds_bo_qua:
                return "⚪ BỎ QUA"
            
            tt_dx = str(r.get(col_b_dx_tt, '')).strip()
            tt_lower = tt_dx.lower()
            
            if any(k in tt_lower for k in ['không duyệt', 'từ chối', 'bỏ qua']):
                return f"⚪ {tt_dx.upper()}"
            
            if pd.isna(r.get(col_b_dx_so_dx)) or not str(r.get(col_b_dx_so_dx)).strip():
                if lsc in ro_da_tung_claim_set:
                    return "⚪ KHÔNG CLAIM (Xưởng tự chịu)"
                return "🔴 CHƯA UPLOAD ĐỀ XUẤT"

            if 'trả về' in tt_lower:
                return f"🔴 {tt_dx.upper()}"
            if pd.notna(r.get('Tien_WCS')) and clean_num_bh(r.get('Tien_WCS')) > 0:
                return "🟢 ĐÃ DUYỆT (Chốt Bảng Kê WCS)"
            if "cấp 3" in tt_lower and "chờ" in tt_lower:
                return "🔵 Chờ phê duyệt cấp 3"
            if "cấp 2" in tt_lower and "chờ" in tt_lower:
                return "🔵 Chờ phê duyệt cấp 2"
            if "cấp 1" in tt_lower and "chờ" in tt_lower:
                return "🔵 Chờ phê duyệt cấp 1"
            if "hậu kiểm" in tt_lower:
                return "🔵 Chờ hậu kiểm"
            if tt_lower == "phê duyệt" or ("phê duyệt" in tt_lower and "chờ" not in tt_lower):
                ky_tinh = str(r.get('Kỳ_Tính_Toán_DXBH', 'Chưa duyệt'))
                m_t = re.search(r'Tháng \d{1,2}/\d{4}', ky_tinh)
                t_str = m_t.group(0) if m_t else ky_tinh
                return f"🟢 ĐÃ DUYỆT CỔNG ({t_str})"
            return f"🔵 {tt_dx}"

        df_b_merged['Nhãn Trạng Thái'] = df_b_merged.apply(gan_nhan_chuyen_sau_bh, axis=1)
        df_bh_active = df_b_merged.copy()

        hash_str = f"{len(df_b_ct)}_{len(df_b_dx)}_{up_bh_wcs.name if up_bh_wcs else 'no_wcs'}"
        current_bh_hash = hashlib.md5(hash_str.encode()).hexdigest()

        if "last_bh_sync_hash" not in st.session_state:
            st.session_state.last_bh_sync_hash = ""

        if st.session_state.last_bh_sync_hash != current_bh_hash:
            try:
                with st.spinner("⏳ Đang lưu kho vào sheet ChiTiet_BaoHanh..."):
                    cols_bh_sync = [
                        col_b_ct_lsc, 'Biển số', 'Số khung', 'Cố vấn dịch vụ', 'Trạng thái DMS', 'Thời gian đóng LSC',
                        col_b_ct_loai, col_b_ct_mavt, col_b_mota, 'SL_DMS', 'SL_WCS',
                        'Tiền xưởng (DMS)', 'Tien_DXBH', 'Tien_WCS',
                        'Ngày_Duyệt_Format', 'WCS Số Kỳ Cụ Thể', 'Kỳ_Tính_Toán_DXBH', 'Nhãn Trạng Thái', col_b_dx_so_dx
                    ]
                    cols_valid_sync = [c for c in cols_bh_sync if c in df_b_merged.columns]
                    luu_gsheet_bao_hanh_an_toan(df_b_merged[cols_valid_sync])
                    st.session_state.last_bh_sync_hash = current_bh_hash
                    st.toast("✅ Đã cập nhật xong sheet ChiTiet_BaoHanh!", icon="🚀")
            except Exception as e_gs_bh:
                st.warning(f"⚠️ Chưa ghi được lên Google Sheets: {e_gs_bh}")

    except Exception as e_proc_bh:
        st.error(f"❌ Có lỗi khi phân tích: {str(e_proc_bh)}")

elif df_bh_active is None:
    try:
        with st.spinner("🔄 Đang tải từ sheet ChiTiet_BaoHanh..."):
            df_bh_from_gsheet = conn.read(worksheet="ChiTiet_BaoHanh", ttl=0)
            if df_bh_from_gsheet is not None and not df_bh_from_gsheet.empty:
                df_bh_active = df_bh_from_gsheet.copy()
                df_bh_active.columns = [str(c).strip() for c in df_bh_active.columns]
                is_bh_from_gsheets = True
                
                col_b_ct_lsc = next((c for c in df_bh_active.columns if 'lệnh sửa chữa' in c.lower()), 'Lệnh sửa chữa')
                col_b_ct_mavt = next((c for c in df_bh_active.columns if 'mã sản phẩm' in c.lower() or 'mã vật tư' in c.lower()), 'Mã sản phẩm')
                col_b_mota = next((c for c in df_bh_active.columns if 'mô tả sản phẩm' in c.lower()), 'Mô tả sản phẩm')
                col_b_ct_loai = next((c for c in df_bh_active.columns if 'loại sản phẩm' in c.lower()), 'Loại sản phẩm')
                
                df_bh_active['lsc_norm'] = df_bh_active[col_b_ct_lsc].apply(norm_lsc_key)

                if not df_master_ref.empty and 'lsc_norm' in df_master_ref.columns:
                    df_m_unique = df_master_ref.drop_duplicates(subset=['lsc_norm'])
                    map_bs = df_m_unique.set_index('lsc_norm')['Biển số'].to_dict() if 'Biển số' in df_m_unique.columns else {}
                    map_cv = df_m_unique.set_index('lsc_norm')['Cố vấn dịch vụ'].to_dict() if 'Cố vấn dịch vụ' in df_m_unique.columns else {}
                    map_tt = df_m_unique.set_index('lsc_norm')['Trạng thái'].to_dict() if 'Trạng thái' in df_m_unique.columns else {}
                    map_tg = df_m_unique.set_index('lsc_norm')['Thời gian đóng LSC'].to_dict() if 'Thời gian đóng LSC' in df_m_unique.columns else {}

                    if 'Biển số' not in df_bh_active.columns or df_bh_active['Biển số'].dropna().empty:
                        df_bh_active['Biển số'] = df_bh_active['lsc_norm'].map(map_bs).fillna('')
                    if 'Cố vấn dịch vụ' not in df_bh_active.columns or df_bh_active['Cố vấn dịch vụ'].dropna().empty:
                        df_bh_active['Cố vấn dịch vụ'] = df_bh_active['lsc_norm'].map(map_cv).fillna('')
                    if 'Trạng thái DMS' not in df_bh_active.columns:
                        df_bh_active['Trạng thái DMS'] = df_bh_active['lsc_norm'].map(map_tt).fillna('Đã đóng')
                    if 'Thời gian đóng LSC' not in df_bh_active.columns:
                        df_bh_active['Thời gian đóng LSC'] = df_bh_active['lsc_norm'].map(map_tg).fillna('')

                if 'Trạng thái DMS' not in df_bh_active.columns:
                    df_bh_active['Trạng thái DMS'] = 'Đã đóng'
                if 'WCS Số Kỳ Cụ Thể' not in df_bh_active.columns:
                    df_bh_active['WCS Số Kỳ Cụ Thể'] = 'Chưa duyệt'
                if 'Kỳ_Tính_Toán_DXBH' not in df_bh_active.columns:
                    col_ngay_pd_old = next((c for c in df_bh_active.columns if 'phê duyệt' in c.lower() and 'ngày' in c.lower()), None)
                    df_bh_active['Kỳ_Tính_Toán_DXBH'] = df_bh_active[col_ngay_pd_old].apply(tinh_ky_quyet_toan_bh) if col_ngay_pd_old else 'Chưa duyệt'
                if 'Nhãn Trạng Thái' not in df_bh_active.columns:
                    col_tt_old = next((c for c in df_bh_active.columns if 'trạng thái' in c.lower()), None)
                    df_bh_active['Nhãn Trạng Thái'] = df_bh_active[col_tt_old].fillna('Chưa duyệt') if col_tt_old else 'Chưa duyệt'
                if 'Ngày_Duyệt_Format' not in df_bh_active.columns:
                    col_ngay_pd_old = next((c for c in df_bh_active.columns if 'phê duyệt' in c.lower() and 'ngày' in c.lower()), None)
                    df_bh_active['Ngày_Duyệt_Format'] = pd.to_datetime(df_bh_active[col_ngay_pd_old], errors='coerce').dt.strftime('%d/%m/%Y %H:%M').fillna('Chưa duyệt') if col_ngay_pd_old else 'Chưa duyệt'
                if 'Tiền xưởng (DMS)' not in df_bh_active.columns:
                    df_bh_active['Tiền xưởng (DMS)'] = 0.0
                if 'Tien_DXBH' not in df_bh_active.columns:
                    col_t_dx = next((c for c in df_bh_active.columns if 'claim' in c.lower() or 'tiền' in c.lower()), None)
                    df_bh_active['Tien_DXBH'] = df_bh_active[col_t_dx].apply(clean_num_bh) if col_t_dx else 0.0
                if 'Tien_WCS' not in df_bh_active.columns:
                    df_bh_active['Tien_WCS'] = 0.0
                if 'SL_DMS' not in df_bh_active.columns:
                    df_bh_active['SL_DMS'] = 1.0
                if 'SL_WCS' not in df_bh_active.columns:
                    df_bh_active['SL_WCS'] = 0.0
                if 'TienCong_DMS' not in df_bh_active.columns:
                    df_bh_active['TienCong_DMS'] = 0.0
    except Exception:
        pass

# ----------------- KHU VỰC BỘ LỌC THÔNG MINH GỌN GÀNG -----------------
if df_bh_active is not None and not df_bh_active.empty:
    df_bh_m = df_bh_active.copy()

    fl_b1, fl_b2, fl_b3 = st.columns([2.5, 3.5, 4.0])
    with fl_b1:
        list_b_tt = ["Tất cả trạng thái"] + sorted(list(df_bh_m['Trạng thái DMS'].dropna().unique()))
        sel_b_tt = st.selectbox("1. Trạng Thái LSC:", list_b_tt, index=list_b_tt.index("Đã đóng") if "Đã đóng" in list_b_tt else 0)

    with fl_b2:
        ky_thuc_te_set = set()
        for v in df_bh_m['Kỳ_Tính_Toán_DXBH'].dropna().unique():
            m_ky = re.search(r'Tháng (\d{1,2})/(\d{4})', str(v))
            if m_ky:
                thang_num, nam_num = int(m_ky.group(1)), int(m_ky.group(2))
                if (nam_num > 2026) or (nam_num == 2026 and thang_num >= 9):
                    ky_thuc_te_set.add((nam_num, thang_num))

        sorted_kys = sorted(list(ky_thuc_te_set), key=lambda x: (x[0], x[1]), reverse=True)
        list_b_ky = ["Tất cả các kỳ"] + [f"Kỳ Tháng {m:02d}/{y}" for (y, m) in sorted_kys] + ["Chưa duyệt"]
        sel_b_ky = st.selectbox("2. Kỳ Quyết Toán (Chu kỳ 23-22):", list_b_ky, index=0)

    with fl_b3:
        all_nhan_opts = list(df_bh_m['Nhãn Trạng Thái'].dropna().unique())
        loc_b_nhan = st.multiselect("3. Trạng Thái Duyệt:", all_nhan_opts, default=all_nhan_opts)

    df_b_filtered = df_bh_m.copy()
    if sel_b_tt != "Tất cả trạng thái":
        df_b_filtered = df_b_filtered[df_b_filtered['Trạng thái DMS'] == sel_b_tt]
    
    if sel_b_ky != "Tất cả các kỳ":
        if sel_b_ky == "Chưa duyệt":
            df_b_filtered = df_b_filtered[df_b_filtered['Kỳ_Tính_Toán_DXBH'] == "Chưa duyệt"]
        else:
            m_sub = re.search(r'Tháng \d{1,2}/\d{4}', sel_b_ky)
            if m_sub:
                chuoi_thang = m_sub.group(0)
                df_b_filtered = df_b_filtered[
                    df_b_filtered['WCS Số Kỳ Cụ Thể'].astype(str).str.contains(chuoi_thang, na=False) |
                    df_b_filtered['Kỳ_Tính_Toán_DXBH'].astype(str).str.contains(chuoi_thang, na=False)
                ]
            else:
                df_b_filtered = df_b_filtered[df_b_filtered['WCS Số Kỳ Cụ Thể'].astype(str).str.contains(sel_b_ky, na=False)]

    if loc_b_nhan:
        df_b_filtered = df_b_filtered[df_b_filtered['Nhãn Trạng Thái'].isin(loc_b_nhan)]

    def is_loi_can_sua_gap(val):
        s = str(val).lower()
        if any(k in s for k in ['không duyệt', 'từ chối', 'bỏ qua', 'không claim']):
            return False
        return any(k in s for k in ['trả về', 'reject'])

    def is_chua_up(val):
