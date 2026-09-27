import streamlit as st
import pandas as pd
import requests
import os
import time
import datetime
import json
import re
import openpyxl
from io import BytesIO

# ============================================================
# GIAO DIỆN DÙNG CHUNG (CSS + HÀM TRỢ GIÚP HIỂN THỊ)
# ============================================================
# Toàn bộ phần dưới đây CHỈ phục vụ mục đích trang trí/giao diện — không đụng
# tới bất kỳ logic đọc/parse/tính toán nào ở phía dưới. Gom về 1 hàm duy nhất
# để cả app.py lẫn trang "Thêm món phát sinh" cùng gọi, tránh lặp code CSS.


def apply_custom_css():
    """Áp dụng theme 'Dark Elegant - Navy & Gold' cho toàn bộ app.

    Chỉ dùng CSS thuần (inject qua st.markdown) + các tham số có sẵn của
    Streamlit (vd: st.button(type="primary"), st.container(border=True)) —
    không cần cài thêm thư viện ngoài nào.
    """
    st.markdown(
        """
        <style>
        /* ---- Font chữ: Be Vietnam Pro (đọc tốt dấu tiếng Việt) ---- */
        @import url('https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;600;700;800&display=swap');

        :root{
            --td-bg-0: #0a0f1c;
            --td-bg-1: #0d1526;
            --td-card: #121b30;
            --td-card-border: rgba(212, 175, 55, 0.22);
            --td-gold: #d4af37;
            --td-gold-soft: #f1d787;
            --td-text: #eef2f9;
            --td-text-muted: #92a0b9;
            --td-green: #38c793;
            --td-red: #e2596a;
            --td-radius: 14px;
        }

        html, body, [class*="css"], .stApp, .stMarkdown, p, div, label,
        span:not([data-testid*="Icon"]):not(.material-symbols-outlined):not(.material-symbols-rounded) {
            font-family: 'Be Vietnam Pro', 'Segoe UI', sans-serif !important;
        }

        /* QUAN TRỌNG: KHÔNG được đè font lên các icon hệ thống của Streamlit
           (mũi tên thu gọn sidebar, mũi tên mở/đóng expander...) — các icon
           này thực chất là icon-font (Material Symbols) hiển thị qua ligature
           text (VD "keyboard_double_arrow_left"). Nếu bị đổi sang font chữ
           thường, ligature không nhận được nữa và hiện ra CHỮ THÔ thay vì
           hình icon. Rule này đảm bảo các icon luôn giữ đúng font gốc. */
        [data-testid*="Icon"], .material-symbols-outlined, .material-symbols-rounded {
            font-family: 'Material Symbols Rounded', 'Material Symbols Outlined', 'Material Icons' !important;
        }

        /* ---- Nền tổng thể ---- */
        .stApp {
            background: radial-gradient(1200px 600px at 10% -10%, #101b33 0%, var(--td-bg-0) 55%) fixed;
            color: var(--td-text);
        }

        /* ---- Khối tiêu đề lớn (hero) ---- */
        .td-hero {
            background: linear-gradient(135deg, #101b33 0%, #16213a 60%, #1a2440 100%);
            border: 1px solid var(--td-card-border);
            border-radius: var(--td-radius);
            padding: 22px 28px;
            margin-bottom: 18px;
            box-shadow: 0 8px 24px rgba(0,0,0,0.35);
        }
        .td-hero h1 {
            margin: 0;
            font-size: 1.65rem;
            font-weight: 800;
            background: linear-gradient(90deg, var(--td-gold-soft), var(--td-gold));
            -webkit-background-clip: text;
            background-clip: text;
            color: transparent;
        }
        .td-hero p {
            margin: 6px 0 0 0;
            color: var(--td-text-muted);
            font-size: 0.92rem;
        }

        /* ---- Tiêu đề từng phần (section header có icon + số thứ tự) ---- */
        .td-section {
            display: flex;
            align-items: center;
            gap: 10px;
            margin: 4px 0 2px 0;
        }
        .td-section .td-section-icon {
            font-size: 1.25rem;
            line-height: 1;
        }
        .td-section h3 {
            margin: 0 !important;
            color: var(--td-text) !important;
            font-weight: 700 !important;
            font-size: 1.05rem !important;
        }
        .td-section-caption {
            color: var(--td-text-muted);
            font-size: 0.85rem;
            margin: 2px 0 12px 34px;
        }

        /* ---- Card bo tròn (Streamlit container border=True) ---- */
        div[data-testid="stVerticalBlockBorderWrapper"] {
            background: var(--td-card);
            border: 1px solid var(--td-card-border) !important;
            border-radius: var(--td-radius) !important;
            padding: 6px 4px;
            box-shadow: 0 6px 18px rgba(0,0,0,0.28);
        }

        /* ---- Sidebar ---- */
        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #0d1526 0%, #0a0f1c 100%);
            border-right: 1px solid var(--td-card-border);
        }
        section[data-testid="stSidebar"] h2, section[data-testid="stSidebar"] h3 {
            color: var(--td-gold-soft) !important;
        }

        /* ---- Nút bấm ---- */
        .stButton > button, .stDownloadButton > button {
            border-radius: 10px !important;
            font-weight: 600 !important;
            border: 1px solid var(--td-card-border) !important;
            transition: all 0.15s ease-in-out;
        }
        /* Nút phụ (secondary / mặc định) — viền vàng nhạt, nền trong suốt */
        .stButton > button[kind="secondary"], .stDownloadButton > button[kind="secondary"] {
            background: rgba(255,255,255,0.02) !important;
            color: var(--td-text) !important;
        }
        .stButton > button[kind="secondary"]:hover, .stDownloadButton > button[kind="secondary"]:hover {
            border-color: var(--td-red) !important;
            color: var(--td-red) !important;
        }
        /* Nút chính (primary) — nền vàng gradient, chữ navy đậm */
        .stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"] {
            background: linear-gradient(135deg, var(--td-gold-soft), var(--td-gold)) !important;
            color: #14213a !important;
            border: none !important;
            box-shadow: 0 4px 14px rgba(212,175,55,0.25);
        }
        .stButton > button[kind="primary"]:hover, .stDownloadButton > button[kind="primary"]:hover {
            filter: brightness(1.07);
            box-shadow: 0 6px 18px rgba(212,175,55,0.4);
        }

        /* ---- Bảng dữ liệu (st.dataframe) ---- */
        [data-testid="stDataFrame"] {
            border-radius: 12px !important;
            /* KHÔNG dùng overflow:hidden ở đây — nó sẽ cắt mất thanh công cụ
               (ô tìm kiếm 🔍, phóng to ⤢, tải xuống ⬇) mà Streamlit hiện đè
               ở góc trên-phải bảng khi rê chuột vào. */
            border: 1px solid var(--td-card-border);
        }

        /* ---- Input / selectbox / number_input / text_area ---- */
        .stTextInput input, .stNumberInput input, .stTextArea textarea,
        div[data-baseweb="select"] > div {
            background-color: #0f1830 !important;
            border-radius: 8px !important;
            border: 1px solid var(--td-card-border) !important;
            color: var(--td-text) !important;
        }

        /* ---- Radio / Tabs ---- */
        .stTabs [data-baseweb="tab-list"] {
            gap: 4px;
        }
        .stTabs [data-baseweb="tab"] {
            background-color: var(--td-card);
            border-radius: 8px 8px 0 0;
            border: 1px solid var(--td-card-border);
            border-bottom: none;
            color: var(--td-text-muted);
            font-weight: 600;
            padding: 8px 16px;
        }
        .stTabs [aria-selected="true"] {
            color: var(--td-gold-soft) !important;
            background-color: #16213a;
        }

        /* ---- Thông báo (success / info / warning / error) ---- */
        div[data-testid="stAlertContentSuccess"], div[data-testid="stAlertContentInfo"],
        div[data-testid="stAlertContentWarning"], div[data-testid="stAlertContentError"] {
            border-radius: 10px !important;
        }
        div[data-baseweb="notification"] {
            border-radius: 10px !important;
        }

        /* ---- Divider mảnh, tinh tế thay cho markdown --- ---- */
        hr {
            border-color: var(--td-card-border) !important;
        }

        /* ---- Icon "đang chạy" ở góc trên-phải (cạnh nút Stop) ---- */
        /* Mặc định Streamlit đổi ngẫu nhiên qua vài icon vui (người chạy, bơi,
           chèo thuyền...) mỗi lần app xử lý — không có config chính thức để
           đổi hẳn icon này, nên cách khả thi là ẨN icon gốc (svg/img) đi và
           thay bằng 1 vòng tròn xoay (spinner) thuần CSS: gọn, chuyên nghiệp,
           mượt và xoay nhanh hơn hẳn animation icon gốc. */
        [data-testid="stStatusWidget"] svg,
        [data-testid="stStatusWidget"] img {
            display: none !important;
        }
        /* Ép cả khối "spinner + nút Stop" thành flex và căn giữa theo chiều
           dọc — nếu không, spinner (::before) và chữ "Stop" sẽ không thẳng
           hàng với nhau (bị lệch lên trên như ảnh chụp thực tế). */
        [data-testid="stStatusWidget"] {
            display: flex !important;
            align-items: center !important;
        }
        [data-testid="stStatusWidget"]::before {
            content: "";
            flex-shrink: 0;
            display: inline-block;
            width: 15px;
            height: 15px;
            margin-right: 8px;
            border-radius: 50%;
            border: 2px solid rgba(212, 175, 55, 0.25);
            border-top-color: var(--td-gold);
            animation: td-spin 0.55s linear infinite;
        }
        @keyframes td-spin {
            to { transform: rotate(360deg); }
        }

        /* ---- Badge số thứ tự cho danh sách món đã chọn ---- */
        .td-badge {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            min-width: 22px;
            height: 22px;
            padding: 0 6px;
            border-radius: 999px;
            background: rgba(212,175,55,0.16);
            color: var(--td-gold-soft);
            font-weight: 700;
            font-size: 0.78rem;
            margin-right: 8px;
        }
        .td-dish-row {
            color: var(--td-text);
            font-size: 0.95rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def section_header(icon, title, caption=None):
    """In tiêu đề 1 phần (VD '1. Lựa chọn thực đơn') theo style đồng bộ,
    kèm dòng caption phụ (nếu có) — chỉ để trang trí, không ảnh hưởng logic."""
    st.markdown(
        f"""
        <div class="td-section">
            <span class="td-section-icon">{icon}</span>
            <h3>{title}</h3>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if caption:
        st.markdown(f'<div class="td-section-caption">{caption}</div>', unsafe_allow_html=True)


def hero_title(title, subtitle=None):
    """Khối tiêu đề lớn ở đầu trang (thay cho st.title/st.write đơn giản)."""
    sub_html = f"<p>{subtitle}</p>" if subtitle else ""
    st.markdown(
        f"""
        <div class="td-hero">
            <h1>{title}</h1>
            {sub_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def dish_badge_row(index, text):
    """Hiển thị 1 dòng món đã chọn với số thứ tự dạng huy hiệu tròn (badge)."""
    st.markdown(
        f'<div class="td-dish-row"><span class="td-badge">{index}</span>{text}</div>',
        unsafe_allow_html=True,
    )


# ============================================================
# CÁC HẰNG SỐ / HÀM DÙNG CHUNG GIỮA TRANG CHÍNH VÀ TRANG "THÊM MÓN PHÁT SINH"
# ============================================================

FILE_ID = "1USiM157MsUmrUtPhgjbxmze53SgflYjZFQ8KGxGQcjU"
LOCAL_FILE_NAME = "TĐ - Tổng hợp định lượng món 2026.xlsx"
CACHE_DURATION_SECONDS = 7 * 24 * 60 * 60  # 7 ngày

# File lưu các "tiệc" đã lưu (danh sách món + số mâm từng món), lưu ngay trên
# đĩa cùng chỗ với app -> mở lại tiệc chỉ là đọc vài dòng JSON, không đụng gì
# tới file Excel gốc nên gần như tức thời.
# LƯU Ý: nếu bạn deploy trên Streamlit Community Cloud (free), ổ đĩa sẽ bị xoá
# mỗi khi app khởi động lại / deploy lại bản mới -> các tiệc đã lưu có thể mất.
# Nếu cần lưu bền vĩnh viễn, nên cân nhắc lưu lên Google Sheet/Drive thay vì
# file cục bộ này.
SAVED_PARTIES_FILE = "saved_parties.json"

def load_saved_parties():
    if os.path.exists(SAVED_PARTIES_FILE):
        try:
            with open(SAVED_PARTIES_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_parties_to_disk(data):
    with open(SAVED_PARTIES_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


# File lưu các "món tự thêm" (từ Excel/PDF/nhập tay) VĨNH VIỄN trên đĩa —
# dùng .xlsx để bạn có thể tự mở bằng Excel xem/sửa trực tiếp nếu cần, không
# chỉ tồn tại trong phiên làm việc hiện tại nữa.
MON_TU_THEM_FILE = "mon_tu_them.xlsx"
CAC_COT_MON_TU_THEM = ["Menu", "Tên Món", "Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"]


def load_mon_tu_them():
    if os.path.exists(MON_TU_THEM_FILE):
        try:
            return pd.read_excel(MON_TU_THEM_FILE)
        except Exception:
            pass
    return pd.DataFrame(columns=CAC_COT_MON_TU_THEM)


def save_mon_tu_them(df):
    df[CAC_COT_MON_TU_THEM].to_excel(MON_TU_THEM_FILE, index=False)

def should_download_new_file():
    if not os.path.exists(LOCAL_FILE_NAME):
        return True
    file_mtime = os.path.getmtime(LOCAL_FILE_NAME)
    return (time.time() - file_mtime) > CACHE_DURATION_SECONDS


def get_excel_data_source(force_update=False):
    """
    Google Sheet CHỈ được dùng để kiểm tra file offline đã cũ quá 7 ngày chưa
    và tải bản mới về nếu cần. Toàn bộ việc đọc dữ liệu món luôn lấy từ file
    offline trên đĩa.
    """
    if force_update or should_download_new_file():
        try:
            with st.spinner("⏳ Đang tải bản cập nhật mới từ Google Drive (quá hạn 7 ngày hoặc theo yêu cầu)..."):
                download_url = f"https://docs.google.com/spreadsheets/d/{FILE_ID}/export?format=xlsx"
                response = requests.get(download_url)
                response.raise_for_status()
                with open(LOCAL_FILE_NAME, "wb") as f:
                    f.write(response.content)
                st.success("✅ Đã cập nhật file dữ liệu mới nhất từ Google Drive thành công!")
        except Exception as e:
            st.error(f"⚠️ Không thể kết nối Google Drive để tải mới: {e}. Hệ thống sẽ dùng file offline hiện có trên máy.")
            if not os.path.exists(LOCAL_FILE_NAME):
                return None

    try:
        return pd.ExcelFile(LOCAL_FILE_NAME)
    except Exception as e:
        st.error(f"Lỗi đọc file offline: {e}")
        return None

EXCLUDED_SHEETS = {
    "Giá nhập lựa chọn",
    "Mã NVL",
    "Tách cost món",
    "Tách tên món",
    "Sheet1",
    "NVL CHÍNH",
    "Định lượng NĐ",
    "Mực trứng chiên muối ớt thử ngh",  # tên sheet bị Excel cắt còn 31 ký tự
    "Mã 10",
    "Mã 8",
    "Mã 6",
    "TIỆC VIP LĐ",
    "Món upsale",
    "T1.24_Đổi NVL",
    "Quà Tết-Cỗ Tết 2024",
    "Tôm sú Hoàng bào NĐ",
}

MULTI_TIER_SHEETS = {
    "Sự kiện trường học": ["TRUNG HỌC", "TIỂU HỌC"],
}

# ============================================================
# NHẬN DIỆN DÒNG TÊN MÓN QUA MÀU NỀN (chỉ áp dụng cho sheet nào thực sự dùng
# quy ước "tô vàng = dòng tên món" một cách nhất quán — xem giải thích chi
# tiết trong parse_single_sheet, phần "Bước 0")
# ============================================================
MAU_VANG_HEX = {"FFFF00", "FFFFFF00"}  # mã màu vàng chuẩn của Excel


def _o_co_mau_vang(cell):
    try:
        fill = cell.fill
        if fill is None or fill.patternType != "solid":
            return False
        fg = fill.fgColor
        if fg is None or fg.type != "rgb" or not fg.rgb:
            return False
        return str(fg.rgb).upper() in MAU_VANG_HEX
    except Exception:
        return False


def lay_toan_bo_mau_vang(nguon, so_cot_kiem_tra=8):
    """
    Đọc 1 LẦN toàn bộ workbook bằng openpyxl (chỉ lấy định dạng ô, không lấy
    giá trị) để biết mỗi sheet có những DÒNG nào (chỉ số 0-based, khớp với
    pd.read_excel(..., header=None)) được tô nền màu VÀNG ở vài cột đầu.

    nguon: đường dẫn file (str) hoặc file-like object (đã seek(0)).
    Trả về dict {tên_sheet: set các dòng vàng}. Nếu lỗi (file hỏng, không mở
    được, sai định dạng...) trả về {} để nơi gọi tự hiểu là "không có dữ liệu
    màu" và dùng lại cách đoán cũ, không bị vỡ app.
    """
    ket_qua = {}
    try:
        wb = openpyxl.load_workbook(nguon, data_only=True)
        for ten_sheet in wb.sheetnames:
            ws = wb[ten_sheet]
            dong_vang = set()
            for i, row in enumerate(ws.iter_rows(max_col=so_cot_kiem_tra)):
                if any(_o_co_mau_vang(c) for c in row):
                    dong_vang.add(i)
            ket_qua[ten_sheet] = dong_vang
        wb.close()
    except Exception:
        return {}
    return ket_qua


def locate_base_columns(df):
    """
    Quét dòng header (dòng chỉ số 1 và 2) để tìm vị trí các cột cần dùng,
    thay vì giả định vị trí cột cố định — nhờ vậy tự thích ứng được với các
    sheet có bố cục lệch cột.

    Nguyên tắc: mỗi sheet luôn có 1 khối "ĐỊNH LƯỢNG FAST" ở dòng 1 (khác với
    khối "ĐỊNH LƯỢNG BẾP" mà ta không dùng), ngay dưới nó ở dòng 2 là "ĐVT".
    Cột định lượng thật sự dùng để tính xuất kho nằm ngay sau cột ĐVT này
    (có thể là "M10", "50 pax", "TRUNG HỌC/TIỂU HỌC", hay chỉ ghi "ĐỊNH LƯỢNG"
    chung tuỳ từng sheet).
    """
    if df.shape[0] < 3:
        return None

    row1 = [str(v).upper() for v in df.iloc[1].tolist()]

    def find_single(keywords):
        for idx, text in enumerate(row1):
            if all(k in text for k in keywords):
                return idx
        return None

    col_ma_fast = find_single(["MÃ FAST"])
    # Ưu tiên "THÀNH PHẦN" trước vì 1 số sheet có cả cột "Tên món" (tên món ăn
    # riêng) LẪN cột "TÊN MÓN/ THÀNH PHẦN" (tên món/nguyên liệu dùng để parse) -
    # phải lấy đúng cột thứ 2 mới khớp với logic tách dòng bên dưới.
    col_ten = find_single(["THÀNH PHẦN"])
    if col_ten is None:
        col_ten = find_single(["TÊN MÓN"])
    col_quy_cach = find_single(["QUY CÁCH"])
    col_dl_fast = find_single(["ĐỊNH LƯỢNG", "FAST"])
    if col_dl_fast is None:
        # Một số file đề xuất món mới viết tắt "ĐL FAST" thay vì "ĐỊNH LƯỢNG FAST"
        col_dl_fast = find_single(["ĐL", "FAST"])

    if None in (col_ma_fast, col_ten, col_quy_cach, col_dl_fast):
        return None

    row2 = [str(v).upper() for v in df.iloc[2].tolist()]
    if col_dl_fast >= len(row2) or "ĐVT" not in row2[col_dl_fast]:
        return None

    # Các cột "ngữ cảnh" (tuỳ chọn, không phải sheet nào cũng có) dùng để phân
    # biệt các món TRÙNG TÊN trong cùng 1 sheet, VD ở sheet "Psinh duyệt email"
    # có nhiều món cùng tên nhưng khác trung tâm / phân loại / ngày duyệt.
    col_trung_tam = find_single(["TRUNG TÂM"])
    col_phan_loai = find_single(["PHÂN LOẠI"])
    col_ngay_duyet = find_single(["NGÀY DUYỆT"])

    return {
        "ma_fast": col_ma_fast,
        "ten": col_ten,
        "quy_cach": col_quy_cach,
        "dvt": col_dl_fast,
        "dl_fast_base": col_dl_fast,
        "trung_tam": col_trung_tam,
        "phan_loai": col_phan_loai,
        "ngay_duyet": col_ngay_duyet,
    }


def _format_context_value(v):
    """Định dạng 1 giá trị ngữ cảnh (VD ngày duyệt) thành chuỗi ngắn gọn để ghép vào tên món."""
    if pd.isna(v):
        return None
    if isinstance(v, (pd.Timestamp, datetime.datetime, datetime.date)):
        return v.strftime("%d/%m/%Y")
    s = str(v).strip()
    return s if s and s.lower() != "nan" else None

def parse_single_sheet(df, base, sheet_name, qty_col=None, dish_suffix="", dong_vang=None):
    """
    Tách 1 sheet thô thành các dòng nguyên liệu chuẩn hoá.
    qty_col: cột định lượng cần lấy (mặc định = cột ngay sau ĐVT, tức base['dl_fast_base'] + 1).
    dish_suffix: hậu tố thêm vào tên món, dùng khi 1 sheet có nhiều "tầng" định lượng
                 (VD: " - TRUNG HỌC", " - TIỂU HỌC") để phân biệt thành các món riêng.
    dong_vang: set các dòng (0-based, xem lay_toan_bo_mau_vang) được tô nền màu
               VÀNG trong sheet gốc — dùng làm tín hiệu PHỤ để nhận diện dòng
               tên món (chỉ thực sự áp dụng khi sheet dùng quy ước này nhất
               quán, xem "Bước 0" bên dưới).
    """
    ma_fast_c, ten_c, qc_c, dvt_c = base["ma_fast"], base["ten"], base["quy_cach"], base["dvt"]
    if qty_col is None:
        qty_col = base["dl_fast_base"] + 1

    def _qty_trong(qty):
        """Coi là 'trống' khi ô rỗng thật (NaN), chỉ chứa dấu gạch ngang
        '-'/'–'/'—', hoặc bằng số 0 — đều là các kiểu placeholder mà nhiều
        sheet dùng ở dòng tên món (do công thức Excel tính tổng/trung bình ra
        0 hoặc dấu gạch ngang) thay vì để ô trống hẳn. Nếu không nhận diện đủ
        các kiểu placeholder này, những dòng tên món tương ứng sẽ KHÔNG BAO
        GIỜ được nhận ra, khiến current_dish bị "kẹt" ở món trước đó và nuốt
        luôn toàn bộ các món phía sau vào chung 1 món (bug thực tế phát hiện ở
        sheet 'TVTĐ V3.3': 18 dòng tên món bị bỏ sót chỉ vì ô định lượng = 0)."""
        if pd.isna(qty):
            return True
        s = str(qty).strip()
        if s in ("", "nan", "-", "–", "—"):
            return True
        try:
            return float(qty) == 0
        except (ValueError, TypeError):
            return False

    # ---- Bước 0: sheet này có THỰC SỰ dùng quy ước "tô vàng = dòng tên món"
    # một cách nhất quán hay không? Chỉ khi ≥90% số dòng "nghi là tên món"
    # (theo cách đoán Mã FAST trống + định lượng trống) trùng khớp với dòng
    # được tô vàng, ta mới tin và bắt buộc thêm điều kiện "phải vàng" — nhờ đó
    # lọc được đúng trường hợp dòng NVL bị thiếu Mã FAST/định lượng do lỗi
    # nhập liệu (không được tô vàng) khỏi bị nhận nhầm thành tên món. Nếu
    # sheet không tô vàng theo quy ước này (đa số sheet), bỏ qua hoàn toàn tín
    # hiệu màu, giữ nguyên cách đoán cũ để không làm hỏng các sheet đó (đã
    # kiểm chứng thực tế: chỉ sheet 'Menu Tour' đạt ngưỡng này trong file hiện
    # tại, các sheet khác tô vàng lác đác vì lý do khác, không liên quan tên món).
    yeu_cau_vang = False
    if dong_vang:
        so_ung_vien = 0
        so_ung_vien_vang = 0
        for idx in range(3, len(df)):
            r = df.iloc[idx]
            try:
                ma_fast_v = r.iloc[ma_fast_c]
                ten_v = r.iloc[ten_c]
                qty_v = r.iloc[qty_col]
            except IndexError:
                continue
            ma_fast_text_v = str(ma_fast_v).strip() if pd.notna(ma_fast_v) else ""
            la_theo_ma = pd.isna(ma_fast_v) or ma_fast_text_v.upper().startswith("ĐỀ XUẤT")
            if la_theo_ma and _qty_trong(qty_v) and pd.notna(ten_v) and str(ten_v).strip() not in ("", "nan"):
                so_ung_vien += 1
                if idx in dong_vang:
                    so_ung_vien_vang += 1
        if so_ung_vien >= 3 and so_ung_vien_vang / so_ung_vien >= 0.9:
            yeu_cau_vang = True

    rows = []
    current_dish = "Chưa rõ"
    dish_counter = {}

    for idx in range(3, len(df)):
        r = df.iloc[idx]
        try:
            ma_fast = r.iloc[ma_fast_c]
            ten_mon_or_nvl = r.iloc[ten_c]
            quy_cach = r.iloc[qc_c]
            dvt_fast = r.iloc[dvt_c]
            qty = r.iloc[qty_col]
        except IndexError:
            continue

        # Dòng khai báo tên món: bình thường cột Mã FAST bỏ trống, nhưng 1 số
        # file đề xuất món mới lại ghi placeholder kiểu "Đề xuất tạo mã" thay vì
        # để trống -> vẫn phải coi đây là dòng tên món, không phải nguyên liệu.
        ma_fast_text = str(ma_fast).strip() if pd.notna(ma_fast) else ""
        la_dong_ten_mon_theo_ma = pd.isna(ma_fast) or ma_fast_text.upper().startswith("ĐỀ XUẤT")

        # BẪY LỖI: 1 số NVL trong file gốc bị thiếu Mã FAST (lỗi nhập liệu gốc,
        # VD "Tôm nõn ĐL size 40/50" trong sheet TVTĐ V3.3) dù vẫn là 1 dòng
        # nguyên liệu thật, có định lượng cụ thể đi kèm - KHÔNG PHẢI dòng khai
        # báo tên món mới. Nếu chỉ dựa vào "Mã FAST trống" để nhận diện dòng tên
        # món (như trước đây), dòng NVL thiếu mã này sẽ bị hiểu nhầm thành 1
        # món mới, "nuốt" mất mọi NVL phía dưới nó và làm rơi hẳn món thật ra
        # khỏi danh sách (món thật không còn dòng nguyên liệu nào -> bị loại).
        # Dòng khai báo tên món THẬT chỉ có tên, không có số liệu định lượng
        # kèm theo -> chỉ coi là dòng tên món khi CỘT ĐỊNH LƯỢNG cũng trống
        # (kể cả trống dạng dấu gạch ngang, xem _qty_trong ở trên).
        qty_is_blank = _qty_trong(qty)
        la_dong_ten_mon = la_dong_ten_mon_theo_ma and qty_is_blank

        # Nếu sheet này dùng quy ước tô vàng nhất quán (Bước 0), bắt buộc dòng
        # phải được tô vàng mới công nhận là dòng tên món -> loại bỏ các
        # trường hợp NVL bị thiếu dữ liệu (không tô vàng) bị bắt nhầm.
        if yeu_cau_vang:
            la_dong_ten_mon = la_dong_ten_mon and (idx in dong_vang)

        if la_dong_ten_mon and pd.notna(ten_mon_or_nvl):
            text_d = str(ten_mon_or_nvl).strip()
            if not text_d.startswith("THƯ VIỆN") and text_d not in ("TÊN MÓN/ THÀNH PHẦN", "nan"):
                base_name = text_d

                # Nếu sheet có cột Trung tâm / Phân loại / Ngày duyệt, ghép các
                # giá trị này vào tên món để phân biệt các món trùng tên nhau
                # (thay vì chỉ đánh số "bản 2, bản 3" vô nghĩa).
                context_parts = []
                for key in ("trung_tam", "phan_loai", "ngay_duyet"):
                    col = base.get(key)
                    if col is not None and col < len(r):
                        val = _format_context_value(r.iloc[col])
                        if val:
                            context_parts.append(val)
                context_str = " - ".join(context_parts)

                if context_str:
                    candidate = f"{base_name} [{context_str}] ({sheet_name}{dish_suffix})"
                else:
                    candidate = f"{base_name} ({sheet_name}{dish_suffix})"

                if candidate in dish_counter:
                    dish_counter[candidate] += 1
                    current_dish = f"{candidate} - bản {dish_counter[candidate]}"
                else:
                    dish_counter[candidate] = 1
                    current_dish = candidate

        ten_nvl_hop_le = pd.notna(ten_mon_or_nvl) and str(ten_mon_or_nvl).strip() not in ("", "nan")
        if not la_dong_ten_mon and ma_fast_text not in ("nan", "MÃ FAST NVL", "#REF!") and ten_nvl_hop_le:
            ma_str = ma_fast_text
            ten_nvl = str(ten_mon_or_nvl).strip() if pd.notna(ten_mon_or_nvl) else ""
            qc_str = str(quy_cach).strip() if pd.notna(quy_cach) else ""
            dvt_str = str(dvt_fast).strip() if pd.notna(dvt_fast) else ""
            try:
                qty_num = float(qty)
            except (ValueError, TypeError):
                qty_num = 0.0

            rows.append({
                "Menu": sheet_name,
                "Tên Món": current_dish,
                "Mã FAST": ma_str,
                "Tên Nguyên Liệu": ten_nvl,
                "Quy Cách": qc_str,
                "ĐVT": dvt_str,
                "Định Lượng M10": qty_num,
            })

    return pd.DataFrame(rows)

@st.cache_data(show_spinner=False)
def parse_excel_sheets(_xls, file_signature):
    """
    file_signature (mtime của file offline) chỉ dùng làm khoá cache, để mỗi khi
    file offline có bản mới, Streamlit tự parse lại thay vì trả cache cũ.
    """
    if _xls is None:
        return pd.DataFrame()

    # Nạp thông tin tô màu vàng 1 LẦN cho toàn bộ workbook (thay vì mở lại file
    # cho từng sheet) để đỡ tốn thời gian với file lớn nhiều sheet.
    toan_bo_mau_vang = lay_toan_bo_mau_vang(LOCAL_FILE_NAME)

    all_parsed = []
    for sheet in _xls.sheet_names:
        if sheet in EXCLUDED_SHEETS:
            continue

        df = pd.read_excel(_xls, sheet_name=sheet, header=None)
        if df.shape[0] < 4:
            continue

        base = locate_base_columns(df)
        if base is None:
            continue  # sheet không đúng định dạng dữ liệu món -> bỏ qua

        dong_vang = toan_bo_mau_vang.get(sheet)

        if sheet in MULTI_TIER_SHEETS:
            for i, label in enumerate(MULTI_TIER_SHEETS[sheet], start=1):
                qty_col = base["dl_fast_base"] + i
                all_parsed.append(
                    parse_single_sheet(
                        df, base, sheet, qty_col=qty_col, dish_suffix=f" - {label}", dong_vang=dong_vang
                    )
                )
        else:
            all_parsed.append(parse_single_sheet(df, base, sheet, dong_vang=dong_vang))

    if not all_parsed:
        return pd.DataFrame()
    return pd.concat(all_parsed, ignore_index=True)

def try_autodetect_simple_table(df_raw):
    """
    Với file thêm món không theo đúng layout MÃ FAST / ĐỊNH LƯỢNG FAST gốc,
    thử đoán 1 bảng đơn giản: dòng đầu là header, các cột được nhận diện
    theo từ khoá tên cột (không phân biệt hoa/thường).
    """
    if df_raw is None or df_raw.shape[0] < 2:
        return None

    header_row = [str(v).upper() for v in df_raw.iloc[0].tolist()]

    def find_col(keywords):
        for idx, text in enumerate(header_row):
            if any(k in text for k in keywords):
                return idx
        return None

    col_ten_nvl = find_col(["NGUYÊN LIỆU", "TÊN NVL", "NVL", "THÀNH PHẦN"])
    col_dinh_luong = find_col(["ĐỊNH LƯỢNG", "SỐ LƯỢNG", "KHỐI LƯỢNG"])
    col_dvt = find_col(["ĐVT", "ĐƠN VỊ"])
    col_ma_fast = find_col(["MÃ FAST", "MÃ NVL", "MÃ"])
    col_quy_cach = find_col(["QUY CÁCH"])

    if col_ten_nvl is None or col_dinh_luong is None:
        return None

    rows = []
    for idx in range(1, len(df_raw)):
        r = df_raw.iloc[idx]
        ten_nvl = r.iloc[col_ten_nvl] if col_ten_nvl < len(r) else None
        if pd.isna(ten_nvl) or str(ten_nvl).strip() in ("", "nan"):
            continue
        try:
            dl = float(r.iloc[col_dinh_luong])
        except (ValueError, TypeError, IndexError):
            continue

        rows.append({
            "Mã FAST": str(r.iloc[col_ma_fast]).strip() if col_ma_fast is not None and pd.notna(r.iloc[col_ma_fast]) else "",
            "Tên Nguyên Liệu": str(ten_nvl).strip(),
            "Quy Cách": str(r.iloc[col_quy_cach]).strip() if col_quy_cach is not None and pd.notna(r.iloc[col_quy_cach]) else "",
            "ĐVT": str(r.iloc[col_dvt]).strip() if col_dvt is not None and pd.notna(r.iloc[col_dvt]) else "",
            "Định Lượng M10": dl,
        })

    if not rows:
        return None
    return pd.DataFrame(rows)

def parse_uploaded_excel(uploaded_file):
    """
    Thử đọc file Excel thêm món: ưu tiên layout chuẩn (có thể có NHIỀU món trong
    1 file, tên món tách sẵn) — nếu không khớp mới rơi xuống bảng đơn giản
    (1 file = 1 món, cần người dùng tự đặt tên).
    Trả về (DataFrame, dùng_layout_chuẩn: bool).
    """
    xls_new = pd.ExcelFile(uploaded_file)
    try:
        uploaded_file.seek(0)
        toan_bo_mau_vang = lay_toan_bo_mau_vang(uploaded_file)
    except Exception:
        toan_bo_mau_vang = {}
    for sheet in xls_new.sheet_names:
        raw = pd.read_excel(xls_new, sheet_name=sheet, header=None)
        base = locate_base_columns(raw)
        if base is not None:
            parsed = parse_single_sheet(raw, base, sheet, dong_vang=toan_bo_mau_vang.get(sheet))
            if not parsed.empty:
                return parsed, True
    raw0 = pd.read_excel(xls_new, sheet_name=0, header=None)
    return try_autodetect_simple_table(raw0), False

CAC_TRUONG_NVL = ["(Bỏ qua)", "Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"]
CAC_TRUONG_BAT_BUOC = ["Tên Nguyên Liệu", "ĐVT", "Định Lượng M10"]


def _tach_van_ban_dan(text):
    """Tách văn bản copy từ Excel (mỗi dòng 1 hàng, các cột cách nhau bằng Tab) thành bảng thô."""
    dong = [ln for ln in text.strip("\n").split("\n") if ln.strip() != ""]
    hang = [ln.split("\t") for ln in dong]
    so_cot = max((len(h) for h in hang), default=0)
    hang = [h + [""] * (so_cot - len(h)) for h in hang]
    return pd.DataFrame(hang, columns=[f"Cột {i + 1}" for i in range(so_cot)])

def giao_dien_dan_va_ghep(key_prefix, df_hien_tai):
    """
    Hiện ô để dán nhiều dòng copy từ Excel + bảng chọn cột nào ứng với trường nào,
    rồi ghép các dòng hợp lệ vào df_hien_tai (DataFrame nguyên liệu đang có).
    Trả về DataFrame mới nếu người dùng vừa bấm ghép thành công, ngược lại trả về None.
    """
    with st.expander("📋 Dán nhanh nhiều dòng copy từ Excel (không cần gõ tay từng dòng)"):
        st.caption(
            "Bôi đen vùng dữ liệu trong Excel, Ctrl+C, rồi dán (Ctrl+V) vào ô bên dưới — giữ nguyên "
            "định dạng, không cần chỉnh sửa gì trước. Mã FAST và Quy cách có thể bỏ qua nếu không có."
        )
        text_dan = st.text_area(
            "Dán dữ liệu vào đây:", height=120, key=f"{key_prefix}_paste_area",
            label_visibility="collapsed", placeholder="Dán trực tiếp từ Excel...",
        )
        if st.button("🔍 Phân tích dữ liệu đã dán", key=f"{key_prefix}_btn_parse", type="primary"):
            if not text_dan.strip():
                st.warning("Chưa dán dữ liệu nào vào ô ở trên.")
            else:
                st.session_state[f"{key_prefix}_paste_preview"] = _tach_van_ban_dan(text_dan)

        preview_key = f"{key_prefix}_paste_preview"
        if preview_key in st.session_state:
            df_tho = st.session_state[preview_key]
            st.write("Xem trước dữ liệu vừa dán — chọn mỗi cột dưới đây tương ứng với trường nào:")
            st.dataframe(df_tho, use_container_width=True, hide_index=True)

            anh_xa = {}
            cols_ui = st.columns(len(df_tho.columns))
            for i, ten_cot in enumerate(df_tho.columns):
                with cols_ui[i]:
                    # Đoán mặc định theo thứ tự cột phổ biến nếu có đúng 5/4/3 cột
                    mac_dinh = 0
                    anh_xa[ten_cot] = st.selectbox(
                        ten_cot, options=CAC_TRUONG_NVL, index=mac_dinh, key=f"{key_prefix}_map_{i}",
                    )

            if st.button("✅ Ghép các dòng này vào bảng nguyên liệu", key=f"{key_prefix}_btn_apply", type="primary"):
                truong_toi_cot = {v: k for k, v in anh_xa.items() if v != "(Bỏ qua)"}
                thieu = [t for t in CAC_TRUONG_BAT_BUOC if t not in truong_toi_cot]
                if thieu:
                    st.warning(f"Thiếu cột bắt buộc: {', '.join(thieu)}. Chọn đủ 3 cột này ở trên rồi bấm lại.")
                    return None

                hang_moi = []
                for _, r in df_tho.iterrows():
                    ten = str(r[truong_toi_cot["Tên Nguyên Liệu"]]).strip()
                    if not ten or ten.lower() == "nan":
                        continue
                    try:
                        dl = float(str(r[truong_toi_cot["Định Lượng M10"]]).replace(",", "."))
                    except (ValueError, TypeError):
                        continue
                    hang_moi.append({
                        "Mã FAST": str(r[truong_toi_cot["Mã FAST"]]).strip() if "Mã FAST" in truong_toi_cot else "",
                        "Tên Nguyên Liệu": ten,
                        "Quy Cách": str(r[truong_toi_cot["Quy Cách"]]).strip() if "Quy Cách" in truong_toi_cot else "",
                        "ĐVT": str(r[truong_toi_cot["ĐVT"]]).strip(),
                        "Định Lượng M10": dl,
                    })

                if not hang_moi:
                    st.warning("Không đọc được dòng nguyên liệu hợp lệ nào — kiểm tra lại cột Tên/ĐVT/Định lượng đã chọn đúng chưa.")
                    return None

                del st.session_state[preview_key]
                st.success(f"Đã ghép {len(hang_moi)} dòng nguyên liệu từ dữ liệu dán.")
                return pd.concat([df_hien_tai, pd.DataFrame(hang_moi)], ignore_index=True)

    return None
