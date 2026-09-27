import streamlit as st
import pandas as pd
import os
import re
import datetime
from io import BytesIO

from common import (
    LOCAL_FILE_NAME,
    get_excel_data_source,
    load_saved_parties,
    save_parties_to_disk,
    load_mon_tu_them,
    parse_excel_sheets,
    apply_custom_css,
    hero_title,
    section_header,
    dish_badge_row,
)

st.set_page_config(page_title="Hệ Thống Tính Xuất Kho - Trống Đồng Palace", layout="wide")

# Áp dụng theme "Dark Elegant - Navy & Gold" cho toàn bộ trang (chỉ CSS, không
# đụng vào logic bên dưới).
apply_custom_css()

hero_title(
    "📦 Hệ Thống Tính Toán Xuất Kho — Trống Đồng Palace",
    "Ứng dụng chạy siêu tốc với cơ chế tự động lưu file offline và kiểm tra cập nhật mỗi tuần một lần.",
)

# ============================================================
# PHẦN 1: TẢI / ĐỌC FILE GỐC TỪ GOOGLE DRIVE (OFFLINE-FIRST)
# ============================================================
# (Các hằng số / hàm tải file, đọc "tiệc" đã lưu, đọc "món tự thêm", và toàn bộ
#  logic dò cột/parse sheet nay nằm chung trong common.py để dùng được ở cả
#  trang chính này lẫn trang riêng "➕ Thêm món phát sinh".)

st.sidebar.header("⚙️ Quản Lý Dữ Liệu")
if st.sidebar.button("🔄 Cập nhật ngay bản mới từ Drive", type="primary", use_container_width=True):
    st.cache_data.clear()
    xls_file = get_excel_data_source(force_update=True)
else:
    xls_file = get_excel_data_source(force_update=False)

st.sidebar.caption(
    "💡 Có món mới ngoài Google Sheet? Vào trang **'➕ Thêm món phát sinh'** ở menu bên trái để thêm "
    "(lưu vĩnh viễn, dùng lại được cả những lần sau)."
)

# "Chữ ký" của file offline (thời gian sửa đổi cuối) dùng làm khoá cache,
# để cache tự làm mới mỗi khi file offline có bản mới.
_file_signature = os.path.getmtime(LOCAL_FILE_NAME) if os.path.exists(LOCAL_FILE_NAME) else None

df_master_goc = parse_excel_sheets(xls_file, _file_signature)


# ============================================================
# PHẦN 5: GHÉP MÓN TỰ THÊM (được thêm/quản lý ở trang riêng "➕ Thêm món phát sinh")
# ============================================================
# Việc tải Excel/PDF, nhập tay, và danh sách món tự thêm đã lưu (kèm nút xoá)
# nay nằm ở trang riêng trong thư mục pages/ cho đỡ rối mắt trang chọn tiệc
# này. Ở đây chỉ cần nạp lại từ file 'mon_tu_them.xlsx' đã lưu trên đĩa (nếu
# trang kia chưa được mở trong phiên làm việc hiện tại) rồi ghép vào df_master.
if "extra_dishes_df" not in st.session_state:
    st.session_state.extra_dishes_df = load_mon_tu_them()

if not st.session_state.extra_dishes_df.empty:
    df_master = pd.concat([df_master_goc, st.session_state.extra_dishes_df], ignore_index=True)
else:
    df_master = df_master_goc


# ============================================================
# PHẦN 6A: PHÂN LOẠI & THỨ TỰ NGUYÊN LIỆU (NVL chính -> phụ -> khô -> gia vị)
# ============================================================

NHOM_THU_TU = {"NVL chính": 0, "NVL phụ": 1, "Đồ khô": 2, "Gia vị": 3}

# Nhận diện theo thứ tự ưu tiên (gà -> cá -> bò -> lợn -> ... như bạn yêu cầu)
UU_TIEN_NVL_CHINH = [
    "gà", "vịt", "ngan", "ngỗng", "chim",
    "cá", "tôm", "mực", "cua", "ốc", "ếch", "lươn", "sò", "ngao", "hàu", "ba ba",
    "bò", "lợn", "heo", "chân giò", "giò lụa", "móng giò", "xương ống", "ruốc", "dê",
]

# Ngoại lệ: các mặt hàng vẫn tính là "Đồ khô" (theo cách bảo quản/sử dụng lâu
# dài) dù tên có ghi "tươi" -> để không bị luật loại trừ "tươi" ở dưới chặn nhầm.
DO_KHO_BAT_CHAP_TUOI = ["riềng"]

TU_KHOA_DO_KHO = [
    "nấm hương", "nấm đông cô", "mộc nhĩ", "xuyên hương", "hạt sen",
    "trân châu", "miến", "măng khô", "tôm khô", "cá khô", "mực khô", "bún khô",
    "bánh đa", "phở khô", "nấm khô", "táo tàu", "táo đỏ", "kỷ tử", "kỳ tử", "hạt dẻ", "nấm tuyết",
    "giấy bạc", "long nhãn", "lạc nhân", "vừng rang tay", "mạch nha", "vani",
    "lạc rang", "măng vầu", "ngó sen", "quế", "riềng", "thảo quả",
]

TU_KHOA_GIA_VI = [
    "muối", "đường", "mì chính", "mỳ chính", "hạt nêm", "nước mắm", "dầu hào",
    "tương", "xì dầu", "dấm", "giấm", "hạt tiêu", "tiêu đen", "tiêu xay", "tiêu hạt",
    "ớt bột", "bột ngọt", "dầu ăn", "dầu mè", "dầu oliu", "dầu ô liu", "dầu ớt", "mật ong",
    "sữa hoa hồng", "bột canh", "sa tế", "nước sốt", "sốt",
    "gia vị", "bột nêm", "điều màu", "mắm tôm", "mắm nêm", "bột",
    "cốt gà", "bơ pháp", "kikoman", "lẩu sáu", "ngô kem",
    "vang đỏ", "rượu vang", "kem tươi", "mù tạt", "sữa đặc", "mayonnais", "mayonnaise", "mẻ chua", "mẻ",
]

# Các từ/cụm từ báo hiệu đây là SẢN PHẨM CHẾ BIẾN/GIA VỊ làm TỪ 1 loại NVL
# chính, chứ không phải bản thân NVL chính đó -> phải kiểm tra và xếp vào
# Gia vị TRƯỚC KHI so khớp với danh sách NVL chính. Nếu không, các tên như
# "Bột thịt gà", "Mắm tôm", "Súp nền bò", "Cốt gà" sẽ bị bắt nhầm vào NVL chính
# chỉ vì trùng âm tiết "gà/tôm/bò". Cần thêm trường hợp tương tự thì chỉ cần
# thêm từ/cụm từ vào đây.
DAU_HIEU_GIA_VI_UU_TIEN = [
    "bột", "mắm", "súp nền", "nước cốt", "nước hầm", "nước dùng", "cốt dừa", "cốt gà",
]

# Tương tự: chữ "khô" luôn báo hiệu đây là hàng khô/bảo quản lâu, phải kiểm tra
# TRƯỚC nhóm NVL chính. Nếu không, "Cá khô", "Tôm nõn khô" sẽ bị bắt nhầm vào
# NVL chính chỉ vì trùng âm tiết "cá/tôm".
DAU_HIEU_DO_KHO_UU_TIEN = ["khô"]

# Nhóm NVL phụ, xếp NẶNG -> NHẸ theo yêu cầu của bạn (có thể chỉnh lại thứ tự này)
UU_TIEN_NVL_PHU = [
    "bí đỏ", "bí xanh", "khoai tây", "khoai lang", "khoai môn", "khoai sọ",
    "dứa",
    "su hào", "cà rốt", "củ cải", "bắp cải", "su su", "cải thảo",
    "súp lơ", "lơ xanh", "lơ trắng", "cà chua", "dưa chuột", "đậu cove", "đậu hà lan",
    "rau muống", "cải ngọt", "cải xanh", "cải chíp", "rau cải", "xà lách", "rau thơm", "rau mùi",
    "hành tây", "hành lá", "hành khô", "tỏi", "gừng", "sả", "ớt",
    "giá đỗ", "giá",
    "trứng gà", "trứng vịt", "trứng cút", "trứng",
    "đậu phụ", "đậu",
]


def _tim_thu_tu(text_lower, danh_sach_tu_khoa):
    """So khớp theo RANH GIỚI TỪ (không phải chuỗi con) — tránh việc 1 từ khoá
    ngắn (VD "ốc") vô tình khớp giữa 1 từ khác không liên quan (VD "gốc")."""
    for i, kw in enumerate(danh_sach_tu_khoa):
        if re.search(r"\b" + re.escape(kw.strip()) + r"\b", text_lower):
            return i
    return None


def phan_loai_va_uu_tien_nvl(ten_nvl):
    """Trả về (Tên nhóm, thứ tự ưu tiên trong nhóm) dựa trên từ khoá tên nguyên liệu."""
    t = str(ten_nvl).lower()

    # Ưu tiên tuyệt đối: nếu tên có từ báo hiệu "đây là gia vị/chế biến sẵn"
    # (bột, mắm, súp nền, cốt gà...) thì xếp Gia vị ngay, tránh bị các từ khoá
    # NVL chính (gà, tôm, bò...) bắt nhầm vì trùng âm tiết.
    if _tim_thu_tu(t, DAU_HIEU_GIA_VI_UU_TIEN) is not None:
        p = _tim_thu_tu(t, TU_KHOA_GIA_VI)
        return "Gia vị", p if p is not None else len(TU_KHOA_GIA_VI)

    # Tương tự: nếu tên có chữ "khô" thì luôn xếp Đồ khô ngay, tránh bị từ khoá
    # NVL chính (cá, tôm...) bắt nhầm (VD "Cá khô", "Tôm nõn khô").
    if _tim_thu_tu(t, DAU_HIEU_DO_KHO_UU_TIEN) is not None:
        p = _tim_thu_tu(t, TU_KHOA_DO_KHO)
        return "Đồ khô", p if p is not None else len(TU_KHOA_DO_KHO)

    # "Trứng" luôn xếp vào NVL phụ dù tên có kèm "gà/vịt/cút" (VD "trứng gà" không
    # phải thịt gà) -> kiểm tra loại trừ này trước khi khớp nhóm NVL chính.
    if not re.search(r"\btrứng\b", t):
        p = _tim_thu_tu(t, UU_TIEN_NVL_CHINH)
        if p is not None:
            return "NVL chính", p

    # Đồ khô: loại trừ nếu tên có chữ "tươi" (VD "nấm hương tươi", "hạt sen tươi"
    # là hàng tươi, không phải hàng khô bảo quản lâu) -> rơi xuống nhóm NVL phụ.
    # Trừ 1 số mặt hàng trong DO_KHO_BAT_CHAP_TUOI (VD "riềng tươi xay" vẫn
    # tính là đồ khô/gia vị thơm dùng lâu dài).
    p = _tim_thu_tu(t, TU_KHOA_DO_KHO)
    if p is not None and (not re.search(r"\btươi\b", t) or _tim_thu_tu(t, DO_KHO_BAT_CHAP_TUOI) is not None):
        return "Đồ khô", p

    p = _tim_thu_tu(t, TU_KHOA_GIA_VI)
    if p is not None:
        return "Gia vị", p

    p = _tim_thu_tu(t, UU_TIEN_NVL_PHU)
    if p is not None:
        return "NVL phụ", p

    # Không khớp từ khoá nào -> tạm xếp vào cuối nhóm NVL phụ
    return "NVL phụ", len(UU_TIEN_NVL_PHU)


def _key_sap_xep(col):
    """Hạ chữ thường khi sắp xếp cột tên (cột chữ) để không phân biệt hoa/thường; giữ nguyên cột số."""
    if col.dtype == object:
        return col.str.lower()
    return col


# ============================================================
# PHẦN 6B: CHỌN MÓN (thêm từng món một, tránh lỗi Backspace xoá nhầm hàng loạt
# vốn là hành vi mặc định của widget multiselect khi ô nhập đang trống)
# ============================================================

default_mam = st.sidebar.number_input("Số mâm mặc định cho món mới chọn:", min_value=1, max_value=500, value=15)

if not df_master.empty:
    danh_sach_mon = sorted(df_master["Tên Món"].unique())

    if "danh_sach_da_chon" not in st.session_state:
        st.session_state.danh_sach_da_chon = []
    if "mam_dict" not in st.session_state:
        st.session_state.mam_dict = {}
    if "saved_parties" not in st.session_state:
        st.session_state.saved_parties = load_saved_parties()
    if "tiec_dang_mo" not in st.session_state:
        st.session_state.tiec_dang_mo = None  # tên tiệc đang chỉnh sửa (None = tiệc mới, chưa lưu lần nào)

    with st.container(border=True):
        with st.expander("💾 Tiệc đã lưu (tải lại 1 danh sách món + số mâm đã lưu trước đó)", expanded=False):
            if not st.session_state.saved_parties:
                st.caption("Chưa có tiệc nào được lưu. Chọn món + số mâm ở dưới rồi lưu lại ở mục '💾 Lưu tiệc này' bên dưới.")
            else:
                for ten_tiec in list(st.session_state.saved_parties.keys()):
                    c1, c2, c3 = st.columns([5, 1.3, 1])
                    with c1:
                        so_mon = len(st.session_state.saved_parties[ten_tiec].get("mon", []))
                        st.write(f"**{ten_tiec}** ({so_mon} món)")
                    with c2:
                        if st.button("📂 Tải", key=f"tai_tiec_{ten_tiec}", use_container_width=True):
                            du_lieu = st.session_state.saved_parties[ten_tiec]
                            # Chỉ nạp lại những món vẫn còn tồn tại trong dữ liệu hiện tại
                            # (phòng trường hợp file Google Sheet gốc đã đổi/xoá món đó).
                            mon_con_hop_le = [m for m in du_lieu.get("mon", []) if m in danh_sach_mon]
                            st.session_state.danh_sach_da_chon = mon_con_hop_le
                            mam_da_luu = du_lieu.get("mam", {})
                            st.session_state.mam_dict.update(mam_da_luu)

                            # Nạp luôn bảng chi tiết/tổng hợp đã lưu sẵn làm cache — nếu
                            # món & số mâm giữ nguyên như lúc lưu thì hiện ngay, không
                            # phải tính lại (chỉ tính lại khi bạn sửa món hoặc sửa mâm).
                            if mon_con_hop_le and len(mon_con_hop_le) == len(du_lieu.get("mon", [])):
                                st.session_state.cached_chi_tiet = pd.DataFrame(du_lieu.get("chi_tiet", []))
                                st.session_state.cached_tong_hop = pd.DataFrame(du_lieu.get("tong_hop", []))
                                st.session_state.cache_signature = tuple(
                                    sorted({m: mam_da_luu.get(m) for m in mon_con_hop_le}.items())
                                )
                            else:
                                # Có món trong tiệc đã lưu không còn tồn tại nữa -> buộc tính lại từ đầu.
                                st.session_state.pop("cache_signature", None)
                                if len(mon_con_hop_le) < len(du_lieu.get("mon", [])):
                                    st.warning(
                                        f"Tiệc '{ten_tiec}' có {len(du_lieu.get('mon', [])) - len(mon_con_hop_le)} "
                                        "món không còn trong dữ liệu hiện tại nên đã bị bỏ qua."
                                    )
                            st.success(f"Đã tải tiệc '{ten_tiec}'.")
                            st.session_state.tiec_dang_mo = ten_tiec
                            st.rerun()
                    with c3:
                        if st.button("🗑️", key=f"xoa_tiec_{ten_tiec}", use_container_width=True):
                            del st.session_state.saved_parties[ten_tiec]
                            save_parties_to_disk(st.session_state.saved_parties)
                            if st.session_state.tiec_dang_mo == ten_tiec:
                                st.session_state.tiec_dang_mo = None
                            st.rerun()

    st.write("")
    with st.container(border=True):
        section_header(
            "🍽️", "1. Lựa chọn thực đơn cho buổi tiệc",
            "Tìm và bấm '➕ Thêm' từng món một — món đã thêm sẽ hiện ở danh sách bên dưới, có nút riêng để xoá từng món.",
        )

        col_pick, col_btn = st.columns([4, 1])
        tuy_chon_con_lai = [m for m in danh_sach_mon if m not in st.session_state.danh_sach_da_chon]
        with col_pick:
            mon_dang_chon = st.selectbox(
                "Tìm món ăn để thêm vào thực đơn:",
                options=tuy_chon_con_lai,
                index=None,
                placeholder="Gõ để tìm món...",
                key=f"mon_dropdown_{len(st.session_state.danh_sach_da_chon)}",
            )
        with col_btn:
            st.write("")
            st.write("")
            if st.button("➕ Thêm", key="btn_them_mon", use_container_width=True, type="primary"):
                if mon_dang_chon and mon_dang_chon not in st.session_state.danh_sach_da_chon:
                    st.session_state.danh_sach_da_chon.append(mon_dang_chon)
                    st.rerun()

        if st.session_state.danh_sach_da_chon:
            st.write("**Thực đơn đã chọn:**")
            for i, mon in enumerate(list(st.session_state.danh_sach_da_chon)):
                c1, c2 = st.columns([9, 1])
                with c1:
                    dish_badge_row(i + 1, mon)
                with c2:
                    if st.button("🗑️ Xoá", key=f"xoa_mon_{i}", use_container_width=True):
                        st.session_state.danh_sach_da_chon.pop(i)
                        if not st.session_state.danh_sach_da_chon:
                            st.session_state.tiec_dang_mo = None  # xoá hết món -> coi như bắt đầu tiệc mới
                        st.rerun()

    mon_da_chon = st.session_state.danh_sach_da_chon

    if mon_da_chon:
        st.write("")
        with st.container(border=True):
            section_header("🥣", "2. Tùy chỉnh số mâm riêng cho từng món")

            mam_phuc_vu = {}
            cols_ui = st.columns(2)

            for idx, mon in enumerate(mon_da_chon):
                if mon not in st.session_state.mam_dict:
                    st.session_state.mam_dict[mon] = default_mam

                col_target = cols_ui[idx % 2]
                with col_target:
                    mam_phuc_vu[mon] = st.number_input(
                        f"Số mâm cho món: **{mon}**",
                        min_value=1,
                        max_value=500,
                        value=st.session_state.mam_dict[mon],
                        key=f"mam_{mon}",
                    )
                    st.session_state.mam_dict[mon] = mam_phuc_vu[mon]

        current_signature = tuple(sorted(mam_phuc_vu.items()))
        cache_hop_le = (
            st.session_state.get("cache_signature") == current_signature
            and st.session_state.get("cached_chi_tiet") is not None
            and not st.session_state.cached_chi_tiet.empty
        )

        if cache_hop_le:
            # Món và số mâm giống hệt lần tính gần nhất (hoặc vừa tải từ tiệc đã lưu)
            # -> dùng lại bảng đã có sẵn, không tính lại từ df_master.
            hien_thi_chi_tiet = st.session_state.cached_chi_tiet
            df_tong_hop_hien_thi = st.session_state.cached_tong_hop
        else:
            df_chon = df_master[df_master["Tên Món"].isin(mon_da_chon)].copy()
            df_chon["Số Mâm"] = df_chon["Tên Món"].map(mam_phuc_vu)
            df_chon["Tổng Cộng"] = df_chon["Định Lượng M10"] * df_chon["Số Mâm"]

            hien_thi_chi_tiet = df_chon[
                ["Menu", "Tên Món", "Số Mâm", "Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10", "Tổng Cộng"]
            ]

            # Gộp theo TÊN NGUYÊN LIỆU là chính (không quan tâm Mã FAST nữa):
            # thực tế Mã FAST có thể ghi khác nhau cho cùng 1 NVL (VD lệch số 0
            # ở đầu: "201142" vs "0201142" đều là "Cà rốt Tàu") nên chỉ cần
            # TRÙNG TÊN (không phân biệt hoa/thường, khoảng trắng thừa đầu/cuối)
            # là coi như cùng 1 NVL -> gộp làm 1, cộng dồn định lượng.
            # Mã FAST/Quy cách/ĐVT hiển thị chung lấy giá trị xuất hiện nhiều
            # nhất trong nhóm.
            def _ten_pho_bien_nhat(s):
                s = s.dropna()
                s = s[s.astype(str).str.strip() != ""]
                if s.empty:
                    return ""
                dem = s.value_counts()
                return dem.index[0]

            df_chon["_ten_chuan_hoa"] = (
                df_chon["Tên Nguyên Liệu"].astype(str).str.strip().str.lower()
            )

            df_tong_hop = df_chon.groupby("_ten_chuan_hoa").agg(
                **{
                    "Mã FAST": ("Mã FAST", _ten_pho_bien_nhat),
                    "Tên Nguyên Liệu": ("Tên Nguyên Liệu", _ten_pho_bien_nhat),
                    "Quy Cách": ("Quy Cách", _ten_pho_bien_nhat),
                    "ĐVT": ("ĐVT", _ten_pho_bien_nhat),
                    "Tổng Cộng": ("Tổng Cộng", "sum"),
                }
            ).reset_index(drop=True)

            df_tong_hop["Tổng Cộng"] = df_tong_hop["Tổng Cộng"].round(3)

            nhom_uu_tien = df_tong_hop["Tên Nguyên Liệu"].apply(phan_loai_va_uu_tien_nvl)
            df_tong_hop["Nhóm NVL"] = [x[0] for x in nhom_uu_tien]
            df_tong_hop["_uu_tien"] = [x[1] for x in nhom_uu_tien]
            df_tong_hop["_nhom_tt"] = df_tong_hop["Nhóm NVL"].map(NHOM_THU_TU)

            df_tong_hop = df_tong_hop.sort_values(
                by=["_nhom_tt", "_uu_tien", "Tên Nguyên Liệu"],
                key=_key_sap_xep,
            ).drop(columns=["_nhom_tt", "_uu_tien"])

            cot_hien_thi = ["Nhóm NVL", "Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Tổng Cộng"]
            df_tong_hop_hien_thi = df_tong_hop[cot_hien_thi]

            # Lưu vào cache của phiên hiện tại — lần rerun sau nếu món/mâm không đổi
            # (VD chỉ mở lại tiệc, hoặc rerun do thao tác khác) sẽ dùng lại luôn.
            st.session_state.cached_chi_tiet = hien_thi_chi_tiet
            st.session_state.cached_tong_hop = df_tong_hop_hien_thi
            st.session_state.cache_signature = current_signature

        st.write("")
        with st.container(border=True):
            section_header("📋", "3. Bảng Chi Tiết Nguyên Liệu Theo Món")
            st.dataframe(hien_thi_chi_tiet, use_container_width=True)

        st.write("")
        with st.container(border=True):
            section_header(
                "📦", "4. Bảng Tổng Hợp Xuất Kho Cuối Cùng (Cộng Dồn Theo Tên Nguyên Liệu)",
                "Sắp xếp theo nhóm: NVL chính (gà, cá, bò, lợn...) → NVL phụ (rau củ, trứng, đậu... nặng đến nhẹ) "
                "→ Đồ khô → Gia vị. Việc phân loại dựa theo từ khoá tên nguyên liệu nên có thể chưa đúng 100% với "
                "các NVL tên lạ/hiếm — báo lại giúp mình để bổ sung từ khoá.",
            )
            st.dataframe(df_tong_hop_hien_thi, use_container_width=True)

            @st.cache_data
            def convert_df_to_excel(df):
                output = BytesIO()
                with pd.ExcelWriter(output, engine="openpyxl") as writer:
                    df.to_excel(writer, index=False, sheet_name="Phieu_Xuat_Kho")
                return output.getvalue()

            excel_data = convert_df_to_excel(df_tong_hop_hien_thi)
            st.download_button(
                label="📥 Tải Xuống Phiếu Xuất Kho (Excel)",
                data=excel_data,
                file_name="Phieu_Xuat_Kho_Linh_Hoat.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )

        st.write("")
        with st.container(border=True):
            section_header(
                "💾", "Lưu tiệc này để dùng lại sau",
                "Lưu lại danh sách món + số mâm + bảng NVL đã tính ở trên thành 1 tiệc có tên riêng. "
                "Lần sau chỉ cần bấm 'Tải' ở mục '💾 Tiệc đã lưu' phía trên — hiện lại ngay danh sách "
                "món/số mâm/bảng NVL đã lưu, không phải tính lại, trừ khi bạn sửa món hoặc sửa số mâm.",
            )

            tiec_dang_mo = st.session_state.tiec_dang_mo

            if tiec_dang_mo and tiec_dang_mo in st.session_state.saved_parties:
                # Đang chỉnh sửa từ 1 tiệc đã mở trước đó -> cho chọn lưu tiếp vào
                # tiệc này (ghi đè) hay tách thành tiệc mới với tên khác.
                che_do_luu = st.radio(
                    "Bạn muốn:",
                    options=[f"💾 Lưu tiếp vào tiệc hiện tại: '{tiec_dang_mo}'", "🆕 Lưu thành tiệc mới (tên khác)"],
                    key="che_do_luu_tiec",
                )
                dang_luu_moi = che_do_luu.startswith("🆕")
            else:
                che_do_luu = None
                dang_luu_moi = True  # chưa mở tiệc nào -> mặc định coi như tạo mới

            if dang_luu_moi:
                col_ten_tiec, col_btn_luu = st.columns([4, 1])
                with col_ten_tiec:
                    ten_tiec_luu = st.text_input(
                        "Đặt tên cho tiệc này:", key="ten_tiec_luu_input", label_visibility="collapsed",
                        placeholder="VD: Tiệc cưới nhà anh A - 20/10",
                    )
                with col_btn_luu:
                    luu_tiec_clicked = st.button("💾 Lưu tiệc", key="btn_luu_tiec", use_container_width=True, type="primary")
            else:
                ten_tiec_luu = tiec_dang_mo
                luu_tiec_clicked = st.button(f"💾 Lưu tiếp vào '{tiec_dang_mo}'", key="btn_luu_tiec_cu", type="primary")

            if luu_tiec_clicked:
                if not ten_tiec_luu.strip():
                    st.warning("Vui lòng đặt tên cho tiệc trước khi lưu.")
                elif dang_luu_moi and ten_tiec_luu.strip() in st.session_state.saved_parties:
                    st.warning(f"Tên tiệc '{ten_tiec_luu.strip()}' đã tồn tại — đặt tên khác hoặc chọn 'Lưu tiếp vào tiệc hiện tại' nếu đúng ý bạn.")
                else:
                    st.session_state.saved_parties[ten_tiec_luu.strip()] = {
                        "mon": list(mon_da_chon),
                        "mam": {mon: int(mam_phuc_vu[mon]) for mon in mon_da_chon},
                        "chi_tiet": hien_thi_chi_tiet.to_dict(orient="records"),
                        "tong_hop": df_tong_hop_hien_thi.to_dict(orient="records"),
                        "ngay_luu": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
                    }
                    save_parties_to_disk(st.session_state.saved_parties)
                    st.session_state.tiec_dang_mo = ten_tiec_luu.strip()
                    st.success(f"Đã lưu tiệc '{ten_tiec_luu.strip()}'.")
                    st.rerun()
    else:
        st.info("💡 Hãy chọn ít nhất một món ăn ở khung bên trên để hiển thị bảng tùy chỉnh số mâm.")
else:
    st.warning("⚠️ Không thể tải dữ liệu. Vui lòng kiểm tra lại kết nối mạng hoặc bấm nút 'Cập nhật ngay bản mới từ Drive' ở thanh bên trái.")
