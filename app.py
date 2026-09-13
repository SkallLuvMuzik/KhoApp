import streamlit as st
import pandas as pd
import requests
import os
import time
import datetime
import json
from io import BytesIO

st.set_page_config(page_title="Hệ Thống Tính Xuất Kho - Trống Đồng Palace", layout="wide")

st.title("📦 Hệ Thống Tính Toán Xuất Kho - Trống Đồng Palace")
st.write("Ứng dụng chạy siêu tốc với cơ chế tự động lưu file offline và kiểm tra cập nhật mỗi tuần một lần.")

# ============================================================
# PHẦN 1: TẢI / ĐỌC FILE GỐC TỪ GOOGLE DRIVE (OFFLINE-FIRST)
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


st.sidebar.header("⚙️ Quản Lý Dữ Liệu")
if st.sidebar.button("🔄 Cập nhật ngay bản mới từ Drive"):
    st.cache_data.clear()
    xls_file = get_excel_data_source(force_update=True)
else:
    xls_file = get_excel_data_source(force_update=False)

# "Chữ ký" của file offline (thời gian sửa đổi cuối) dùng làm khoá cache,
# để cache tự làm mới mỗi khi file offline có bản mới.
_file_signature = os.path.getmtime(LOCAL_FILE_NAME) if os.path.exists(LOCAL_FILE_NAME) else None


# ============================================================
# PHẦN 2: DANH SÁCH SHEET ĐƯỢC XỬ LÝ (theo phân loại thủ công của người dùng)
# ============================================================

# Các sheet không có nhu cầu lấy dữ liệu -> bỏ qua hoàn toàn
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

# Sheet có nhiều cột định lượng riêng biệt cho cùng 1 nguyên liệu (phải tách
# thành nhiều "món" khác nhau theo từng cột, thay vì chỉ lấy 1 cột M10)
MULTI_TIER_SHEETS = {
    "Sự kiện trường học": ["TRUNG HỌC", "TIỂU HỌC"],
}

# Mọi sheet khác không nằm trong 2 danh sách trên (VD: Psinh duyệt email,
# TVTĐ V3.3, Menu Cơm VP, Menu Tour, 7 món lẩu + bún, Định lượng Món thêm lẩu,
# Menu giá rẻ_Món mới, Tôm hấp CN cao, Tàu hũ tươi, Menu Mầm non, Tiệc trà,
# Fingerfood1/2/3...) đều được xử lý theo đường chuẩn: dò khối "ĐỊNH LƯỢNG FAST"
# rồi lấy cột ngay sau ĐVT làm định lượng, không ép buộc nhãn cột phải là "M10"
# (vì có sheet dùng nhãn khác như "50 pax", "ĐỊNH LƯỢNG" chung...).


# ============================================================
# PHẦN 3: DÒ CỘT THEO TÊN HEADER (thay vì số cột cố định)
# ============================================================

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


def parse_single_sheet(df, base, sheet_name, qty_col=None, dish_suffix=""):
    """
    Tách 1 sheet thô thành các dòng nguyên liệu chuẩn hoá.
    qty_col: cột định lượng cần lấy (mặc định = cột ngay sau ĐVT, tức base['dl_fast_base'] + 1).
    dish_suffix: hậu tố thêm vào tên món, dùng khi 1 sheet có nhiều "tầng" định lượng
                 (VD: " - TRUNG HỌC", " - TIỂU HỌC") để phân biệt thành các món riêng.
    """
    ma_fast_c, ten_c, qc_c, dvt_c = base["ma_fast"], base["ten"], base["quy_cach"], base["dvt"]
    if qty_col is None:
        qty_col = base["dl_fast_base"] + 1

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

        if pd.isna(ma_fast) and pd.notna(ten_mon_or_nvl):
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

        if pd.notna(ma_fast) and str(ma_fast).strip() not in ("nan", "MÃ FAST NVL", "#REF!"):
            ma_str = str(ma_fast).strip()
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

        if sheet in MULTI_TIER_SHEETS:
            for i, label in enumerate(MULTI_TIER_SHEETS[sheet], start=1):
                qty_col = base["dl_fast_base"] + i
                all_parsed.append(
                    parse_single_sheet(df, base, sheet, qty_col=qty_col, dish_suffix=f" - {label}")
                )
        else:
            all_parsed.append(parse_single_sheet(df, base, sheet))

    if not all_parsed:
        return pd.DataFrame()
    return pd.concat(all_parsed, ignore_index=True)


df_master_goc = parse_excel_sheets(xls_file, _file_signature)


# ============================================================
# PHẦN 4: BẢNG ĐƠN GIẢN (dùng cho file Excel/PDF thêm món không theo layout gốc)
# ============================================================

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
    """Thử đọc file Excel thêm món: ưu tiên layout chuẩn, rồi tới bảng đơn giản."""
    xls_new = pd.ExcelFile(uploaded_file)
    for sheet in xls_new.sheet_names:
        raw = pd.read_excel(xls_new, sheet_name=sheet, header=None)
        base = locate_base_columns(raw)
        if base is not None:
            parsed = parse_single_sheet(raw, base, sheet)
            if not parsed.empty:
                return parsed
    raw0 = pd.read_excel(xls_new, sheet_name=0, header=None)
    return try_autodetect_simple_table(raw0)


# ============================================================
# PHẦN 5: THÊM MÓN PHÁT SINH TẠM THỜI (chỉ trong phiên hiện tại)
# ============================================================

if "extra_dishes_df" not in st.session_state:
    st.session_state.extra_dishes_df = pd.DataFrame(
        columns=["Menu", "Tên Món", "Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"]
    )

st.markdown("---")
st.subheader("➕ Thêm món phát sinh tạm thời (chỉ dùng cho phiên làm việc này)")
st.caption("Món thêm ở đây KHÔNG được lưu vào file gốc và sẽ mất khi bạn tải lại trang. Dùng khi có món mới ngoài Google Sheet.")

tab_xlsx, tab_pdf, tab_manual = st.tabs(["📊 Thêm từ file Excel", "📄 Thêm từ file PDF", "✍️ Nhập tay thủ công"])

with tab_xlsx:
    up_xlsx = st.file_uploader("Tải lên file Excel định lượng món mới", type=["xlsx"], key="upload_xlsx_extra")
    if up_xlsx is not None:
        dish_name_x = st.text_input("Tên món (để hiển thị trong danh sách chọn món):", key="dishname_xlsx")
        try:
            parsed = parse_uploaded_excel(up_xlsx)
        except Exception as e:
            parsed = None
            st.error(f"Không đọc được file: {e}")

        if parsed is not None and not parsed.empty:
            st.success(f"✅ Đọc được {len(parsed)} dòng nguyên liệu.")
            st.dataframe(parsed[["Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"]], use_container_width=True)
            if dish_name_x.strip() and st.button("➕ Thêm món này vào danh sách chọn", key="btn_add_xlsx"):
                parsed = parsed.copy()
                parsed["Menu"] = "Món tự thêm (phiên này)"
                parsed["Tên Món"] = f"{dish_name_x.strip()} (tự thêm)"
                st.session_state.extra_dishes_df = pd.concat(
                    [st.session_state.extra_dishes_df, parsed], ignore_index=True
                )
                st.success(f"Đã thêm '{dish_name_x.strip()}' — kéo xuống mục chọn món bên dưới để dùng.")
                st.rerun()
        elif up_xlsx is not None:
            st.warning("⚠️ Không tự nhận diện được bảng nguyên liệu trong file này. File cần có cột tên nguyên liệu và cột định lượng/số lượng.")

with tab_pdf:
    st.info(
        "File PDF dạng bản in đã đóng dấu/scan thường không đọc chữ tự động chính xác được "
        "(đặc biệt khi có dấu mộc đè lên số liệu). Vì vậy app sẽ hiện ảnh trang PDF để bạn "
        "nhìn và nhập tay vào bảng bên dưới — nhanh và chắc chắn không sai số."
    )
    up_pdf = st.file_uploader("Tải lên file PDF định lượng món mới", type=["pdf"], key="upload_pdf_extra")

    if up_pdf is not None:
        dish_name_p = st.text_input("Tên món (để hiển thị trong danh sách chọn món):", key="dishname_pdf")

        auto_parsed_pdf = None
        try:
            import pdfplumber
            with pdfplumber.open(up_pdf) as pdf:
                for page in pdf.pages:
                    for tbl in page.extract_tables():
                        if tbl and len(tbl) > 1:
                            cand = try_autodetect_simple_table(pd.DataFrame(tbl))
                            if cand is not None and not cand.empty:
                                auto_parsed_pdf = cand
                                break
                    if auto_parsed_pdf is not None:
                        break
        except Exception:
            auto_parsed_pdf = None

        if auto_parsed_pdf is not None and not auto_parsed_pdf.empty:
            st.success("✅ File PDF này đọc được dạng chữ trực tiếp (không phải ảnh scan) — đã tự nhận diện bảng:")
            edited_pdf = st.data_editor(auto_parsed_pdf, num_rows="dynamic", use_container_width=True, key="editor_pdf_auto")
        else:
            try:
                from pdf2image import convert_from_bytes
                up_pdf.seek(0)
                pages_img = convert_from_bytes(up_pdf.read(), dpi=150)
                st.write(f"PDF có {len(pages_img)} trang — xem ảnh bên dưới để nhập liệu:")
                for i, img in enumerate(pages_img):
                    st.image(img, caption=f"Trang {i + 1}", use_container_width=True)
            except Exception as e:
                st.warning(f"Không hiện được ảnh trang PDF ({e}). Vẫn có thể nhập tay ở bảng bên dưới.")

            st.write("Nhập tay dữ liệu nguyên liệu theo ảnh trên (bấm dấu + ở cuối bảng để thêm dòng):")
            edited_pdf = st.data_editor(
                pd.DataFrame(columns=["Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"]),
                num_rows="dynamic",
                use_container_width=True,
                key="editor_pdf_manual",
            )

        if dish_name_p.strip() and st.button("➕ Thêm món này vào danh sách chọn", key="btn_add_pdf"):
            valid_rows = edited_pdf.dropna(subset=["Tên Nguyên Liệu", "Định Lượng M10"]).copy()
            if valid_rows.empty:
                st.warning("Chưa có dòng nguyên liệu hợp lệ nào để thêm (cần ít nhất Tên Nguyên Liệu và Định Lượng M10).")
            else:
                valid_rows["Menu"] = "Món tự thêm (phiên này)"
                valid_rows["Tên Món"] = f"{dish_name_p.strip()} (tự thêm)"
                for col in ["Mã FAST", "Quy Cách", "ĐVT"]:
                    if col not in valid_rows.columns:
                        valid_rows[col] = ""
                st.session_state.extra_dishes_df = pd.concat(
                    [st.session_state.extra_dishes_df, valid_rows], ignore_index=True
                )
                st.success(f"Đã thêm '{dish_name_p.strip()}' — kéo xuống mục chọn món bên dưới để dùng.")
                st.rerun()

with tab_manual:
    st.caption("Dùng khi món mới chỉ có trên ảnh chụp, viết tay, hoặc bạn nhớ công thức trong đầu — không cần file nào cả.")
    dish_name_m = st.text_input("Tên món:", key="dishname_manual")
    st.write("Nhập danh sách nguyên liệu (bấm dấu + ở cuối bảng để thêm dòng):")
    edited_manual = st.data_editor(
        pd.DataFrame(columns=["Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"]),
        num_rows="dynamic",
        use_container_width=True,
        key="editor_manual",
    )

    if dish_name_m.strip() and st.button("➕ Thêm món này vào danh sách chọn", key="btn_add_manual"):
        valid_rows = edited_manual.dropna(subset=["Tên Nguyên Liệu", "Định Lượng M10"]).copy()
        if valid_rows.empty:
            st.warning("Chưa có dòng nguyên liệu hợp lệ nào để thêm (cần ít nhất Tên Nguyên Liệu và Định Lượng M10).")
        else:
            valid_rows["Menu"] = "Món tự thêm (phiên này)"
            valid_rows["Tên Món"] = f"{dish_name_m.strip()} (tự thêm)"
            for col in ["Mã FAST", "Quy Cách", "ĐVT"]:
                if col not in valid_rows.columns:
                    valid_rows[col] = ""
            st.session_state.extra_dishes_df = pd.concat(
                [st.session_state.extra_dishes_df, valid_rows], ignore_index=True
            )
            st.success(f"Đã thêm '{dish_name_m.strip()}' — kéo xuống mục chọn món bên dưới để dùng.")
            st.rerun()

if not st.session_state.extra_dishes_df.empty:
    st.caption("📌 Món đã thêm tạm thời trong phiên này:")
    st.dataframe(
        st.session_state.extra_dishes_df[["Tên Món", "Tên Nguyên Liệu", "ĐVT", "Định Lượng M10"]],
        use_container_width=True,
    )
    if st.button("🗑️ Xoá hết món tự thêm (phiên này)"):
        st.session_state.extra_dishes_df = pd.DataFrame(
            columns=["Menu", "Tên Món", "Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"]
        )
        st.rerun()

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
    "trân châu", "miến", "măng khô", "tôm khô", "mực khô", "bún khô",
    "bánh đa", "phở khô", "nấm khô", "táo tàu", "kỷ tử", "kỳ tử", "hạt dẻ", "nấm tuyết",
    "giấy bạc", "long nhãn", "lạc nhân", "vừng rang tay", "mạch nha", "vani",
    "lạc rang", "măng vầu", "mẻ chua", "mẻ", "ngó sen", "quế", "riềng", "thảo quả", "tiêu hạt",
]

TU_KHOA_GIA_VI = [
    "muối", "đường", "mì chính", "mỳ chính", "hạt nêm", "nước mắm", "dầu hào",
    "tương", "xì dầu", "dấm", "giấm", "hạt tiêu", "tiêu đen", "tiêu xay",
    "ớt bột", "bột ngọt", "dầu ăn", "dầu mè", "dầu oliu", "dầu ô liu", "dầu ớt", "mật ong",
    "sữa hoa hồng", "bột canh", "sa tế", "nước sốt", "sốt ",
    "gia vị", "bột nêm", "hạt điều màu", "mắm tôm", "mắm nêm", "bột",
    "cốt gà", "bơ pháp", "kikoman", "lẩu sáu", "ngô kem",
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
    for i, kw in enumerate(danh_sach_tu_khoa):
        if kw in text_lower:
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

    # "Trứng" luôn xếp vào NVL phụ dù tên có kèm "gà/vịt/cút" (VD "trứng gà" không
    # phải thịt gà) -> kiểm tra loại trừ này trước khi khớp nhóm NVL chính.
    if "trứng" not in t:
        p = _tim_thu_tu(t, UU_TIEN_NVL_CHINH)
        if p is not None:
            return "NVL chính", p

    # Đồ khô: loại trừ nếu tên có chữ "tươi" (VD "nấm hương tươi", "hạt sen tươi"
    # là hàng tươi, không phải hàng khô bảo quản lâu) -> rơi xuống nhóm NVL phụ.
    # Trừ 1 số mặt hàng trong DO_KHO_BAT_CHAP_TUOI (VD "riềng tươi xay" vẫn
    # tính là đồ khô/gia vị thơm dùng lâu dài).
    p = _tim_thu_tu(t, TU_KHOA_DO_KHO)
    if p is not None and ("tươi" not in t or _tim_thu_tu(t, DO_KHO_BAT_CHAP_TUOI) is not None):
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

    st.markdown("---")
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
                    if st.button("📂 Tải", key=f"tai_tiec_{ten_tiec}"):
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
                    if st.button("🗑️", key=f"xoa_tiec_{ten_tiec}"):
                        del st.session_state.saved_parties[ten_tiec]
                        save_parties_to_disk(st.session_state.saved_parties)
                        if st.session_state.tiec_dang_mo == ten_tiec:
                            st.session_state.tiec_dang_mo = None
                        st.rerun()

    st.subheader("1. Lựa chọn thực đơn cho buổi tiệc")
    st.caption("Tìm và bấm '➕ Thêm' từng món một — món đã thêm sẽ hiện ở danh sách bên dưới, có nút riêng để xoá từng món.")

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
        if st.button("➕ Thêm", key="btn_them_mon", use_container_width=True):
            if mon_dang_chon and mon_dang_chon not in st.session_state.danh_sach_da_chon:
                st.session_state.danh_sach_da_chon.append(mon_dang_chon)
                st.rerun()

    if st.session_state.danh_sach_da_chon:
        st.write("**Thực đơn đã chọn:**")
        for i, mon in enumerate(list(st.session_state.danh_sach_da_chon)):
            c1, c2 = st.columns([9, 1])
            with c1:
                st.write(f"{i + 1}. {mon}")
            with c2:
                if st.button("🗑️ Xoá", key=f"xoa_mon_{i}"):
                    st.session_state.danh_sach_da_chon.pop(i)
                    if not st.session_state.danh_sach_da_chon:
                        st.session_state.tiec_dang_mo = None  # xoá hết món -> coi như bắt đầu tiệc mới
                    st.rerun()

    mon_da_chon = st.session_state.danh_sach_da_chon

    if mon_da_chon:
        st.markdown("---")
        st.subheader("2. Tùy chỉnh số mâm riêng cho từng món")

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

            # Gộp theo Mã FAST là chính: trùng Mã FAST chắc chắn là cùng 1 NVL,
            # dù tên/quy cách ghi hơi khác nhau giữa các món (VD "Ớt ngố" vs
            # "ớt sừng" phát sinh ở 2 món khác nhau) -> lấy tên/quy cách/ĐVT
            # xuất hiện nhiều nhất làm tên hiển thị chung, cộng dồn số lượng.
            def _ten_pho_bien_nhat(s):
                s = s.dropna()
                s = s[s.astype(str).str.strip() != ""]
                if s.empty:
                    return ""
                dem = s.value_counts()
                return dem.index[0]

            co_ma = df_chon["Mã FAST"].astype(str).str.strip() != ""
            df_co_ma = df_chon[co_ma]
            df_khong_ma = df_chon[~co_ma]

            phan_co_ma = df_co_ma.groupby("Mã FAST").agg(
                **{
                    "Tên Nguyên Liệu": ("Tên Nguyên Liệu", _ten_pho_bien_nhat),
                    "Quy Cách": ("Quy Cách", _ten_pho_bien_nhat),
                    "ĐVT": ("ĐVT", _ten_pho_bien_nhat),
                    "Tổng Cộng": ("Tổng Cộng", "sum"),
                }
            ).reset_index()

            if not df_khong_ma.empty:
                # Phòng trường hợp hiếm gặp: dòng không có Mã FAST -> vẫn gộp
                # theo tên/quy cách/ĐVT như cách cũ để không gộp nhầm các NVL
                # khác nhau mà thiếu mã.
                phan_khong_ma = (
                    df_khong_ma.groupby(["Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT"])["Tổng Cộng"]
                    .sum()
                    .reset_index()
                )
                df_tong_hop = pd.concat([phan_co_ma, phan_khong_ma], ignore_index=True)
            else:
                df_tong_hop = phan_co_ma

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

        st.markdown("---")
        st.subheader("3. Bảng Chi Tiết Nguyên Liệu Theo Món")
        st.dataframe(hien_thi_chi_tiet, use_container_width=True)

        st.markdown("---")
        st.subheader("4. Bảng Tổng Hợp Xuất Kho Cuối Cùng (Cộng Dồn Theo Mã FAST)")
        st.caption(
            "Sắp xếp theo nhóm: NVL chính (gà, cá, bò, lợn...) → NVL phụ (rau củ, trứng, đậu... nặng đến nhẹ) "
            "→ Đồ khô → Gia vị. Việc phân loại dựa theo từ khoá tên nguyên liệu nên có thể chưa đúng 100% với "
            "các NVL tên lạ/hiếm — báo lại giúp mình để bổ sung từ khoá."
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
        )

        st.markdown("---")
        st.subheader("💾 Lưu tiệc này để dùng lại sau")
        st.caption(
            "Lưu lại danh sách món + số mâm + bảng NVL đã tính ở trên thành 1 tiệc có tên riêng. "
            "Lần sau chỉ cần bấm 'Tải' ở mục '💾 Tiệc đã lưu' phía trên — hiện lại ngay danh sách "
            "món/số mâm/bảng NVL đã lưu, không phải tính lại, trừ khi bạn sửa món hoặc sửa số mâm."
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
                luu_tiec_clicked = st.button("💾 Lưu tiệc", key="btn_luu_tiec", use_container_width=True)
        else:
            ten_tiec_luu = tiec_dang_mo
            luu_tiec_clicked = st.button(f"💾 Lưu tiếp vào '{tiec_dang_mo}'", key="btn_luu_tiec_cu")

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

