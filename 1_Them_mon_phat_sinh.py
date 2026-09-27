import streamlit as st
import pandas as pd

from common import (
    MON_TU_THEM_FILE,
    CAC_COT_MON_TU_THEM,
    load_mon_tu_them,
    save_mon_tu_them,
    parse_uploaded_excel,
    try_autodetect_simple_table,
    giao_dien_dan_va_ghep,
    apply_custom_css,
    hero_title,
    section_header,
)

st.set_page_config(page_title="Thêm món phát sinh - Trống Đồng Palace", layout="wide")

# Đồng bộ theme "Dark Elegant - Navy & Gold" với trang chính (chỉ CSS).
apply_custom_css()

# ============================================================
# PHẦN 5: MÓN TỰ THÊM (từ Excel/PDF/nhập tay) — LƯU VĨNH VIỄN TRÊN ĐĨA
# ============================================================
# Trang này tách riêng từ trang chọn tiệc chính (theo cơ chế multi-page của
# Streamlit, thư mục pages/) để trang chính đỡ rối mắt. Mọi hằng số / hàm dùng
# chung (đọc-ghi file mon_tu_them.xlsx, parse Excel/PDF...) nằm ở common.py.

if "extra_dishes_df" not in st.session_state:
    st.session_state.extra_dishes_df = load_mon_tu_them()

hero_title(
    "➕ Thêm Món Phát Sinh",
    f"Món thêm ở đây được lưu vào file '{MON_TU_THEM_FILE}' ngay trên máy — vẫn còn nguyên sau khi "
    "tải lại trang hoặc mở app vào lần sau, không cần thêm lại. Dùng khi có món mới ngoài Google Sheet. "
    "Sau khi thêm, quay lại trang <b>'Hệ Thống Tính Xuất Kho'</b> ở menu bên trái để chọn món này vào tiệc.",
)

tab_xlsx, tab_pdf, tab_manual = st.tabs(["📊 Thêm từ file Excel", "📄 Thêm từ file PDF", "✍️ Nhập tay thủ công"])

with tab_xlsx:
    with st.container(border=True):
        section_header("📊", "Tải lên file Excel định lượng món mới")
        up_xlsx = st.file_uploader("Tải lên file Excel định lượng món mới", type=["xlsx"], key="upload_xlsx_extra", label_visibility="collapsed")
        if up_xlsx is not None:
            try:
                parsed, dung_layout_chuan = parse_uploaded_excel(up_xlsx)
            except Exception as e:
                parsed, dung_layout_chuan = None, False
                st.error(f"Không đọc được file: {e}")

            if parsed is not None and not parsed.empty and dung_layout_chuan:
                # File đã có sẵn cấu trúc món/nguyên liệu chuẩn (giống layout Google
                # Sheet gốc) -> có thể chứa NHIỀU món, tên món đã tách sẵn theo file,
                # không cần và không nên ghi đè bằng 1 tên nhập tay duy nhất.
                so_mon = parsed["Tên Món"].nunique()
                st.success(f"✅ Nhận diện được {so_mon} món, tổng {len(parsed)} dòng nguyên liệu — giữ nguyên tên món theo file:")
                st.dataframe(parsed[["Tên Món", "Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"]], use_container_width=True)
                if st.button(f"➕ Thêm {so_mon} món này vào danh sách chọn (lưu vĩnh viễn)", key="btn_add_xlsx", type="primary"):
                    parsed = parsed.copy()
                    parsed["Menu"] = "Món tự thêm"
                    parsed["Tên Món"] = parsed["Tên Món"] + " [tự thêm]"
                    st.session_state.extra_dishes_df = pd.concat(
                        [st.session_state.extra_dishes_df, parsed[CAC_COT_MON_TU_THEM]], ignore_index=True
                    )
                    save_mon_tu_them(st.session_state.extra_dishes_df)
                    st.success(f"Đã lưu {so_mon} món — sang trang chọn tiệc để dùng, kể cả lần sau mở lại app.")
                    st.rerun()
            elif parsed is not None and not parsed.empty:
                # Không khớp layout chuẩn -> rơi vào bảng đơn giản, coi cả file là 1 món,
                # cần người dùng tự đặt tên vì file không có cấu trúc tách tên món.
                dish_name_x = st.text_input("Tên món (để hiển thị trong danh sách chọn món):", key="dishname_xlsx")
                st.success(f"✅ Đọc được {len(parsed)} dòng nguyên liệu (dạng bảng đơn giản, không tách tên món theo file).")
                st.dataframe(parsed[["Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"]], use_container_width=True)
                if dish_name_x.strip() and st.button("➕ Thêm món này vào danh sách chọn (lưu vĩnh viễn)", key="btn_add_xlsx_simple", type="primary"):
                    parsed = parsed.copy()
                    parsed["Menu"] = "Món tự thêm"
                    parsed["Tên Món"] = f"{dish_name_x.strip()} [tự thêm]"
                    st.session_state.extra_dishes_df = pd.concat(
                        [st.session_state.extra_dishes_df, parsed[CAC_COT_MON_TU_THEM]], ignore_index=True
                    )
                    save_mon_tu_them(st.session_state.extra_dishes_df)
                    st.success(f"Đã lưu '{dish_name_x.strip()}' — sang trang chọn tiệc để dùng, kể cả lần sau mở lại app.")
                    st.rerun()
            elif up_xlsx is not None:
                st.warning("⚠️ Không tự nhận diện được bảng nguyên liệu trong file này. File cần có cột tên nguyên liệu và cột định lượng/số lượng.")

with tab_pdf:
    with st.container(border=True):
        section_header("📄", "Tải lên file PDF định lượng món mới")
        st.info(
            "File PDF dạng bản in đã đóng dấu/scan thường không đọc chữ tự động chính xác được "
            "(đặc biệt khi có dấu mộc đè lên số liệu). Vì vậy app sẽ hiện ảnh trang PDF để bạn "
            "nhìn và nhập tay vào bảng bên dưới — nhanh và chắc chắn không sai số."
        )
        up_pdf = st.file_uploader("Tải lên file PDF định lượng món mới", type=["pdf"], key="upload_pdf_extra", label_visibility="collapsed")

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

                st.write("Nhập tay dữ liệu nguyên liệu theo ảnh trên (bấm dấu + ở cuối bảng để thêm dòng, hoặc dán nhanh ở mục bên dưới):")
                if "pdf_manual_df" not in st.session_state:
                    st.session_state.pdf_manual_df = pd.DataFrame(columns=["Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"])
                if "pdf_manual_df_version" not in st.session_state:
                    st.session_state.pdf_manual_df_version = 0

                edited_pdf = st.data_editor(
                    st.session_state.pdf_manual_df,
                    num_rows="dynamic",
                    use_container_width=True,
                    key=f"editor_pdf_manual_{st.session_state.pdf_manual_df_version}",
                )

                df_ghep_moi_pdf = giao_dien_dan_va_ghep("pdf_manual", edited_pdf)
                if df_ghep_moi_pdf is not None:
                    st.session_state.pdf_manual_df = df_ghep_moi_pdf
                    st.session_state.pdf_manual_df_version += 1
                    st.rerun()

            if dish_name_p.strip() and st.button("➕ Thêm món này vào danh sách chọn", key="btn_add_pdf", type="primary"):
                valid_rows = edited_pdf.dropna(subset=["Tên Nguyên Liệu", "Định Lượng M10"]).copy()
                if valid_rows.empty:
                    st.warning("Chưa có dòng nguyên liệu hợp lệ nào để thêm (cần ít nhất Tên Nguyên Liệu và Định Lượng M10).")
                else:
                    valid_rows["Menu"] = "Món tự thêm"
                    valid_rows["Tên Món"] = f"{dish_name_p.strip()} [tự thêm]"
                    for col in ["Mã FAST", "Quy Cách", "ĐVT"]:
                        if col not in valid_rows.columns:
                            valid_rows[col] = ""
                    st.session_state.extra_dishes_df = pd.concat(
                        [st.session_state.extra_dishes_df, valid_rows[CAC_COT_MON_TU_THEM]], ignore_index=True
                    )
                    save_mon_tu_them(st.session_state.extra_dishes_df)
                    st.session_state.pdf_manual_df = pd.DataFrame(columns=["Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"])
                    st.session_state.pdf_manual_df_version = st.session_state.get("pdf_manual_df_version", 0) + 1
                    st.success(f"Đã lưu '{dish_name_p.strip()}' — sang trang chọn tiệc để dùng, kể cả lần sau mở lại app.")
                    st.rerun()

with tab_manual:
    with st.container(border=True):
        section_header(
            "✍️", "Nhập tay thủ công",
            "Dùng khi món mới chỉ có trên ảnh chụp, viết tay, hoặc bạn nhớ công thức trong đầu — không cần file nào cả.",
        )
        dish_name_m = st.text_input("Tên món:", key="dishname_manual")

        if "manual_df" not in st.session_state:
            st.session_state.manual_df = pd.DataFrame(columns=["Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"])
        if "manual_df_version" not in st.session_state:
            st.session_state.manual_df_version = 0

        st.write("Nhập danh sách nguyên liệu (bấm dấu + ở cuối bảng để thêm dòng, hoặc dán nhanh ở mục bên dưới):")
        edited_manual = st.data_editor(
            st.session_state.manual_df,
            num_rows="dynamic",
            use_container_width=True,
            key=f"editor_manual_{st.session_state.manual_df_version}",
        )

        df_ghep_moi = giao_dien_dan_va_ghep("manual", edited_manual)
        if df_ghep_moi is not None:
            st.session_state.manual_df = df_ghep_moi
            st.session_state.manual_df_version += 1
            st.rerun()

        if dish_name_m.strip() and st.button("➕ Thêm món này vào danh sách chọn", key="btn_add_manual", type="primary"):
            valid_rows = edited_manual.dropna(subset=["Tên Nguyên Liệu", "Định Lượng M10"]).copy()
            if valid_rows.empty:
                st.warning("Chưa có dòng nguyên liệu hợp lệ nào để thêm (cần ít nhất Tên Nguyên Liệu và Định Lượng M10).")
            else:
                valid_rows["Menu"] = "Món tự thêm"
                valid_rows["Tên Món"] = f"{dish_name_m.strip()} [tự thêm]"
                for col in ["Mã FAST", "Quy Cách", "ĐVT"]:
                    if col not in valid_rows.columns:
                        valid_rows[col] = ""
                st.session_state.extra_dishes_df = pd.concat(
                    [st.session_state.extra_dishes_df, valid_rows[CAC_COT_MON_TU_THEM]], ignore_index=True
                )
                save_mon_tu_them(st.session_state.extra_dishes_df)
                # Dọn bảng nhập tay để sẵn sàng cho món tiếp theo
                st.session_state.manual_df = pd.DataFrame(columns=["Mã FAST", "Tên Nguyên Liệu", "Quy Cách", "ĐVT", "Định Lượng M10"])
                st.session_state.manual_df_version += 1
                st.success(f"Đã lưu '{dish_name_m.strip()}' — sang trang chọn tiệc để dùng, kể cả lần sau mở lại app.")
                st.rerun()

st.write("")
with st.container(border=True):
    section_header("📌", "Món tự thêm đã lưu")
    if not st.session_state.extra_dishes_df.empty:
        st.caption(f"Danh sách món đang lưu trong file '{MON_TU_THEM_FILE}':")
        for mon in st.session_state.extra_dishes_df["Tên Món"].unique():
            c1, c2 = st.columns([9, 1])
            so_nvl = int((st.session_state.extra_dishes_df["Tên Món"] == mon).sum())
            with c1:
                st.write(f"- {mon} ({so_nvl} NVL)")
            with c2:
                if st.button("🗑️", key=f"xoa_mon_tu_them_{mon}", use_container_width=True):
                    st.session_state.extra_dishes_df = st.session_state.extra_dishes_df[
                        st.session_state.extra_dishes_df["Tên Món"] != mon
                    ].reset_index(drop=True)
                    save_mon_tu_them(st.session_state.extra_dishes_df)
                    st.rerun()
        if st.button("🗑️ Xoá hết món tự thêm"):
            st.session_state.extra_dishes_df = pd.DataFrame(columns=CAC_COT_MON_TU_THEM)
            save_mon_tu_them(st.session_state.extra_dishes_df)
            st.rerun()
    else:
        st.caption("Chưa có món tự thêm nào được lưu.")
