import pandas as pd
import streamlit as st

import auth
import doi_soat

st.set_page_config(page_title="Đối soát đơn huỷ", page_icon="📗", layout="wide")

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PREVIEW_ROWS = 200


def show_table(df):
    if len(df) > PREVIEW_ROWS:
        st.caption(f"Đang hiện {PREVIEW_ROWS} trong {len(df):,} dòng.")
    st.dataframe(df.head(PREVIEW_ROWS).map(lambda v: "" if v is None else str(v)),
                 width="stretch", hide_index=True)


def main():
    st.title("Đối soát đơn huỷ")
    st.caption("Tìm các đơn vifo có Provider Order Number trùng với Mã tờ khai trong file PVI và QTS, "
               "rồi lấy lý do huỷ của từng bên.")
    boxes = st.columns(3)
    uploads = {}
    for box, name in zip(boxes, ["vifo", "PVI", "QTS"]):
        with box:
            uploads[name] = st.file_uploader(f"File {name}", type=["xlsx", "xlsm", "xls"],
                                             accept_multiple_files=True, key=f"rec_{name}")
    use_note = st.checkbox("Lấy cột “GHI CHÚ” khi cột “Lý do hủy” trống", value=False)
    if any(f.name.upper().startswith("PVI") for f in uploads["QTS"]):
        st.warning("Ô QTS đang có file tên bắt đầu bằng “PVI”. Kiểm tra lại có tải nhầm ô không.")
    if not uploads["vifo"] or not (uploads["PVI"] or uploads["QTS"]):
        st.info("Tải lên file vifo và ít nhất một file PVI hoặc QTS.")
        return

    try:
        with st.spinner("Đang đối soát..."):
            result = doi_soat.reconcile(
                *([(f.name, f.getvalue()) for f in uploads[n]] for n in ("vifo", "PVI", "QTS")),
                use_note=use_note)
    except Exception as error:
        st.error(f"Không đối soát được: {error}")
        return

    st.subheader("Kết quả")
    figures = [("Đơn vifo", len(result.matched) + len(result.unmatched)),
               ("Trùng với PVI", result.hits["PVI"]), ("Trùng với QTS", result.hits["QTS"]),
               ("Không trùng", len(result.unmatched))]
    for box, (name, value) in zip(st.columns(4), figures):
        box.metric(name, f"{value:,}")
    for note in result.notes:
        st.warning(note)
    if result.no_reason:
        st.warning("Đơn trùng nhưng file nguồn không ghi lý do: " + ", ".join(result.no_reason))

    if result.matched:
        preview = pd.DataFrame(result.matched, columns=doi_soat.HEADERS, dtype=object)
        show_table(preview[["Mã tờ khai PVI", "Họ Và Tên Khách Hàng", "Giá", "Lí Do PVI", "Lí Do QTS"]])
        st.caption("Bảng trên chỉ hiện các cột chính, file Excel có đủ 12 cột.")
        filename = st.text_input("Tên file xuất ra", "ket-qua-doi-soat").strip() or "ket-qua-doi-soat"
        st.download_button("Tải file Excel", doi_soat.export(result.matched), f"{filename}.xlsx",
                           XLSX_MIME, type="primary")
    else:
        st.info("Không có đơn vifo nào trùng Mã tờ khai.")
    if result.unmatched:
        with st.expander(f"{len(result.unmatched)} đơn vifo không có trong file PVI và QTS"):
            show_table(pd.DataFrame(result.unmatched, columns=doi_soat.HEADERS[:10], dtype=object))


auth.require_login()
main()
