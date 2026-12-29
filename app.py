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


MODES = {"vifo + PVI + QTS": ["PVI", "QTS"], "vifo + PVI 1 + PVI 2": ["PVI 1", "PVI 2"]}


def main():
    st.title("Đối soát đơn huỷ")
    mode = st.radio("Chọn bộ file", list(MODES), horizontal=True)
    sources = MODES[mode]
    st.caption("Tìm các đơn vifo có Provider Order Number trùng với cột “Mã tờ khai” hoặc “Mã tờ khai PVI”, "
               "rồi lấy lý do ở cột “Lý do hủy” hoặc “Yêu cầu xử lí”.")
    uploads = {}
    for box, name in zip(st.columns(3), ["vifo", *sources]):
        with box:
            uploads[name] = st.file_uploader(f"File {name}", type=["xlsx", "xlsm", "xls"],
                                             accept_multiple_files=True, key=f"rec_{mode}_{name}")
    use_note = "QTS" in sources and st.checkbox("Lấy cột “GHI CHÚ” khi cột “Lý do hủy” trống", value=False)
    if any(f.name.upper().startswith("PVI") for f in uploads.get("QTS", [])):
        st.warning("Ô QTS đang có file tên bắt đầu bằng “PVI”. Kiểm tra lại có tải nhầm ô không.")
    if not uploads["vifo"] or not any(uploads[n] for n in sources):
        st.info(f"Tải lên file vifo và ít nhất một file {sources[0]} hoặc {sources[1]}.")
        return

    try:
        with st.spinner("Đang đối soát..."):
            files = {n: [(f.name, f.getvalue()) for f in group] for n, group in uploads.items()}
            result = doi_soat.reconcile(files.pop("vifo"), files, use_note=use_note)
    except Exception as error:
        st.error(f"Không đối soát được: {error}")
        return

    st.subheader("Kết quả")
    figures = [("Đơn vifo", len(result.matched) + len(result.unmatched)),
               *((f"Trùng với {n}", result.hits[n]) for n in sources),
               ("Không trùng", len(result.unmatched))]
    for box, (name, value) in zip(st.columns(4), figures):
        box.metric(name, f"{value:,}")
    for note in result.notes:
        st.warning(note)
    if result.no_reason:
        st.warning("Đơn trùng nhưng file nguồn không ghi lý do: " + ", ".join(result.no_reason))

    if result.matched:
        preview = pd.DataFrame(result.matched, columns=doi_soat.HEADERS, dtype=object)
        show_table(preview[["Mã tờ khai PVI", "Họ Và Tên Khách Hàng", "Giá", "Lý do huỷ"]])
        st.caption("Bảng trên chỉ hiện các cột chính, file Excel có đủ 11 cột.")
        filename = st.text_input("Tên file xuất ra", "ket-qua-doi-soat").strip() or "ket-qua-doi-soat"
        st.download_button("Tải file Excel", doi_soat.export(result.matched), f"{filename}.xlsx",
                           XLSX_MIME, type="primary")
    else:
        st.info("Không có đơn vifo nào trùng Mã tờ khai.")
    if result.unmatched:
        with st.expander(f"{len(result.unmatched)} đơn vifo không có trong file {sources[0]} và {sources[1]}"):
            show_table(pd.DataFrame(result.unmatched, columns=doi_soat.HEADERS[:10], dtype=object))


auth.require_login()
main()
