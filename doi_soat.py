"""Đối soát đơn huỷ: vifo ("Provider Order Number") với file PVI, QTS ("Mã tờ khai").

Nguyên tắc: chỉ tìm và chép đúng giá trị từ file gốc, không sửa nội dung. Việc chuẩn hoá
(text, code, label) chỉ dùng để so khớp mã và tên cột, không ghi vào file kết quả.

Dùng trong app hoặc chạy: .venv/bin/python doi_soat.py
Khi chạy bằng lệnh: đọc files/vifo-file và files/qts-and-pvi-file (file có tên bắt đầu
bằng "PVI" là của PVI, còn lại là QTS), ghi files/output-file/ket-qua-doi-soat.xlsx.
"""
import unicodedata
from copy import copy
from dataclasses import dataclass
from datetime import datetime
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

import core

FILES = Path(__file__).parent / "files"
OUTPUT = FILES / "output-file" / "ket-qua-doi-soat.xlsx"
TEMPLATE = Path(__file__).parent / "mau-doi-soat.xlsx"

# Dòng dữ liệu tô xen kẽ: xanh nhạt, trắng, xanh nhạt...
BAND_FILL = PatternFill("solid", fgColor="FFDDEBF7")

# (cột vifo, tiêu đề xuất ra); tiêu đề phải khớp với dòng 2 của khuôn
COLUMNS = [
    ("Order Date", "Ngày Biên Lai"),
    ("Distributor Order Number", "Mã đơn QTS/MDP"),
    ("Provider Order Number", "Mã tờ khai PVI"),
    ("Order Status", "Trạng Thái"),
    ("Customer Name", "Họ Và Tên Khách Hàng"),
    ("Payment method", "Phương thức thanh toán"),
    ("Order Price", "Giá"),
    ("Product name", "Sản Phẩm"),
    ("Last Status Date", "Ngày hủy tờ khai"),
    ("Mã điểm thu", "Mã điểm thu"),
    (None, "Lý do huỷ"),
]
HEADERS = [c[1] for c in COLUMNS]
# Tên cột có thể gặp trong file PVI/QTS, xếp theo thứ tự ưu tiên
ID_NAMES = ["Mã tờ khai PVI", "Mã tờ khai"]
REASON_NAMES = ["Lý do hủy", "Yêu cầu xử lí", "Yêu cầu xử lý"]
VIFO_COLUMNS = [c[0] for c in COLUMNS if c[0]]


@dataclass
class Result:
    matched: list     # các dòng xuất ra, đủ 11 cột
    unmatched: list   # đơn vifo không có trong PVI/QTS, 10 cột đầu
    hits: dict        # {tên nguồn: số đơn trùng}
    no_reason: list   # mã tờ khai trùng nhưng file nguồn không ghi lý do
    notes: list


def text(value):
    return unicodedata.normalize("NFC", str(value)).strip() if value is not None else ""


def code(value):
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return text(value)


def label(value):
    # "huỷ" và "hủy" là hai cách bỏ dấu của cùng một chữ
    return text(value).replace("uỷ", "ủy").casefold()


def find(header, names):
    """Vị trí các cột có tên trong names, theo thứ tự ưu tiên của names."""
    labels = [label(v) for v in header]
    return [i for name in names for i, v in enumerate(labels) if v == label(name)]


def tables(files, required, notes):
    """Các (tiêu đề, dòng dữ liệu) trong files [(tên, bytes)] có một trong các cột required."""
    wanted = " hoặc ".join(f"“{c}”" for c in required)
    for name, data in files:
        found = False
        for sheet_name, sheet in core.load_sheets(name, data).items():
            start = next((i for i, r in enumerate(sheet.rows) if find(r, required)), None)
            if start is None:
                if any(v is not None for r in sheet.rows for v in r):
                    notes.append(f"Bỏ qua sheet “{sheet_name}” của {name}: không có cột {wanted}.")
                continue
            found = True
            if sheet.missing_formulas:
                notes.append(f"{name}, sheet “{sheet_name}”: {sheet.missing_formulas} ô công thức có thể "
                             "chưa có kết quả nên đọc ra trống. Mở file bằng Excel, bấm Lưu rồi tải lại.")
            header = sheet.rows[start]
            yield name, header, [r + [None] * (len(header) - len(r)) for r in sheet.rows[start + 1:]]
        if not found:
            raise ValueError(f"File “{name}” không có cột {wanted}. Kiểm tra lại đã chọn đúng file chưa.")


def read_reasons(files, use_note, notes):
    """{mã tờ khai: [lý do nguyên văn]}"""
    result = {}
    for _, header, rows in tables(files, ID_NAMES, notes):
        id_col = find(header, ID_NAMES)[0]
        reason_cols = find(header, REASON_NAMES)
        if use_note:
            # Chỉ cột viết hoa "GHI CHÚ"; cột "Ghi chú" trong file là của biên lai
            reason_cols += [i for i, v in enumerate(header) if text(v) == "GHI CHÚ"]
        for row in rows:
            if not code(row[id_col]):
                continue
            reasons = result.setdefault(code(row[id_col]), [])
            reason = next((row[i] for i in reason_cols if text(row[i])), None)
            if reason is not None and reason not in reasons:
                reasons.append(reason)
    return result


def read_orders(files, notes):
    orders, repeated = [], 0
    for name, header, rows in tables(files, ["Provider Order Number"], notes):
        names = [label(v) for v in header]
        missing = [c for c in VIFO_COLUMNS if label(c) not in names]
        if missing:
            raise ValueError(f"File “{name}” thiếu cột: {', '.join(missing)}.")
        columns = [names.index(label(c)) for c in VIFO_COLUMNS]
        blank = 0
        for row in rows:
            order = [row[i] for i in columns]
            if not code(order[2]):
                blank += any(v is not None for v in order)
                continue
            if order in orders:
                repeated += 1
            else:
                orders.append(order)
        if blank:
            notes.append(f"{name}: bỏ qua {blank} dòng trống Provider Order Number.")
    if repeated:
        notes.append(f"File vifo có {repeated} dòng lặp lại y hệt, chỉ lấy một lần.")
    return orders


def combine(reasons):
    """Một lý do thì giữ nguyên giá trị; nhiều lý do khác nhau thì nối lại."""
    if len(reasons) > 1:
        return "; ".join(map(str, reasons))
    return reasons[0] if reasons else None


def reconcile(vifo, sources, use_note=False):
    """vifo: [(tên file, bytes)]; sources: {tên nguồn: [(tên file, bytes)]}."""
    notes = []
    orders = read_orders(vifo, notes)
    sources = {name: read_reasons(files, use_note, notes) for name, files in sources.items()}
    matched, unmatched, no_reason = [], [], []
    for order in orders:
        key = code(order[2])
        if not any(key in s for s in sources.values()):
            unmatched.append(order)
            continue
        # Cùng một lý do ở nhiều nguồn thì ghi một lần
        reasons = list(dict.fromkeys(r for s in sources.values() for r in s.get(key, [])))
        if len(reasons) > 1:
            notes.append(f"Mã tờ khai {key} có nhiều lý do khác nhau, đã ghi đủ, ngăn cách bằng dấu “;”.")
        if not reasons:
            no_reason.append(key)
        matched.append(order + [combine(reasons)])
    hits = {n: sum(code(o[2]) in s for o in orders) for n, s in sources.items()}
    return Result(matched, unmatched, hits, no_reason, notes)


def export(rows):
    """Bytes của file Excel, dựng từ khuôn rỗng để giữ đúng định dạng file mẫu.

    Khuôn: dòng 1 tiêu đề, dòng 2 tên cột, dòng 3 kiểu của dòng dữ liệu, dòng 4 kiểu dòng tổng.
    """
    wb = load_workbook(TEMPLATE)
    ws = wb.active
    dates = [row[8] for row in rows if isinstance(row[8], datetime)]
    if dates:
        ws.title = f"hủy đơn {max(dates):%d.%m.%Y}"
    row_styles = [copy(ws.cell(3, c)._style) for c in range(1, len(HEADERS) + 1)]
    total_styles = [copy(ws.cell(4, c)._style) for c in range(1, len(HEADERS) + 1)]
    total_label = ws.cell(4, 6).value
    ws.cell(4, 6).value = None

    for r, row in enumerate(rows, 3):
        for col, value in enumerate(row, 1):
            cell = ws.cell(r, col, value)
            cell._style = copy(row_styles[col - 1])
            if r % 2:
                cell.fill = BAND_FILL
            if isinstance(value, str):
                cell.data_type = "s"  # chữ, không phải công thức
    last = len(rows) + 3
    for col, style in enumerate(total_styles, 1):
        ws.cell(last, col)._style = copy(style)
    ws.cell(last, 6).value = total_label
    ws.cell(last, 7).value = f"=SUM(G3:G{last - 1})"
    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def main():
    def read(folder):
        return [(p.name, p.read_bytes()) for p in sorted((FILES / folder).glob("*.xlsx"))
                if not p.name.startswith((".", "~"))]

    sources = read("qts-and-pvi-file")
    pvi = [f for f in sources if f[0].upper().startswith("PVI")]
    result = reconcile(read("vifo-file"), {"PVI": pvi, "QTS": [f for f in sources if f not in pvi]})
    for note in result.notes:
        print("⚠️ ", note)
    print(f"Trùng: {len(result.matched)} đơn {result.hits}, không trùng: {len(result.unmatched)}")
    if not result.matched:
        raise SystemExit("Không có đơn nào trùng, không tạo file.")
    OUTPUT.write_bytes(export(result.matched))
    print("Đã ghi:", OUTPUT)


if __name__ == "__main__":
    main()
