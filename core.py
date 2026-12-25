"""Đọc file Excel, giữ nguyên giá trị trong ô."""
import math
from dataclasses import dataclass
from io import BytesIO

import pandas as pd
from openpyxl import load_workbook


@dataclass
class Sheet:
    rows: list
    missing_formulas: int = 0  # ô công thức chưa có kết quả được lưu trong file


def _clean(value):
    """Đưa các kiểu "ô trống" về None, còn lại giữ nguyên."""
    if value is None or value is pd.NaT:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    if isinstance(value, str) and not value.strip():
        return None
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    return value


def load_sheets(name, data):
    """Trả về {tên sheet: Sheet}."""
    if name.lower().endswith(".xls"):
        frames = pd.read_excel(BytesIO(data), sheet_name=None, header=None,
                               dtype=object, engine="xlrd", keep_default_na=False)
        return {n: Sheet([[_clean(v) for v in r] for r in df.itertuples(index=False)])
                for n, df in frames.items()}

    values = load_workbook(BytesIO(data), data_only=True, read_only=True)
    formulas = load_workbook(BytesIO(data), read_only=True)
    result = {}
    for ws in values.worksheets:
        ws_formula = formulas[ws.title]
        # Một số phần mềm ghi sai vùng dữ liệu, bỏ qua để đọc đủ ô
        ws.reset_dimensions()
        ws_formula.reset_dimensions()
        sheet = Sheet([])
        for row, row_formula in zip(ws.iter_rows(), ws_formula.iter_rows()):
            sheet.rows.append([_clean(c.value) for c in row])
            sheet.missing_formulas += sum(
                1 for c, f in zip(row, row_formula)
                if c.value is None and f.value is not None and f.data_type == "f"
            )
        result[ws.title] = sheet
    values.close()
    formulas.close()
    return result
