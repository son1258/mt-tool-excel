"""Chạy: .venv/bin/python -m unittest"""
import threading
import unittest
from datetime import datetime
from io import BytesIO
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from streamlit.testing.v1 import AppTest

import auth
import core
import doi_soat

RAW = "  Lý  do GỐC -> <18T\nDÒNG 2 "  # khoảng trắng, xuống dòng phải được giữ nguyên


def xlsx(rows):
    wb = Workbook()
    for row in rows:
        wb.active.append(row)
    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def order(i, name="Khách"):
    return [datetime(2026, 12, 25, 9), f"ORD{i}", i, "Cancelled", name, "UPay", 100, "BHYT",
            datetime(2026, 12, 25, 15), "DT"]


REC = {
    "rec_vifo": xlsx([doi_soat.VIFO_COLUMNS, order(1, " lê THỊ a "), order(2), order(3), order(4), order(2)]),
    "rec_PVI": xlsx([[], ["DANH SÁCH"], ["Mã tờ khai", "Lý do hủy"], [1, RAW], ["3", "lý do D"]]),
    "rec_QTS": xlsx([["GHI CHÚ", "Mã tờ khai", "Ghi chú", "Lý do huỷ"],
                     ["lý do B", 1, "khác", ""], ["bỏ", 2, "", "lý do C"], ["", 2, "", "lý do E"]]),
    # PVI 1 có danh sách mã lặp lại không kèm lý do ở cuối, như file thật
    "rec_PVI 1": xlsx([["Mã tờ khai PVI", "Yêu cầu xử lí"], [1, RAW], [None, None], [1, None]]),
    "rec_PVI 2": xlsx([["Mã tờ khai", None, "Lý do hủy"], [3, "ORD3", "lý do D"], [3, None, None]]),
}


def run_it(**kw):
    vifo, pvi, qts = ([(k + ".xlsx", REC[k])] for k in ("rec_vifo", "rec_PVI", "rec_QTS"))
    return doi_soat.reconcile(vifo, {"PVI": pvi, "QTS": qts}, **kw)


class ReconcileTest(unittest.TestCase):
    def test_values_are_copied_verbatim(self):
        result = run_it()
        self.assertEqual([r[:10] for r in result.matched], [order(1, " lê THỊ a "), order(2), order(3)])
        self.assertEqual([r[10:] for r in result.matched],
                         [[RAW], ["lý do C; lý do E"], ["lý do D"]])
        self.assertEqual([r[2] for r in result.unmatched], [4])
        self.assertEqual(result.no_reason, [])
        self.assertEqual(len(result.notes), 2)  # dòng vifo lặp, mã có nhiều lý do
        ws = load_workbook(BytesIO(doi_soat.export(result.matched))).active
        self.assertEqual([[c.value for c in row] for row in ws["A3:K5"]], result.matched)

    def test_layout(self):
        rows = run_it().matched
        rows[2][10] = "=x"
        ws = load_workbook(BytesIO(doi_soat.export(rows))).active
        self.assertEqual([c.value for c in ws[2]], doi_soat.HEADERS)
        self.assertEqual(ws.title, "hủy đơn 25.12.2026")
        self.assertEqual((ws["F6"].value, ws["F6"].font.b, ws["F4"].value, ws["F4"].font.b),
                         ("TỔNG ", True, "UPay", False))
        # Nền trắng, chữ và viền giống nhau từ trên xuống dưới
        self.assertEqual({c.fill.fill_type for row in ws["A1:K6"] for c in row}, {None})
        self.assertEqual({(c.font.name, c.font.color.theme, c.border.top.style, c.border.left.style)
                          for row in ws["A2:K6"] for c in row}, {("Aptos Narrow", 1, "thin", "thin")})
        self.assertEqual(len(ws.conditional_formatting), 0)
        self.assertIsNone(ws.tables["Table1"].tableStyleInfo)
        self.assertEqual(ws.tables["Table1"].ref, "A2:K5")
        self.assertEqual([c.name for c in ws.tables["Table1"].tableColumns], doi_soat.HEADERS)
        self.assertEqual(ws["G6"].value, "=SUM(G3:G5)")
        self.assertEqual(ws["K5"].data_type, "s")

    def test_note_column_only_when_asked(self):
        self.assertEqual(run_it(use_note=True).matched[0][10], RAW + "; lý do B")

    def test_reason_missing_or_same_in_both(self):
        both = [("a.xlsx", xlsx([["Mã tờ khai", "Lý do hủy"], [1, "trùng"], [2, None]]))]
        result = doi_soat.reconcile([("v.xlsx", REC["rec_vifo"])], {"PVI": both, "QTS": both})
        self.assertEqual([r[10] for r in result.matched], ["trùng", None])
        self.assertEqual(result.no_reason, ["2"])

    def test_wrong_file(self):
        with self.assertRaisesRegex(ValueError, "Provider Order Number"):
            doi_soat.reconcile([("x.xlsx", REC["rec_PVI"])], {})

    def test_uncached_formula_is_reported(self):
        self.assertEqual(core.load_sheets("a.xlsx", xlsx([["A"], ["=1+1"]]))["Sheet"].missing_formulas, 1)

    def test_app(self):
        def uploader(label, key=None, **_):
            return [SimpleNamespace(name=key + ".xlsx", getvalue=lambda: REC["rec_" + key.split("_")[-1]])]
        with patch("streamlit.file_uploader", uploader), patch.dict("os.environ", APP_LOCAL="1"):
            app = AppTest.from_file("app.py", default_timeout=30).run()
            self.assertFalse(app.exception)
            self.assertEqual([m.value for m in app.metric], ["4", "2", "2", "1"])
            self.assertEqual(list(app.dataframe[0].value["Lý do huỷ"]), [RAW, "lý do C; lý do E", "lý do D"])
            app.radio[0].set_value("vifo + PVI 1 + PVI 2").run()
        self.assertFalse(app.exception)
        self.assertEqual([m.value for m in app.metric], ["4", "1", "1", "2"])
        self.assertEqual(list(app.dataframe[0].value["Lý do huỷ"]), [RAW, "lý do D"])
        self.assertFalse(app.warning[1:])  # chỉ có cảnh báo dòng vifo lặp


class LoginTest(unittest.TestCase):
    PASSWORD = "mat-khau-dai-de-test"

    def app(self, password=None):
        env = patch.dict("os.environ", APP_LOCAL="")
        env.start()
        self.addCleanup(env.stop)
        app = AppTest.from_file("app.py", default_timeout=30)
        if password is not None:
            app.secrets["APP_PASSWORD"] = password
        return app.run()

    def assertClosed(self, app):
        self.assertFalse(app.exception)
        self.assertFalse(app.title)
        self.assertFalse(app.session_state["logged_in"] if "logged_in" in app.session_state else False)

    def test_closed_without_or_with_short_password(self):
        for password in (None, "", "ngan"):
            app = self.app(password)
            self.assertClosed(app)
            self.assertFalse(app.text_input)

    def test_login(self):
        app = self.app(self.PASSWORD)
        self.assertClosed(app)
        app.text_input[0].set_value("sai")
        app.button[0].click().run()
        self.assertClosed(app)
        app.text_input[0].set_value(self.PASSWORD)
        app.button[0].click().run()
        self.assertEqual(app.title[0].value, "Đối soát đơn huỷ")

    def test_lockout(self):
        state = {"lock": threading.Lock(), "failures": 0, "until": 0.0}
        for _ in range(auth.MAX_FAILURES):
            self.assertEqual(auth.check("sai", "đúng", state, 100), "wrong")
        self.assertEqual(auth.check("đúng", "đúng", state, 101), "locked")
        self.assertEqual(auth.check("đúng", "đúng", state, 100 + auth.LOCK_SECONDS), "ok")


if __name__ == "__main__":
    unittest.main()
