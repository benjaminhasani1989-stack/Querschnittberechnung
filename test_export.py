import unittest
from io import BytesIO

from openpyxl import load_workbook
from app import app


class ExportTests(unittest.TestCase):
    def test_columns(self):
        client = app.test_client()
        with client.session_transaction() as session:
            session["logged_in"] = True
        for name in ("Kabel 1", "=2+3"):
            response = client.post("/", data=dict(action="add", kabel_bez=name,
                                   leitertemp="3", du_max="0,1", du_unit="percent"))
            self.assertEqual(response.status_code, 200)
        result = client.get("/export/excel")
        self.assertEqual(result.status_code, 200)
        ws = load_workbook(BytesIO(result.data)).active
        self.assertEqual(ws.dimensions, "A1:AF5")
        self.assertEqual(ws["B4"].data_type, "s")
        self.assertEqual(ws["B5"].value, "Kabel 1")
        self.assertIn("70°C", ws["C4"].value)
        self.assertEqual(ws["F4"].value, 16)
        self.assertAlmostEqual(ws["Q4"].value, .001)
        self.assertAlmostEqual(ws["R4"].value, ws["S4"].value * ws["AC4"].value)
        self.assertIn("R2:T3", ws.merged_cells)
        self.assertIn("I2:J3", ws.merged_cells)
        self.assertEqual(ws["AF2"].value, "PRÜFANMERKUNG")
