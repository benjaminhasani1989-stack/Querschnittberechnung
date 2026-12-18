import unittest

from app import app, parse_input


class InputTests(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()
        with self.client.session_transaction() as session:
            session["logged_in"] = True

    def test_percent(self):
        for raw in ("0,1", "0.1%", "0,1 %"):
            data = {"du_max": raw, "du_unit": "percent"}
            self.assertAlmostEqual(parse_input(data).du_max, 0.001)
            for url in ("/api/berechnung", "/api/vorschlag"):
                self.assertEqual(self.client.post(url, json=data).status_code, 200)

    def test_legacy_api(self):
        for raw in (0.03, "3", "3 %"):
            self.assertAlmostEqual(parse_input({"du_max": raw}).du_max, 0.03)

    def test_invalid_inputs(self):
        for key, raw in (("n_par", "1,5"), ("u_n", ""), ("length", "-1"),
                         ("eta", "nan"), ("i_n", "inf"), ("cos_phi", 2),
                         ("haeufung_anzahl", 21), ("s_index", 999)):
            for url in ("/api/berechnung", "/api/vorschlag"):
                with self.subTest(key=key, url=url):
                    self.assertEqual(self.client.post(url, json={key: raw}).status_code, 400)

    def test_form(self):
        self.assertIn('name="du_unit"', self.client.get("/").get_data(as_text=True))
        data = {"du_max": "0,1", "du_unit": "percent", "length": "42,5", "material": "2"}
        self.assertEqual(self.client.post("/", data=data).status_code, 200)
        response = self.client.post("/", data=dict(data, n_par="1,5"))
        self.assertEqual(response.status_code, 400)
        for value in ('value="42,5"', 'value="1,5"', 'value="0,1"', 'value="2" selected'):
            self.assertTrue(value in response.get_data(as_text=True), value)
