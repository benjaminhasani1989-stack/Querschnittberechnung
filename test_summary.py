import unittest
from app import app, alle_ok


class SummaryTests(unittest.TestCase):
    def test_summary(self):
        client = app.test_client()
        with client.session_transaction() as s:
            s["logged_in"] = True
        for length in (1, 30, 5000):
            data = client.post("/api/berechnung", json={"length": length}).get_json()
            checks = data["pruefungen"]
            self.assertEqual(len(checks), 4)
            self.assertEqual(all(checks.values()), alle_ok(data["ergebnis"]))
            if length == 5000:
                self.assertFalse(checks["Spannungsfall"])

    def test_missing(self):
        self.assertFalse(alle_ok({}))
