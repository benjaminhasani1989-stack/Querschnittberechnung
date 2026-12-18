import unittest
from unittest.mock import patch
from app import app
from pruefung import report


class ReportTests(unittest.TestCase):
    def test_reference(self):
        result = report()
        self.assertEqual(result['passed'], 100)
        self.assertGreater(result['negative'], 0)

    def test_detects_change(self):
        with patch("app.evaluate", return_value={"i_b": -100}):
            self.assertEqual(report()['passed'], 0)

    def test_access(self):
        c = app.test_client()
        self.assertNotEqual(c.get('/pruefung').status_code, 200)
        with c.session_transaction() as s:
            s['logged_in'] = True
        self.assertEqual(c.get('/pruefung').status_code, 200)
