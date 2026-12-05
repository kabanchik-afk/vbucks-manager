import unittest
from datetime import datetime, timedelta

from vbucks_manager import extract_fortnite_nickname, format_countdown


class HelperTests(unittest.TestCase):
    def test_extract_nickname_from_structured_fields(self):
        deal = {"obtaining_fields": [{"label": "Epic Games nickname", "value": "ExamplePlayer"}]}
        self.assertEqual(extract_fortnite_nickname(deal), "ExamplePlayer")

    def test_missing_structured_nickname_is_empty(self):
        deal = {"chat": "Player nickname: DoNotReadFromChat", "obtaining_fields": []}
        self.assertEqual(extract_fortnite_nickname(deal), "")

    def test_sent_order_has_no_countdown(self):
        self.assertEqual(format_countdown(datetime(2026, 1, 1), "Отправлено"), "—")

    def test_future_countdown(self):
        now = datetime(2026, 1, 1, 12, 0)
        self.assertEqual(format_countdown(now + timedelta(hours=2, minutes=5), "Ожидает", now), "2 ч 05 мин")


if __name__ == "__main__":
    unittest.main()
