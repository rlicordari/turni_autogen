import unittest
from datetime import datetime, timezone

import entry_window as ew

R = ew.LOCAL_TZ


class EntryWindowTests(unittest.TestCase):
    def test_next_month_closes_on_the_21st_at_midnight_italian_time(self):
        self.assertTrue(ew.month_is_open(2026, 12, datetime(2026, 11, 20, 23, 59, tzinfo=R), 21))
        self.assertFalse(ew.month_is_open(2026, 12, datetime(2026, 11, 21, 0, 0, tzinfo=R), 21))
        # Server in UTC: 20/11 23:30 UTC = 21/11 00:30 a Roma → già chiuso
        self.assertFalse(ew.month_is_open(2026, 12, datetime(2026, 11, 20, 23, 30, tzinfo=timezone.utc), 21))

    def test_later_months_stay_open_and_january_uses_december(self):
        now = datetime(2026, 11, 25, 10, 0, tzinfo=R)
        self.assertTrue(ew.month_is_open(2027, 1, now, 21))
        self.assertFalse(ew.month_is_open(2026, 11, now, 21))   # mese in corso
        self.assertEqual(ew.month_deadline(2027, 1, 21), datetime(2026, 12, 21, tzinfo=R))

    def test_disabled_and_out_of_range_days(self):
        now = datetime(2026, 11, 25, tzinfo=R)
        self.assertTrue(ew.month_is_open(2026, 12, now, 0))
        self.assertIsNone(ew.month_deadline(2026, 12, 0))
        self.assertEqual(ew.normalize_close_day(31), 31)
        self.assertEqual(ew.normalize_close_day(40), 31)
        self.assertEqual(ew.normalize_close_day("x"), ew.DEFAULT_CLOSE_DAY)

    def test_first_open_month_skips_the_closed_one(self):
        self.assertEqual(ew.first_open_month(datetime(2026, 11, 10, tzinfo=R), 21), (2026, 12))
        self.assertEqual(ew.first_open_month(datetime(2026, 11, 21, 8, tzinfo=R), 21), (2027, 1))
        self.assertEqual(ew.first_open_month(datetime(2026, 12, 22, tzinfo=R), 21), (2027, 2))

    def test_day_31_is_the_last_day_in_shorter_months(self):
        self.assertEqual(ew.month_deadline(2027, 1, 31), datetime(2026, 12, 31, tzinfo=R))
        self.assertEqual(ew.month_deadline(2027, 3, 31), datetime(2027, 2, 28, tzinfo=R))
        self.assertEqual(ew.month_deadline(2028, 3, 30), datetime(2028, 2, 29, tzinfo=R))

    def test_manual_reopening_beats_the_closing_day_until_next_months_one(self):
        now = datetime(2026, 12, 30, 10, tzinfo=R)
        self.assertFalse(ew.month_is_open(2027, 1, now, 21))

        until = ew.manual_open_until(now, 21)

        self.assertEqual(until, datetime(2027, 1, 21, tzinfo=R))
        self.assertTrue(ew.month_is_open(2027, 1, now, 21, until))
        self.assertTrue(ew.month_is_open(2026, 12, now, 21, until))     # anche il mese in corso
        self.assertEqual(ew.first_open_month(now, 21, until), (2027, 1))
        # Poi torna da sola la regola automatica; marzo non è mai stato toccato.
        self.assertFalse(ew.month_is_open(2027, 1, datetime(2027, 1, 21, tzinfo=R), 21, until))
        self.assertFalse(ew.month_is_open(2027, 2, datetime(2027, 1, 21, tzinfo=R), 21, until))
        self.assertEqual(ew.month_deadline(2027, 3, 21, until), datetime(2027, 2, 21, tzinfo=R))

    def test_opening_by_hand_before_the_closing_day_skips_that_closing(self):
        until = ew.manual_open_until(datetime(2026, 12, 20, 23, tzinfo=R), 21)
        self.assertTrue(ew.month_is_open(2027, 1, datetime(2026, 12, 21, 9, tzinfo=R), 21, until))

    def test_saving_other_settings_does_not_extend_the_reopening(self):
        until = datetime(2027, 1, 21, tzinfo=R)
        later = datetime(2027, 1, 5, tzinfo=R)
        self.assertEqual(ew.manual_open_until(later, 21, until), until)
        self.assertEqual(ew.manual_open_until(later, 25, until), datetime(2027, 1, 25, tzinfo=R))
        self.assertIsNone(ew.manual_open_until(later, 0, until))        # nessuna chiusura da scavalcare

    def test_stored_reopening_is_read_back(self):
        until = datetime(2027, 1, 21, tzinfo=R)
        self.assertEqual(ew.parse_open_until(until.isoformat()), until)
        self.assertEqual(ew.parse_open_until(until), until)             # YAML può già dare una data
        for bad in (None, "", "boh", 3):
            self.assertIsNone(ew.parse_open_until(bad))


if __name__ == "__main__":
    unittest.main()
