import unittest
from datetime import datetime, time

from web_app.fill_excel_core import _should_assign_breakfast


class BreakfastEligibilityTests(unittest.TestCase):
    def test_start_before_0730_gets_breakfast_at_home(self):
        self.assertTrue(
            _should_assign_breakfast(
                datetime(2026, 11, 8, 7, 25),
                "Pinto",
                True,
                time(7, 30),
                True,
            )
        )

    def test_first_shift_outside_pinto_gets_breakfast_after_cutoff(self):
        self.assertTrue(
            _should_assign_breakfast(
                datetime(2026, 11, 22, 7, 36),
                "Andalucía (AN)",
                True,
                time(7, 30),
                True,
            )
        )

    def test_later_shift_outside_pinto_does_not_get_breakfast_by_location(self):
        self.assertFalse(
            _should_assign_breakfast(
                datetime(2026, 11, 22, 12, 0),
                "Andalucía (AN)",
                False,
                time(7, 30),
                True,
            )
        )

    def test_legacy_cutoff_remains_before_0700(self):
        self.assertFalse(
            _should_assign_breakfast(
                datetime(2026, 11, 8, 7, 25),
                "Pinto",
                True,
                time(7, 0),
                False,
            )
        )


if __name__ == "__main__":
    unittest.main()
