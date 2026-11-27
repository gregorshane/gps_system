import unittest
from datetime import date
from pathlib import Path
import tempfile
import os

from telematics_system.config.settings import (
    parse_filename_date_interval,
    resolve_weekly_masterfile,
    COMPANY_DIRECTORIES
)

class TestWeeklyMasterfileResolver(unittest.TestCase):
    def test_reg_01_explicit_end_month(self):
        # REG-01: 'MDL OS Report from November 25 - Dec 01, 2026.xlsx'
        fn = "MDL OS Report from November 25 - Dec 01, 2026.xlsx"
        interval = parse_filename_date_interval(fn)
        self.assertIsNotNone(interval)
        d_start, d_end = interval
        self.assertEqual(d_start, date(2026, 11, 25))
        self.assertEqual(d_end, date(2026, 12, 1))

        # Check target date Nov 26 falls inside interval
        target_date = date(2026, 11, 26)
        self.assertTrue(d_start <= target_date <= d_end)

    def test_reg_02_implicit_next_month_with_ai_suffix(self):
        # REG-02: 'BTCI OS Report from November 25-01, 2026-AI.xlsx'
        fn = "BTCI OS Report from November 25-01, 2026-AI.xlsx"
        interval = parse_filename_date_interval(fn)
        self.assertIsNotNone(interval)
        d_start, d_end = interval
        self.assertEqual(d_start, date(2026, 11, 25))
        self.assertEqual(d_end, date(2026, 12, 1))

        # Check target date Nov 26 falls inside interval
        target_date = date(2026, 11, 26)
        self.assertTrue(d_start <= target_date <= d_end)

    def test_reg_03_out_of_range_target_date(self):
        # REG-03: Run Dec 02 after Nov 25 - Dec 01 cycle ends
        fn = "MDL OS Report from November 25 - Dec 01, 2026.xlsx"
        d_start, d_end = parse_filename_date_interval(fn)
        target_date = date(2026, 12, 2)
        self.assertFalse(d_start <= target_date <= d_end)

    def test_reg_04_universal_formats_all_fleets(self):
        # Same-month
        fn1 = "FS OS Report from November 02-08, 2026-AI.xlsx"
        self.assertEqual(parse_filename_date_interval(fn1), (date(2026, 11, 2), date(2026, 11, 8)))

        fn2 = "FNLT OS Report from November 09-15, 2026.xlsx"
        self.assertEqual(parse_filename_date_interval(fn2), (date(2026, 11, 9), date(2026, 11, 15)))

        fn3 = "SQBLI & LCTI OS_Nov 16-22, 2026.xlsx"
        self.assertEqual(parse_filename_date_interval(fn3), (date(2026, 11, 16), date(2026, 11, 22)))

        # Explicit full month names with variable whitespace
        fn4 = "MDL OS Report from November 25 - December 01, 2026.xlsx"
        self.assertEqual(parse_filename_date_interval(fn4), (date(2026, 11, 25), date(2026, 12, 1)))

    def test_live_mdl_directory_resolution(self):
        # In live MDL directory, running Nov 26 should resolve to 'November 25 - Dec 01'
        p = resolve_weekly_masterfile("MDL", date(2026, 11, 26))
        self.assertIn("November 25 - Dec 01, 2026", p.name)

if __name__ == "__main__":
    unittest.main()
