import csv
import tempfile
import unittest
from pathlib import Path

from web_app.parse_tacografo import parse_csv_shifts


class SplitLongRestsTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.csv_path = Path(self.temp_dir.name) / "overnight.csv"
        rows = [
            ["", "", "", "", ""],
            ["2026-11-28 15:00:58", ":", "Card In (7269NKR, 86876km)", "", ""],
            ["2026-11-28 15:00:58", ":", "#SYS#COUNTRY_Spain|, Madrid", "", ""],
            ["2026-11-29 02:20:00", "#", "CONDUCCIÓN", "", "00:17"],
            ["2026-11-29 02:37:37", ":", "#SYS#COUNTRY_Spain|, Murcia (87340km)", "", ""],
            ["2026-11-29 02:37:00", "#", "PAUSA/DESCANSO", ">>", "09:02"],
            ["2026-11-29 11:39:44", ":", "#SYS#COUNTRY_Spain|, Murcia (87340km)", "", ""],
            ["2026-11-29 11:39:00", "#", "TRABAJO", "", "00:03"],
            ["2026-11-29 18:25:22", ":", "Card Out (7269NKR, 87782km)", "", ""],
            ["2026-11-29 18:25:22", ":", "#SYS#COUNTRY_Spain|, Madrid", "", ""],
        ]
        with self.csv_path.open("w", newline="", encoding="utf-8") as csv_file:
            csv.writer(csv_file, delimiter=";").writerows(rows)

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_splits_turn_when_long_rest_ends(self):
        shifts = parse_csv_shifts(
            str(self.csv_path),
            encoding="utf-8",
            split_long_rests=True,
        )

        self.assertEqual(len(shifts), 2)
        first, second = shifts
        self.assertEqual(first["start_dt"].isoformat(sep=" "), "2026-11-28 15:00:58")
        self.assertEqual(first["end_dt"].isoformat(sep=" "), "2026-11-29 02:37:37")
        self.assertEqual(first["destination"], "Murcia")
        self.assertEqual(first["drive_duration"].total_seconds(), 17 * 60)
        self.assertEqual(second["start_dt"].isoformat(sep=" "), "2026-11-29 11:39:00")
        self.assertEqual(second["end_dt"].isoformat(sep=" "), "2026-11-29 18:25:22")
        self.assertEqual(second["origin"], "Murcia")
        self.assertEqual(second["destination"], "Madrid")
        self.assertEqual(second["km_start"], 87340)
        self.assertEqual(second["work_duration"].total_seconds(), 3 * 60)

    def test_legacy_parser_keeps_existing_unsplit_behavior(self):
        shifts = parse_csv_shifts(str(self.csv_path), encoding="utf-8")

        self.assertEqual(len(shifts), 1)
        self.assertEqual(shifts[0]["start_dt"].date().isoformat(), "2026-11-28")
        self.assertEqual(shifts[0]["end_dt"].date().isoformat(), "2026-11-29")


if __name__ == "__main__":
    unittest.main()
