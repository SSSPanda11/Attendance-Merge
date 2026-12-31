import datetime as dt
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd

from checkin_consolidate import load_user_changed_counts, main


class LoadUserChangedCountsTests(unittest.TestCase):
    @staticmethod
    def write_snapshot(folder, name, date_columns, count):
        report = pd.DataFrame(
            [["ME001", count] + ["User" for _ in date_columns]],
            columns=["ME\nCode", "Number Of Users  Changed"] + date_columns,
        )
        report.to_excel(folder / name, sheet_name="ME", index=False)

    def test_uses_latest_snapshot_not_after_attendance_date(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            folder = Path(temp_dir)
            snapshots = [
                ("snapshot_25.xlsx", ["2026 11 25"], 1),
                ("snapshot_26.xlsx", ["2026 11 25", "2026 11 26"], 2),
                ("snapshot_27.xlsx", ["2026 11 25", "2026 11 26", "2026 11 27"], 3),
            ]
            for name, date_columns, count in snapshots:
                self.write_snapshot(folder, name, date_columns, count)

            counts = load_user_changed_counts(
                folder,
                dt.date(2026, 11, 25),
                dt.date(2026, 11, 26),
            )

        self.assertEqual(counts, {"ME001": 2})

    def test_main_writes_matched_count_and_zero_for_missing_me(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            input_folder = root / "attendance"
            user_change_folder = root / "user-change"
            output_folder = root / "output"
            input_folder.mkdir()
            user_change_folder.mkdir()

            pd.DataFrame(
                [
                    ["ME001", "08:30 AM", "2026-11-26"],
                    ["ME999", "Absent (Not Checked In)", "2026-11-26"],
                ],
                columns=["ME Code", "Checkin Time", "To Date"],
            ).to_excel(input_folder / "attendance.xlsx", index=False)
            self.write_snapshot(
                user_change_folder,
                "snapshot_26.xlsx",
                ["2026 11 25", "2026 11 26"],
                2,
            )
            self.write_snapshot(
                user_change_folder,
                "snapshot_27.xlsx",
                ["2026 11 25", "2026 11 26", "2026 11 27"],
                3,
            )

            with patch(
                "sys.argv",
                [
                    "checkin_consolidate.py",
                    str(input_folder),
                    "--output",
                    str(output_folder),
                    "--user-change-folder",
                    str(user_change_folder),
                ],
            ):
                main()

            output_path = (
                output_folder
                / "ME_Checkin_Summary_MTD_2026-11-25_to_2026-12-24.xlsx"
            )
            result = pd.read_excel(output_path, sheet_name="Check-in Summary")
            counts = result.set_index("ME Code")["User Changed Count"]

        self.assertEqual(counts["ME001"], 2)
        self.assertEqual(counts["ME999"], 0)


if __name__ == "__main__":
    unittest.main()
