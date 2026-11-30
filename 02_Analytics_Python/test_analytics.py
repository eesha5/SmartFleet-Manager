"""
test_analytics.py  -  the two hand-over checks from the checklist, end to end through process_fleet():
  1. negative / zero distance does not crash (no division by zero)
  2. an overdue service date is classified Overdue / Critical
plus the --input / --output command line form.   run:  python test_analytics.py
(The full 22-scenario suite is test_fleet_engine.py.)
"""
import json
import subprocess
import sys
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from process_fleet_data import process_fleet   # noqa: E402

TODAY = date(2026, 10, 11)


def make_input(path, rows):
    cols = ["Vehicle_ID", "Vehicle_Type", "Customer_Name", "Customer_Email", "Distance_KM", "Consumption_Units",
            "Operating_Expense", "Last_Service_Date", "Next_Service_Date"]
    pd.DataFrame(rows, columns=cols).to_excel(path, sheet_name="FleetData", index=False)


def row(vid, vtype, dist, units, cost, days):
    return [vid, vtype, "Test Co", "a@b.com", dist, units, cost, TODAY - timedelta(days=100), TODAY + timedelta(days=days)]


class Analytics(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.inp, self.out = self.tmp / "in.xlsx", self.tmp / "out.xlsx"

    def test_negative_and_zero_distance_no_crash(self):
        """Distance -50 and 0 | no exception, cost/km and efficiency left blank, rows still reported"""
        make_input(self.inp, [row("EV-001", "EV", -50, 10, 500, 100), row("PT-001", "Petrol", 0, 0, 900, 100),
                              row("EV-002", "EV", 1000, 200, 6000, 100)])
        summary = json.loads(process_fleet(str(self.inp), str(self.out), "2026-10-11"))
        self.assertEqual(summary["status"], "SUCCESS")
        df = pd.read_excel(self.out, sheet_name="Fleet_Overview").set_index("Vehicle_ID")
        self.assertEqual(len(df), 3)
        self.assertTrue(pd.isna(df.loc["EV-001", "Cost_Per_KM"]))
        self.assertTrue(pd.isna(df.loc["PT-001", "Cost_Per_KM"]))
        self.assertFalse(pd.isna(df.loc["EV-002", "Cost_Per_KM"]))

    def test_overdue_is_critical(self):
        """Next service 1 and 30 days ago | Overdue / Critical; future date is not"""
        make_input(self.inp, [row("EV-001", "EV", 1000, 200, 6000, -1), row("EV-002", "EV", 1000, 200, 6000, -30),
                              row("EV-003", "EV", 1000, 200, 6000, 200)])
        process_fleet(str(self.inp), str(self.out), "2026-10-11")
        df = pd.read_excel(self.out, sheet_name="Fleet_Overview").set_index("Vehicle_ID")
        for vid in ("EV-001", "EV-002"):
            self.assertEqual((df.loc[vid, "Service_Status"], df.loc[vid, "Maintenance_Priority"]), ("Overdue", "Critical"))
        self.assertEqual(df.loc["EV-003", "Service_Status"], "Operational")

    def test_cli_input_output_flags(self):
        """python process_fleet_data.py --input X --output Y | exit code 0, JSON status SUCCESS, output file created"""
        make_input(self.inp, [row("EV-001", "EV", 1000, 200, 6000, -1)])
        r = subprocess.run([sys.executable, str(HERE / "process_fleet_data.py"), "--input", str(self.inp), "--output",
                            str(self.out), "--date", "2026-10-11"], capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(json.loads(r.stdout.strip().splitlines()[-1])["status"], "SUCCESS")
        self.assertTrue(self.out.exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
