"""
Tests for fleet_engine.py     run:  python test_fleet_engine.py     (or)   python -m unittest -v
Each test's docstring is "scenario | expected result" so it can be pasted into the report.
"""
import json
import os
import shutil
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent / "01_Data_Excel"))
import fleet_engine as fe          # noqa: E402
import generate_mock_data as gen   # noqa: E402

TODAY = date(2026, 10, 11)


def frame(rows):
    """small DataFrame in the engine's clean-data shape, for unit tests"""
    base = {"Vehicle_ID": "X-001", "Vehicle_Type": "EV", "Customer_Name": "Test Co", "Customer_Email": "a@b.com",
            "Distance_KM": 1000.0, "Consumption_Units": 200.0, "Operating_Expense": 6000.0,
            "Last_Service_Date": pd.Timestamp("2026-06-01"), "Next_Service_Date": pd.Timestamp("2026-12-01"), "Source_Row": 2}
    out = pd.DataFrame([{**base, **r} for r in rows])
    out["Source_Row"] = range(2, len(out) + 2)
    return out


class Env(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="engine_test_"))
        self.inp = self.tmp / "raw_fleet_data.xlsx"
        self.out = self.tmp / "fleet_processed_report.xlsx"
        df, notes = gen.build(TODAY, 11)
        gen.write_workbook(df, notes, self.inp)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def save(self, df, name="custom.xlsx", sheet="FleetData"):
        p = self.tmp / name
        with pd.ExcelWriter(p, engine="openpyxl") as xw:
            df.to_excel(xw, sheet_name=sheet, index=False)
        return p


class TestRules(unittest.TestCase):
    def test_01_service_windows(self):
        """Days_Until_Service boundaries | -1 Overdue/Critical, 0 and 7 Due This Week/High, 8 and 30 1 Month/Medium, 31 and 180 6 Month/Low, 181 Operational/Normal"""
        c = fe.classify_service
        self.assertEqual(c(-1), ("Overdue", "Critical"))
        self.assertEqual(c(-400), ("Overdue", "Critical"))
        self.assertEqual(c(0), ("Due This Week", "High"))
        self.assertEqual(c(7), ("Due This Week", "High"))
        self.assertEqual(c(8), ("1 Month Reminder", "Medium"))
        self.assertEqual(c(30), ("1 Month Reminder", "Medium"))
        self.assertEqual(c(31), ("6 Month Reminder", "Low"))
        self.assertEqual(c(180), ("6 Month Reminder", "Low"))
        self.assertEqual(c(181), ("Operational", "Normal"))
        self.assertEqual(c(None), ("Unknown", "Review"))

    def test_02_efficiency_units(self):
        """EV and fuel vehicles normalised correctly | EV 1000 km/200 kWh = 5 km/kWh and 20 kWh/100km; Petrol 1000 km/100 L = 10 km/L and 10 L/100km"""
        d = fe.compute_metrics(frame([{"Vehicle_Type": "EV", "Consumption_Units": 200},
                                      {"Vehicle_ID": "X-002", "Vehicle_Type": "Petrol", "Consumption_Units": 100}]))
        ev, ice = d.iloc[0], d.iloc[1]
        self.assertAlmostEqual(ev["Efficiency_Value"], 5.0)
        self.assertEqual(ev["Efficiency_Unit"], "km/kWh")
        self.assertAlmostEqual(ev["Consumption_Per_100km"], 20.0)
        self.assertTrue(np.isnan(ev["L_Per_100km"]))
        self.assertAlmostEqual(ice["Efficiency_Value"], 10.0)
        self.assertEqual(ice["Efficiency_Unit"], "km/L")
        self.assertAlmostEqual(ice["L_Per_100km"], 10.0)
        self.assertAlmostEqual(ev["Cost_Per_KM"], 6.0)

    def test_03_zero_division_guards(self):
        """Zero / missing distance or consumption | no exception, no inf; Cost_Per_KM and efficiency are blank (NaN)"""
        d = fe.compute_metrics(frame([{"Distance_KM": 0.0, "Consumption_Units": 0.0},
                                      {"Vehicle_ID": "X-002", "Consumption_Units": 0.0},
                                      {"Vehicle_ID": "X-003", "Distance_KM": np.nan},
                                      {"Vehicle_ID": "X-004", "Operating_Expense": np.nan}]))
        self.assertFalse(np.isinf(d.select_dtypes("number").to_numpy(dtype=float)).any())
        self.assertTrue(np.isnan(d.loc[0, "Cost_Per_KM"]) and np.isnan(d.loc[0, "Efficiency_Value"]))
        self.assertFalse(np.isnan(d.loc[1, "Cost_Per_KM"]))
        self.assertTrue(np.isnan(d.loc[1, "Efficiency_Value"]))
        self.assertTrue(np.isnan(d.loc[2, "Cost_Per_KM"]))
        self.assertTrue(np.isnan(d.loc[3, "Cost_Per_KM"]))

    def test_04_cost_anomaly_per_type(self):
        """Cost anomaly = Cost_Per_KM above mean + 2 x std of its own Vehicle_Type | the 3x-cost vehicle is flagged, normal ones are not, other types unaffected"""
        rows = [{"Vehicle_ID": "E-%02d" % i, "Operating_Expense": 5500 + 100 * i} for i in range(10)]
        rows.append({"Vehicle_ID": "E-99", "Operating_Expense": 18000})
        rows += [{"Vehicle_ID": "P-%02d" % i, "Vehicle_Type": "Petrol", "Consumption_Units": 100, "Operating_Expense": 18000 + 100 * i} for i in range(6)]
        d = fe.detect_anomalies(fe.apply_service_rules(fe.compute_metrics(frame(rows)), TODAY))
        flagged = set(d.loc[d["Cost_Anomaly"] == "Yes", "Vehicle_ID"])
        self.assertEqual(flagged, {"E-99"})
        self.assertTrue(d.loc[d["Vehicle_ID"] == "E-99", "Anomaly_Reason"].iloc[0].startswith("Cost/km"))

    def test_05_efficiency_thresholds(self):
        """Efficiency anomaly thresholds | EV 3.5 km/kWh OK, 3.49 flagged; fuel 7.0 km/L OK, 6.99 flagged (Petrol, Diesel and Hybrid)"""
        rows = [{"Vehicle_ID": "A", "Vehicle_Type": "EV", "Distance_KM": 3500, "Consumption_Units": 1000},
                {"Vehicle_ID": "B", "Vehicle_Type": "EV", "Distance_KM": 3490, "Consumption_Units": 1000},
                {"Vehicle_ID": "C", "Vehicle_Type": "Diesel", "Distance_KM": 700, "Consumption_Units": 100},
                {"Vehicle_ID": "D", "Vehicle_Type": "Diesel", "Distance_KM": 699, "Consumption_Units": 100},
                {"Vehicle_ID": "E", "Vehicle_Type": "Hybrid", "Distance_KM": 699, "Consumption_Units": 100}]
        d = fe.detect_anomalies(fe.apply_service_rules(fe.compute_metrics(frame(rows)), TODAY)).set_index("Vehicle_ID")
        self.assertEqual(d["Efficiency_Anomaly"].to_dict(), {"A": "No", "B": "Yes", "C": "No", "D": "Yes", "E": "Yes"})

    def test_06_priority_escalation(self):
        """Medium + anomaly escalates | Medium -> High (flagged); Low and Critical with an anomaly stay unchanged; Medium without anomaly stays Medium"""
        bad = {"Distance_KM": 3000, "Consumption_Units": 1000}                       # 3 km/kWh -> efficiency anomaly
        rows = [{"Vehicle_ID": "M1", "Next_Service_Date": pd.Timestamp("2026-10-25"), **bad},
                {"Vehicle_ID": "M2", "Next_Service_Date": pd.Timestamp("2026-10-25")},
                {"Vehicle_ID": "L1", "Next_Service_Date": pd.Timestamp("2026-12-01"), **bad},
                {"Vehicle_ID": "C1", "Next_Service_Date": pd.Timestamp("2026-10-01"), **bad}]
        d = fe.detect_anomalies(fe.apply_service_rules(fe.compute_metrics(frame(rows)), TODAY)).set_index("Vehicle_ID")
        self.assertEqual(d.loc["M1", "Maintenance_Priority"], "High")
        self.assertEqual(d.loc["M1", "Priority_Escalated"], "Yes")
        self.assertEqual(d.loc["M2", "Maintenance_Priority"], "Medium")
        self.assertEqual(d.loc["L1", "Maintenance_Priority"], "Low")
        self.assertEqual(d.loc["C1", "Maintenance_Priority"], "Critical")


class TestSanitize(unittest.TestCase):
    def test_10_cleaning(self):
        """Dirty values are repaired or flagged, never crash | text/negative numbers -> NaN + issue; duplicate ID dropped; missing ID dropped; 'electric' mapped to EV; bad e-mail flagged; '1,250' parsed"""
        raw = frame([{}, {"Vehicle_ID": "X-002", "Distance_KM": "abc"}, {"Vehicle_ID": "X-003", "Consumption_Units": -5},
                     {"Vehicle_ID": "X-001"}, {"Vehicle_ID": None}, {"Vehicle_ID": "X-006", "Vehicle_Type": "electric"},
                     {"Vehicle_ID": "X-007", "Customer_Email": "oops@@x"}, {"Vehicle_ID": "X-008", "Operating_Expense": "1,250"},
                     {"Vehicle_ID": "X-009", "Vehicle_Type": "rocket"}])
        raw["Distance_KM"] = raw["Distance_KM"].astype(object)
        clean, issues = fe.sanitize(raw, TODAY)
        c = clean.set_index("Vehicle_ID")
        self.assertEqual(len(clean), 7)                                              # one duplicate + one missing id dropped
        self.assertTrue(np.isnan(c.loc["X-002", "Distance_KM"]))
        self.assertTrue(np.isnan(c.loc["X-003", "Consumption_Units"]))
        self.assertEqual(c.loc["X-006", "Vehicle_Type"], "EV")
        self.assertEqual(c.loc["X-007", "Email_Valid"], "No")
        self.assertEqual(c.loc["X-008", "Operating_Expense"], 1250.0)
        self.assertEqual(c.loc["X-009", "Vehicle_Type"], "Unknown")
        text = " | ".join(issues["Issue"])
        for needle in ("Non-numeric", "Negative", "Duplicate Vehicle_ID", "Missing Vehicle_ID", "invalid e-mail", "Unknown or missing Vehicle_Type"):
            self.assertIn(needle, text)

    def test_11_dates(self):
        """Missing / invalid / illogical dates | missing Next_Service_Date -> status Unknown, priority Review; Next before Last flagged"""
        raw = frame([{"Vehicle_ID": "A", "Next_Service_Date": pd.NaT}, {"Vehicle_ID": "B", "Next_Service_Date": "not a date"},
                     {"Vehicle_ID": "C", "Last_Service_Date": pd.Timestamp("2026-11-01"), "Next_Service_Date": pd.Timestamp("2026-10-01")}])
        clean, issues = fe.sanitize(raw, TODAY)
        d = fe.apply_service_rules(fe.compute_metrics(clean), TODAY).set_index("Vehicle_ID")
        self.assertEqual(d.loc["A", "Service_Status"], "Unknown")
        self.assertEqual(d.loc["B", "Maintenance_Priority"], "Review")
        self.assertIn("not after the last service date", " ".join(issues["Issue"]))
        self.assertIn("in the future", " ".join(issues["Issue"]))


class TestFileErrors(Env):
    def test_20_missing_file(self):
        """Input file missing | FleetEngineError 'not found'"""
        with self.assertRaises(fe.FleetEngineError) as cm:
            fe.process_fleet(str(self.tmp / "nope.xlsx"), str(self.out))
        self.assertIn("not found", str(cm.exception))

    def test_21_corrupted_file(self):
        """Input is not a real workbook | FleetEngineError 'corrupted'"""
        bad = self.tmp / "bad.xlsx"
        bad.write_text("not excel")
        with self.assertRaises(fe.FleetEngineError) as cm:
            fe.process_fleet(str(bad), str(self.out))
        self.assertIn("corrupted", str(cm.exception))

    def test_22_wrong_sheet(self):
        """Sheet FleetData missing | FleetEngineError names the sheets that are present"""
        p = self.save(pd.read_excel(self.inp, sheet_name="FleetData"), sheet="Sheet1")
        with self.assertRaises(fe.FleetEngineError) as cm:
            fe.process_fleet(str(p), str(self.out))
        self.assertIn("Sheet1", str(cm.exception))

    def test_23_missing_column(self):
        """A required column is missing | FleetEngineError names the column"""
        p = self.save(pd.read_excel(self.inp, sheet_name="FleetData").drop(columns=["Next_Service_Date"]))
        with self.assertRaises(fe.FleetEngineError) as cm:
            fe.process_fleet(str(p), str(self.out))
        self.assertIn("Next_Service_Date", str(cm.exception))

    def test_24_empty_sheet(self):
        """Sheet has headers but no rows | FleetEngineError 'no data rows'"""
        p = self.save(pd.read_excel(self.inp, sheet_name="FleetData").iloc[0:0])
        with self.assertRaises(fe.FleetEngineError) as cm:
            fe.process_fleet(str(p), str(self.out))
        self.assertIn("no data rows", str(cm.exception))

    def test_25_cli_exit_codes_and_json(self):
        """Command line behaviour | success: exit 0 and JSON SUCCESS; bad input: exit 2 and JSON FAILED; bad --date: exit 2"""
        import io
        from contextlib import redirect_stdout, redirect_stderr
        def run(args):
            buf = io.StringIO()
            with redirect_stdout(buf), redirect_stderr(io.StringIO()):
                code = fe.main(args)
            return code, json.loads(buf.getvalue().strip().splitlines()[-1])
        code, js = run([str(self.inp), str(self.out), "--date", "2026-10-11"])
        self.assertEqual((code, js["status"]), (0, "SUCCESS"))
        code, js = run([str(self.tmp / "nope.xlsx"), str(self.out)])
        self.assertEqual((code, js["status"]), (2, "FAILED"))
        self.assertEqual(run([str(self.inp), str(self.out), "--date", "11/10/2026"])[0], 2)
        self.assertEqual(run([str(self.inp)])[0], 2)


class TestIntegration(Env):
    def setUp(self):
        super().setUp()
        self.summary = json.loads(fe.process_fleet(str(self.inp), str(self.out), "2026-10-11"))
        self.over = pd.read_excel(self.out, sheet_name="Fleet_Overview").set_index("Vehicle_ID")

    def test_30_summary_and_sheets(self):
        """Full run on the 50-row mock data | JSON string returned; workbook has Fleet_Overview, Executive_KPIs, Data_Quality; 50 rows"""
        self.assertEqual(self.summary["status"], "SUCCESS")
        self.assertEqual(self.summary["vehicles_processed"], 50)
        self.assertEqual(pd.ExcelFile(self.out).sheet_names, ["Fleet_Overview", "Executive_KPIs", "Data_Quality"])
        self.assertEqual(len(self.over), 50)

    def test_31_seeded_service_groups(self):
        """Seeded service-window vehicles | 4 Overdue/Critical, 5 Due This Week, 6 1-Month, 6 6-Month, rest Operational"""
        s = self.over["Service_Status"].value_counts().to_dict()
        self.assertEqual((s["Overdue"], s["Due This Week"], s["1 Month Reminder"], s["6 Month Reminder"], s["Operational"]), (4, 5, 6, 6, 29))
        self.assertTrue((self.over.loc[self.over["Service_Status"] == "Overdue", "Maintenance_Priority"] == "Critical").all())

    def test_32_seeded_anomalies(self):
        """Seeded anomalies | exactly DS-002 and PT-004 (cost) and EV-007 (efficiency) flagged; DS-002 and EV-007 escalated Medium -> High"""
        flagged = set(self.over.index[self.over["Anomaly_Flag"] == "Yes"])
        self.assertEqual(flagged, {"DS-002", "PT-004", "EV-007"})
        self.assertEqual(self.over.loc["DS-002", "Maintenance_Priority"], "High")
        self.assertEqual(self.over.loc["EV-007", "Priority_Escalated"], "Yes")
        self.assertEqual(self.over.loc["PT-004", "Maintenance_Priority"], "Normal")

    def test_33_seeded_data_problems(self):
        """Seeded data problems | zero-distance HY-001 has blank cost/efficiency and a data flag; PT-001 (blank e-mail) and PT-003 (bad e-mail) are not notified"""
        self.assertTrue(pd.isna(self.over.loc["HY-001", "Cost_Per_KM"]))
        self.assertIn("Zero distance", self.over.loc["HY-001", "Data_Quality_Flag"])
        self.assertEqual(self.over.loc["PT-001", "Notify_Customer"], "No")
        self.assertEqual(self.over.loc["PT-003", "Notify_Customer"], "No")
        self.assertEqual(self.summary["customers_to_notify"], 19)

    def test_34_kpis(self):
        """Executive_KPIs values | agree with the detail sheet (totals, powertrain counts, critical count, anomaly count, average cost/km per type)"""
        k = pd.read_excel(self.out, sheet_name="Executive_KPIs")
        get = lambda sec, m: k[(k["Section"] == sec) & (k["Metric"] == m)]["Value"].iloc[0]
        self.assertEqual(int(get("Overview", "Total Vehicles")), 50)
        self.assertEqual(int(get("Overview", "Critical / Overdue Count")), 4)
        self.assertEqual(int(get("Overview", "Anomaly Count")), 3)
        for t in ["EV", "Petrol", "Diesel", "Hybrid"]:
            self.assertEqual(int(get("Powertrain Breakdown", t)), int((self.over["Vehicle_Type"] == t).sum()))
            self.assertAlmostEqual(float(get("Average Cost per KM (INR)", t)), round(self.over.loc[self.over["Vehicle_Type"] == t, "Cost_Per_KM"].mean(), 2), places=2)

    def test_35_notification_fields(self):
        """Fields the e-mail bot needs | every row has Status_Color, Recommended_Action, Next_Service_Date_Text, Days_Message; overdue wording correct"""
        for col in ("Status_Color", "Recommended_Action", "Next_Service_Date_Text", "Days_Message"):
            self.assertFalse(self.over[col].isna().any(), col)
        row = self.over[self.over["Service_Status"] == "Overdue"].iloc[0]
        self.assertIn("overdue", row["Days_Message"])
        self.assertTrue(row["Status_Color"].startswith("#"))

    def test_36_idempotent_rerun(self):
        """Running twice | same numbers, output overwritten without error"""
        again = json.loads(fe.process_fleet(str(self.inp), str(self.out), "2026-10-11"))
        self.assertEqual(again, self.summary)

    def test_37_other_date_shifts_windows(self):
        """Different current date | 8 days later the 'Due This Week' vehicle with +7 days becomes Overdue... and nothing crashes"""
        out2 = self.tmp / "later.xlsx"
        fe.process_fleet(str(self.inp), str(out2), date(2026, 10, 19))
        later = pd.read_excel(out2, sheet_name="Fleet_Overview")
        self.assertGreater((later["Service_Status"] == "Overdue").sum(), 4)


if __name__ == "__main__":
    unittest.main(verbosity=2)
