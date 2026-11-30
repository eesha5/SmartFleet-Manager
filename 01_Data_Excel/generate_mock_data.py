"""
generate_mock_data.py  -  PART 3 (Data & Excel layer)

Builds raw_fleet_data.xlsx: 50 SYNTHETIC vehicles across 4 powertrains, with the
edge cases the other two parts need for testing. All names are invented.

    python generate_mock_data.py                      # dates relative to today
    python generate_mock_data.py --today 2026-10-11   # fixed as-of date
    python generate_mock_data.py --seed 7 --out my.xlsx

Sheets written
    FleetData        the 9-column data contract (this is the only sheet the engine reads)
    Data_Dictionary  column definitions and rules, for humans
    Seeded_Cases     which vehicle is which edge case (answer key for testing; the engine ignores it)

Needs: pandas, numpy, openpyxl
"""
import argparse
import random
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

COLUMNS = ["Vehicle_ID", "Vehicle_Type", "Customer_Name", "Customer_Email", "Distance_KM",
           "Consumption_Units", "Operating_Expense", "Last_Service_Date", "Next_Service_Date"]

# Customer contact addresses rotate through the three team inboxes so test e-mails land with the team.
TEAM_EMAILS = ["eesha.masand.btech2024@sitpune.edu.in",
               "arnav.vadhera.btech2024@sitpune.edu.in",
               "ghenand.kaustubh.btech2024@sitpune.edu.in"]

CUSTOMERS = ["Orbit Logistics", "GreenLoop Mobility", "CampusRide Services", "MetroPod Transit", "SwiftCargo Pvt Ltd",
             "Sahyadri Tours", "NimbusAir Shuttles", "UrbanHaul Co", "BlueLeaf Rentals", "Kaveri Freight",
             "Deccan Cabs", "PunePrime Fleet", "Harbor Line Couriers", "Vindhya Transport", "Lotus City Rides",
             "AeroLink Ground Services", "Konkan Movers", "Zenith Travel Co"]

PREFIX = {"EV": "EV", "Petrol": "PT", "Diesel": "DS", "Hybrid": "HY"}
COUNTS = {"EV": 14, "Petrol": 13, "Diesel": 12, "Hybrid": 11}                     # = 50
CONSUMPTION_100KM = {"EV": (15, 22), "Petrol": (8, 12), "Diesel": (6, 10), "Hybrid": (6, 8)}   # kWh or L per 100 km
COST_PER_KM = {"EV": (4.5, 7.5), "Petrol": (9.0, 13.0), "Diesel": (8.0, 11.5), "Hybrid": (7.0, 10.0)}   # Rs per km

# days from the as-of date until Next_Service_Date, per seeded group
OVERDUE = [-45, -20, -9, -3]                    # 4
URGENT = [0, 2, 4, 6, 7]                        # 5   (due within 7 days)
APPROACHING = [9, 12, 15, 21, 25, 30]           # 6   (8-30 days)
FUTURE = [31, 55, 90, 120, 150, 180]            # 6   (31-180 days)


def build(today: date, seed: int):
    rng = np.random.default_rng(seed)
    random.seed(seed)

    types = [t for t, n in COUNTS.items() for _ in range(n)]
    random.shuffle(types)

    # ---- assign a service offset (days) to every vehicle
    offsets = OVERDUE + URGENT + APPROACHING + FUTURE
    offsets += [int(x) for x in rng.integers(181, 366, size=50 - len(offsets))]          # operational (> 180)
    random.shuffle(offsets)
    group_of = {}
    for o in offsets:
        group_of[o] = ("Overdue" if o < 0 else "Due This Week" if o <= 7 else "1 Month" if o <= 30
                       else "6 Month" if o <= 180 else "Operational")

    rows, notes = [], []
    counters = {t: 0 for t in COUNTS}
    for i, (vtype, off) in enumerate(zip(types, offsets)):
        counters[vtype] += 1
        vid = f"{PREFIX[vtype]}-{counters[vtype]:03d}"
        dist = float(rng.uniform(900, 4800))
        cons = dist * float(rng.uniform(*CONSUMPTION_100KM[vtype])) / 100
        cost = dist * float(rng.uniform(*COST_PER_KM[vtype]))
        nxt = today + timedelta(days=off)
        interval = 180 if off <= 180 else 365
        rows.append({
            "Vehicle_ID": vid, "Vehicle_Type": vtype, "Customer_Name": CUSTOMERS[i % len(CUSTOMERS)],
            "Customer_Email": TEAM_EMAILS[i % 3], "Distance_KM": round(dist, 1), "Consumption_Units": round(cons, 2),
            "Operating_Expense": round(cost, 2), "Last_Service_Date": nxt - timedelta(days=interval),
            "Next_Service_Date": nxt, "_off": off,
        })
    df = pd.DataFrame(rows)

    def pick(group, vtype=None, skip=()):
        """first vehicle of a service group (optionally of one type) not already used for a seeded case"""
        for idx, r in df.iterrows():
            if group_of[r["_off"]] == group and (vtype is None or r["Vehicle_Type"] == vtype) and idx not in skip:
                return idx
        raise RuntimeError(f"no vehicle for {group}/{vtype}")

    used = set()

    def seed_case(idx, name, detail):
        used.add(idx)
        notes.append({"Vehicle_ID": df.at[idx, "Vehicle_ID"], "Seeded_Case": name, "What_Was_Done": detail})

    # 2 anomalous high-expense vehicles - different powertrains so they cannot hide each other statistically
    i1 = pick("1 Month", "Diesel", used)       # in the Medium window -> engine must escalate Medium -> High
    df.at[i1, "Operating_Expense"] = round(df.at[i1, "Distance_KM"] * 31.0, 2)
    seed_case(i1, "Anomalous high expense (+ escalation demo)", "Cost per km ~ Rs 31 (3x normal). Service in 8-30 days = Medium, should become High")
    i2 = pick("Operational", "Petrol", used)
    df.at[i2, "Operating_Expense"] = round(df.at[i2, "Distance_KM"] * 42.0, 2)
    seed_case(i2, "Anomalous high expense", "Cost per km ~ Rs 42 (abnormal repair bill). Service is far away so only the anomaly flag matters")

    # 1 inefficient EV (extra case so the efficiency rule is demonstrated)
    i3 = pick("1 Month", "EV", used)
    df.at[i3, "Consumption_Units"] = round(df.at[i3, "Distance_KM"] * 32 / 100, 2)     # 32 kWh/100km = 3.1 km/kWh
    seed_case(i3, "Inefficient EV (extra)", "32 kWh/100km = 3.1 km/kWh, below the 3.5 km/kWh threshold. Medium window -> escalates to High")

    # 1 data anomaly: zero distance
    i4 = pick("Operational", "Hybrid", used)
    df.at[i4, "Distance_KM"] = 0.0
    df.at[i4, "Consumption_Units"] = 0.0
    df.at[i4, "Operating_Expense"] = 12500.0
    seed_case(i4, "Data anomaly: zero distance", "Distance 0 with expense 12 500 -> cost/km and efficiency cannot be computed (zero-division guard)")

    # 2 invalid e-mail addresses (for UiPath exception handling)
    i5 = pick("6 Month", None, used)
    df.at[i5, "Customer_Email"] = "accounts@@blueleaf-rentals"
    seed_case(i5, "Invalid e-mail (extra)", "Malformed address 'accounts@@blueleaf-rentals' -> UiPath must skip it and log it")
    i6 = pick("Due This Week", None, used)
    df.at[i6, "Customer_Email"] = None
    seed_case(i6, "Missing e-mail (extra)", "Blank address -> UiPath must skip it and log it")

    for g, label in [("Overdue", "Overdue"), ("Due This Week", "Urgent (0-7 days)"), ("1 Month", "Approaching (8-30 days)"), ("6 Month", "Future (31-180 days)")]:
        for idx, r in df.iterrows():
            if group_of[r["_off"]] == g:
                notes.append({"Vehicle_ID": r["Vehicle_ID"], "Seeded_Case": label, "What_Was_Done": f"Next_Service_Date = as-of date {r['_off']:+d} days"})

    df = df[COLUMNS]
    return df, pd.DataFrame(notes).sort_values(["Seeded_Case", "Vehicle_ID"]).reset_index(drop=True)


DICTIONARY = [
    ("Vehicle_ID", "Text", "Yes", "Unique. Pattern: 2 capital letters, dash, 3 digits (EV-001, PT-004, DS-010, HY-002).", "Duplicates are rejected (first row kept)."),
    ("Vehicle_Type", "Text (list)", "Yes", "One of: EV, Petrol, Diesel, Hybrid (case-insensitive; common synonyms are mapped).", "Unknown types are flagged; efficiency is not computed."),
    ("Customer_Name", "Text", "Yes", "Owner / lessee name, max 80 characters.", "Used in the e-mail greeting."),
    ("Customer_Email", "Text", "Yes", "Valid address: name@domain.tld, single @, no spaces.", "Invalid/blank = vehicle is analysed but NO e-mail is sent."),
    ("Distance_KM", "Number", "Yes", "Kilometres driven in the reporting period. >= 0 (0 allowed but flagged), <= 100 000.", "Negative/blank -> treated as missing and flagged."),
    ("Consumption_Units", "Number", "Yes", "kWh for EV; litres for Petrol, Diesel and Hybrid. >= 0.", "Negative/blank -> missing and flagged."),
    ("Operating_Expense", "Number (INR)", "Yes", "Total operating cost for the same period (energy, repairs, tyres, insurance share...). >= 0.", "Negative/blank -> missing and flagged."),
    ("Last_Service_Date", "Date", "Yes", "ISO date YYYY-MM-DD. Must not be in the future.", "Invalid -> flagged."),
    ("Next_Service_Date", "Date", "Yes", "ISO date YYYY-MM-DD. Must be after Last_Service_Date.", "Missing/invalid -> Service_Status = Unknown."),
]


def write_workbook(df, notes, out: Path):
    out.parent.mkdir(parents=True, exist_ok=True)
    dd = pd.DataFrame(DICTIONARY, columns=["Column", "Type", "Required", "Format and constraints", "If violated"])
    with pd.ExcelWriter(out, engine="openpyxl", datetime_format="yyyy-mm-dd", date_format="yyyy-mm-dd") as xw:
        df.to_excel(xw, sheet_name="FleetData", index=False)
        dd.to_excel(xw, sheet_name="Data_Dictionary", index=False)
        notes.to_excel(xw, sheet_name="Seeded_Cases", index=False)
        wb = xw.book
        hdr_fill = PatternFill("solid", fgColor="1F3864")
        for ws in wb.worksheets:
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = hdr_fill
                c.alignment = Alignment(vertical="center", wrap_text=True)
            ws.freeze_panes = "A2"
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(12, width + 2), 60)
        ws = wb["FleetData"]
        last = len(df) + 1 + 200                                    # validation also covers rows added later
        for col in ("H", "I"):
            for r in range(2, len(df) + 2):
                ws[f"{col}{r}"].number_format = "yyyy-mm-dd"
        dv_type = DataValidation(type="list", formula1='"EV,Petrol,Diesel,Hybrid"', allow_blank=False,
                                 showErrorMessage=True, errorTitle="Vehicle_Type", error="Choose EV, Petrol, Diesel or Hybrid")
        dv_num = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=False,
                                showErrorMessage=True, errorTitle="Number", error="Enter a number >= 0")
        dv_date = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=False,
                                 showErrorMessage=True, errorTitle="Date", error="Enter a valid date (YYYY-MM-DD)")
        dv_mail = DataValidation(type="custom", formula1='AND(ISNUMBER(FIND("@",D2)),ISERROR(FIND(" ",D2)),LEN(D2)-LEN(SUBSTITUTE(D2,"@",""))=1)',
                                 allow_blank=True, showErrorMessage=True, errorTitle="E-mail", error="Enter a valid address like name@domain.com")
        for dv, rng_ in [(dv_type, f"B2:B{last}"), (dv_num, f"E2:G{last}"), (dv_date, f"H2:I{last}"), (dv_mail, f"D2:D{last}")]:
            ws.add_data_validation(dv)
            dv.add(rng_)


def main():
    ap = argparse.ArgumentParser(description="Generate the 50-row mock fleet workbook")
    ap.add_argument("--today", default=None, help="as-of date YYYY-MM-DD (default: today)")
    ap.add_argument("--seed", type=int, default=11)
    ap.add_argument("--out", default=str(Path(__file__).resolve().parent / "raw_fleet_data.xlsx"))
    a = ap.parse_args()
    today = date.fromisoformat(a.today) if a.today else date.today()
    df, notes = build(today, a.seed)
    write_workbook(df, notes, Path(a.out))
    print(f"Wrote {a.out}  ({len(df)} rows, as-of {today})")
    print(df["Vehicle_Type"].value_counts().to_string())
    print("Run the engine on the same day, or pass --date", today, "to it.")


if __name__ == "__main__":
    main()
