"""
fleet_engine.py  -  PART 2 (Analytics engine)

Reads  raw_fleet_data.xlsx  (sheet FleetData)  ->  cleans it  ->  computes normalised metrics  ->
applies the maintenance rules and anomaly detection  ->  writes  fleet_processed_report.xlsx.

Entry point for UiPath (Python Scope -> Invoke Python Method):

    process_fleet(input_path, output_path)        returns a JSON *string* summary

Command line (UiPath Start Process fallback, or manual testing):

    python fleet_engine.py raw_fleet_data.xlsx fleet_processed_report.xlsx [--date YYYY-MM-DD]

    exit code 0 = success | 2 = input problem (bad file / sheet / columns) | 1 = unexpected error
    stdout     = one JSON line  {"status": "SUCCESS" | "FAILED", ...}

Needs: pandas, numpy, openpyxl.   Written to run on Python 3.8+.
"""
import json
import os
import re
import sys
from datetime import date, datetime

import numpy as np
import pandas as pd
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# =============================================================== settings (all rules in one place)
INPUT_SHEET = "FleetData"
REQUIRED_COLUMNS = ["Vehicle_ID", "Vehicle_Type", "Customer_Name", "Customer_Email", "Distance_KM",
                    "Consumption_Units", "Operating_Expense", "Last_Service_Date", "Next_Service_Date"]
VALID_TYPES = ["EV", "Petrol", "Diesel", "Hybrid"]
TYPE_ALIASES = {"ev": "EV", "electric": "EV", "bev": "EV", "petrol": "Petrol", "gasoline": "Petrol", "gas": "Petrol",
                "diesel": "Diesel", "hybrid": "Hybrid", "hev": "Hybrid", "phev": "Hybrid"}

# service windows: (status, priority, last day of the window)   Days_Until_Service <= upper bound
STATUS_RULES = [("Overdue", "Critical", -1), ("Due This Week", "High", 7), ("1 Month Reminder", "Medium", 30),
                ("6 Month Reminder", "Low", 180)]
DEFAULT_STATUS = ("Operational", "Normal")
NOTIFY_STATUSES = ["Overdue", "Due This Week", "1 Month Reminder", "6 Month Reminder"]

COST_SIGMA = 2.0                       # cost anomaly: Cost_Per_KM > mean + 2 * std  (per Vehicle_Type)
MIN_GROUP_FOR_STATS = 3                # need at least this many valid vehicles of a type to judge cost
EV_MIN_KM_PER_KWH = 3.5                # efficiency anomaly thresholds
ICE_MIN_KM_PER_L = 7.0                 # applied to Petrol, Diesel and Hybrid
MAX_DISTANCE_KM = 100000

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[A-Za-z]{2,}$")

STATUS_COLOR = {"Overdue": "#C62828", "Due This Week": "#E65100", "1 Month Reminder": "#A65F00",
                "6 Month Reminder": "#1565C0", "Operational": "#2E7D32", "Unknown": "#616161"}
ACTION_TEXT = {
    "Overdue": "Your vehicle's service is overdue. Please book an urgent service appointment immediately.",
    "Due This Week": "Your vehicle's service is due within the next 7 days. Please confirm a service slot this week.",
    "1 Month Reminder": "Your vehicle's service is due within the next month. Please book a convenient slot soon.",
    "6 Month Reminder": "Your vehicle's next service is coming up in the next few months. You can book a slot in advance.",
    "Operational": "No action needed at this time.",
    "Unknown": "The next service date is missing for this vehicle. Please contact the fleet service desk.",
}
ANOMALY_NOTE = " Our team has also noticed unusual running cost or efficiency on this vehicle and will review it."


class FleetEngineError(Exception):
    """Problem with the input that the user can fix (missing file/sheet/column, empty data)."""


# =========================================================================== 1. read + sanitise
def read_raw(input_path):
    if not input_path or not os.path.isfile(input_path):
        raise FleetEngineError("Input file not found: %s" % input_path)
    try:
        xl = pd.ExcelFile(input_path)
    except Exception as exc:
        raise FleetEngineError("Cannot open '%s' - corrupted or not an Excel workbook (%s)"
                               % (os.path.basename(input_path), type(exc).__name__))
    if INPUT_SHEET not in xl.sheet_names:
        raise FleetEngineError("Sheet '%s' not found. Sheets present: %s" % (INPUT_SHEET, ", ".join(xl.sheet_names)))
    df = xl.parse(INPUT_SHEET)
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise FleetEngineError("Sheet '%s' is missing column(s): %s" % (INPUT_SHEET, ", ".join(missing)))
    df = df[REQUIRED_COLUMNS].dropna(how="all").reset_index(drop=True)
    if df.empty:
        raise FleetEngineError("Sheet '%s' has no data rows." % INPUT_SHEET)
    df["Source_Row"] = df.index + 2
    return df


def _txt(v):
    """any cell value -> stripped string, or None when blank / NaN (works on old and new pandas)"""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    t = str(v).strip()
    return t if t and t.lower() not in ("nan", "none", "nat") else None


_PD_MAJOR = int(pd.__version__.split(".")[0])


def _to_date(series):
    """mixed date cells (real dates + text) -> Timestamp / NaT, consistent on old and new pandas"""
    if _PD_MAJOR >= 2:
        return pd.to_datetime(series, errors="coerce", format="mixed")
    return pd.to_datetime(series, errors="coerce")


def _to_number(series):
    """'1,250.5' / ' 300 ' / 'abc' -> float / NaN"""
    cleaned = series.astype(str).str.replace(",", "", regex=False).str.strip()
    cleaned = cleaned.replace({"": np.nan, "nan": np.nan, "None": np.nan, "NaT": np.nan})
    return pd.to_numeric(cleaned, errors="coerce")


def sanitize(raw, today):
    """Return (clean_df, issues_df). Never raises on bad rows: they are repaired or flagged."""
    df = raw.copy()
    issues = []

    def issue(i, field, text, action):
        issues.append({"Vehicle_ID": df.at[i, "Vehicle_ID"], "Source_Row": int(df.at[i, "Source_Row"]),
                       "Field": field, "Issue": text, "Action": action})

    # ---- text columns
    for c in ["Vehicle_ID", "Vehicle_Type", "Customer_Name", "Customer_Email"]:
        df[c] = df[c].apply(_txt)

    # ---- rows without an ID cannot be reported
    no_id = df["Vehicle_ID"].isna()
    for i in df.index[no_id]:
        issues.append({"Vehicle_ID": None, "Source_Row": int(df.at[i, "Source_Row"]), "Field": "Vehicle_ID",
                       "Issue": "Missing Vehicle_ID", "Action": "Row dropped"})
    df = df[~no_id].copy().reset_index(drop=True)

    dup = df["Vehicle_ID"].duplicated(keep="first")
    for i in df.index[dup]:
        issue(i, "Vehicle_ID", "Duplicate Vehicle_ID", "Row dropped (first occurrence kept)")
    df = df[~dup].copy().reset_index(drop=True)

    # ---- vehicle type
    mapped = df["Vehicle_Type"].apply(lambda v: TYPE_ALIASES.get(v.lower()) if isinstance(v, str) else None)
    for i in df.index[mapped.isna()]:
        issue(i, "Vehicle_Type", "Unknown or missing Vehicle_Type '%s'" % df.at[i, "Vehicle_Type"],
              "Kept as 'Unknown'; efficiency not computed")
    df["Vehicle_Type"] = mapped.fillna("Unknown")

    df["Customer_Name"] = df["Customer_Name"].fillna("Customer")

    # ---- e-mail
    df["Email_Valid"] = df["Customer_Email"].apply(
        lambda v: "Yes" if isinstance(v, str) and EMAIL_RE.match(v) and "@@" not in v else "No")
    for i in df.index[df["Email_Valid"] == "No"]:
        issue(i, "Customer_Email", "Missing or invalid e-mail '%s'" % (_txt(df.at[i, "Customer_Email"]) or "(blank)"),
              "Analysed normally; customer e-mail must NOT be sent")

    # ---- numbers
    for c, upper in [("Distance_KM", MAX_DISTANCE_KM), ("Consumption_Units", None), ("Operating_Expense", None)]:
        raw_col = df[c]
        df[c] = _to_number(raw_col)
        for i in df.index[raw_col.notna() & df[c].isna()]:
            issue(i, c, "Non-numeric value '%s'" % raw_col[i], "Treated as missing")
        for i in df.index[raw_col.isna()]:
            issue(i, c, "Missing value", "Treated as missing")
        for i in df.index[df[c] < 0]:
            issue(i, c, "Negative value %s" % df.at[i, c], "Treated as missing")
            df.at[i, c] = np.nan
        if upper:
            for i in df.index[df[c] > upper]:
                issue(i, c, "Implausible value %s (> %s)" % (df.at[i, c], upper), "Treated as missing")
                df.at[i, c] = np.nan
    for i in df.index[df["Distance_KM"] == 0]:
        issue(i, "Distance_KM", "Zero distance", "Cost per km and efficiency cannot be computed (guarded)")

    # ---- dates
    for c in ["Last_Service_Date", "Next_Service_Date"]:
        raw_col = df[c]
        df[c] = _to_date(raw_col)
        for i in df.index[df[c].isna()]:
            issue(i, c, "Missing or invalid date '%s'" % raw_col[i] if pd.notna(raw_col[i]) else "Missing date",
                  "Service status set to 'Unknown'" if c == "Next_Service_Date" else "Ignored")
    for i in df.index[(df["Last_Service_Date"] > pd.Timestamp(today))]:
        issue(i, "Last_Service_Date", "Last service date is in the future", "Kept - please verify")
    for i in df.index[(df["Next_Service_Date"] <= df["Last_Service_Date"])]:
        issue(i, "Next_Service_Date", "Next service date is not after the last service date", "Kept - please verify")

    notes = {}
    for it in issues:
        notes.setdefault(it["Vehicle_ID"], []).append(it["Field"] + ": " + it["Issue"])
    df["Data_Quality_Flag"] = df["Vehicle_ID"].map(lambda v: "; ".join(notes[v]) if v in notes else "OK")
    return df, pd.DataFrame(issues, columns=["Vehicle_ID", "Source_Row", "Field", "Issue", "Action"])


# =========================================================================== 2. metrics
def compute_metrics(df):
    """Cost per km and efficiency normalised across powertrains. Zero-division safe."""
    df = df.copy()
    dist, cons, exp = df["Distance_KM"], df["Consumption_Units"], df["Operating_Expense"]
    ok_dist = dist > 0

    df["Cost_Per_KM"] = np.where(ok_dist & exp.notna(), exp / dist.where(ok_dist), np.nan)

    is_ev = df["Vehicle_Type"] == "EV"
    is_ice = df["Vehicle_Type"].isin(["Petrol", "Diesel", "Hybrid"])
    ok_eff = ok_dist & (cons > 0)

    df["Efficiency_Value"] = np.where(ok_eff & (is_ev | is_ice), dist / cons.where(cons > 0), np.nan)
    df["Efficiency_Unit"] = np.where(is_ev, "km/kWh", np.where(is_ice, "km/L", ""))
    df["Consumption_Per_100km"] = np.where(ok_eff & (is_ev | is_ice), cons / dist.where(ok_dist) * 100, np.nan)
    df["Consumption_Per_100km_Unit"] = np.where(is_ev, "kWh/100km", np.where(is_ice, "L/100km", ""))
    df["L_Per_100km"] = np.where(ok_eff & is_ice, cons / dist.where(ok_dist) * 100, np.nan)

    # comparable across powertrains: 100 = typical for the same Vehicle_Type
    med = df.groupby("Vehicle_Type")["Efficiency_Value"].transform("median")
    df["Efficiency_Index"] = np.where(df["Efficiency_Value"].notna() & (med > 0), df["Efficiency_Value"] / med * 100, np.nan)
    return df


# =========================================================================== 3. maintenance rules
def classify_service(days):
    """Days_Until_Service -> (Service_Status, Maintenance_Priority)"""
    if days is None or pd.isna(days):
        return "Unknown", "Review"
    for status, priority, upper in STATUS_RULES:
        if days <= upper:
            return status, priority
    return DEFAULT_STATUS


def apply_service_rules(df, today):
    df = df.copy()
    today_ts = pd.Timestamp(today)
    days = (df["Next_Service_Date"] - today_ts).dt.days
    df["Days_Until_Service"] = days.astype("Int64") if hasattr(days, "astype") else days
    res = [classify_service(None if pd.isna(d) else int(d)) for d in days]
    df["Service_Status"] = [r[0] for r in res]
    df["Maintenance_Priority"] = [r[1] for r in res]
    return df


# =========================================================================== 4. anomaly detection
def detect_anomalies(df):
    df = df.copy()
    df["Cost_Anomaly_Threshold"] = np.nan
    df["Cost_Anomaly"] = "No"
    for vtype, grp in df.groupby("Vehicle_Type"):
        vals = grp["Cost_Per_KM"].dropna()
        if len(vals) < MIN_GROUP_FOR_STATS:
            continue
        thr = vals.mean() + COST_SIGMA * vals.std()          # sample std (ddof=1)
        df.loc[grp.index, "Cost_Anomaly_Threshold"] = thr
        df.loc[grp.index[grp["Cost_Per_KM"] > thr], "Cost_Anomaly"] = "Yes"

    is_ev = df["Vehicle_Type"] == "EV"
    is_ice = df["Vehicle_Type"].isin(["Petrol", "Diesel", "Hybrid"])
    low_eff = (is_ev & (df["Efficiency_Value"] < EV_MIN_KM_PER_KWH)) | (is_ice & (df["Efficiency_Value"] < ICE_MIN_KM_PER_L))
    df["Efficiency_Anomaly"] = np.where(low_eff, "Yes", "No")
    df["Anomaly_Flag"] = np.where((df["Cost_Anomaly"] == "Yes") | (df["Efficiency_Anomaly"] == "Yes"), "Yes", "No")

    reasons = []
    for _, r in df.iterrows():
        parts = []
        if r["Cost_Anomaly"] == "Yes":
            parts.append("Cost/km Rs %.2f above %s limit Rs %.2f" % (r["Cost_Per_KM"], r["Vehicle_Type"], r["Cost_Anomaly_Threshold"]))
        if r["Efficiency_Anomaly"] == "Yes":
            lim = EV_MIN_KM_PER_KWH if r["Vehicle_Type"] == "EV" else ICE_MIN_KM_PER_L
            parts.append("Efficiency %.2f %s below %.1f" % (r["Efficiency_Value"], r["Efficiency_Unit"], lim))
        reasons.append("; ".join(parts))
    df["Anomaly_Reason"] = reasons

    # escalation rule: Medium + anomaly -> High
    esc = (df["Anomaly_Flag"] == "Yes") & (df["Maintenance_Priority"] == "Medium")
    df["Priority_Escalated"] = np.where(esc, "Yes", "No")
    df.loc[esc, "Maintenance_Priority"] = "High"
    return df


# =========================================================================== 5. fields for the e-mail bot
def add_notification_fields(df):
    df = df.copy()
    df["Next_Service_Date_Text"] = df["Next_Service_Date"].dt.strftime("%d %b %Y").fillna("Not scheduled")
    df["Status_Color"] = df["Service_Status"].map(STATUS_COLOR).fillna("#616161")

    def days_msg(d):
        if pd.isna(d):
            return "date not scheduled"
        d = int(d)
        if d < 0:
            return "%d day%s overdue" % (-d, "" if d == -1 else "s")
        if d == 0:
            return "due today"
        return "due in %d day%s" % (d, "" if d == 1 else "s")
    df["Days_Message"] = df["Days_Until_Service"].apply(days_msg)
    df["Recommended_Action"] = [ACTION_TEXT.get(s, "") + (ANOMALY_NOTE if a == "Yes" and s != "Operational" else "")
                                for s, a in zip(df["Service_Status"], df["Anomaly_Flag"])]
    df["Notify_Customer"] = np.where(df["Service_Status"].isin(NOTIFY_STATUSES) & (df["Email_Valid"] == "Yes"), "Yes", "No")
    return df


# =========================================================================== 6. KPIs
def build_kpis(df, report_date):
    rows = []

    def add(section, metric, value):
        rows.append({"Section": section, "Metric": metric, "Value": value})

    add("Overview", "Report Date", report_date.strftime("%d %b %Y"))
    add("Overview", "Total Vehicles", int(len(df)))
    add("Overview", "Critical / Overdue Count", int((df["Maintenance_Priority"] == "Critical").sum()))
    add("Overview", "High Priority Count", int((df["Maintenance_Priority"] == "High").sum()))
    add("Overview", "Anomaly Count", int((df["Anomaly_Flag"] == "Yes").sum()))
    add("Overview", "Vehicles With Data Issues", int((df["Data_Quality_Flag"] != "OK").sum()))
    add("Overview", "Customers To Notify", int((df["Notify_Customer"] == "Yes").sum()))
    add("Overview", "Total Operating Expense (INR)", round(float(df["Operating_Expense"].sum()), 2))
    for t in VALID_TYPES:
        add("Powertrain Breakdown", t, int((df["Vehicle_Type"] == t).sum()))
    for t in VALID_TYPES:
        v = df.loc[df["Vehicle_Type"] == t, "Cost_Per_KM"].mean()
        add("Average Cost per KM (INR)", t, None if pd.isna(v) else round(float(v), 2))
    for s in ["Overdue", "Due This Week", "1 Month Reminder", "6 Month Reminder", "Operational", "Unknown"]:
        add("Service Status", s, int((df["Service_Status"] == s).sum()))
    for p in ["Critical", "High", "Medium", "Low", "Normal", "Review"]:
        add("Maintenance Priority", p, int((df["Maintenance_Priority"] == p).sum()))
    add("Anomalies", "Cost anomalies", int((df["Cost_Anomaly"] == "Yes").sum()))
    add("Anomalies", "Efficiency anomalies", int((df["Efficiency_Anomaly"] == "Yes").sum()))
    add("Anomalies", "Priority escalated Medium -> High", int((df["Priority_Escalated"] == "Yes").sum()))
    return pd.DataFrame(rows)


# =========================================================================== 7. Excel export
OVERVIEW_ORDER = [
    "Vehicle_ID", "Vehicle_Type", "Customer_Name", "Customer_Email", "Distance_KM", "Consumption_Units",
    "Operating_Expense", "Last_Service_Date", "Next_Service_Date",
    "Cost_Per_KM", "Efficiency_Value", "Efficiency_Unit", "Consumption_Per_100km", "Consumption_Per_100km_Unit",
    "L_Per_100km", "Efficiency_Index", "Days_Until_Service", "Service_Status", "Maintenance_Priority",
    "Priority_Escalated", "Cost_Anomaly", "Cost_Anomaly_Threshold", "Efficiency_Anomaly", "Anomaly_Flag", "Anomaly_Reason",
    "Notify_Customer", "Email_Valid", "Next_Service_Date_Text", "Days_Message", "Status_Color", "Recommended_Action",
    "Data_Quality_Flag"]

FILL = {k: PatternFill("solid", start_color=v, end_color=v) for k, v in {
    "red": "F8CBAD", "orange": "FFD8A8", "yellow": "FFF2CC", "green": "E2EFDA", "grey": "EDEDED", "blue": "DDEBF7"}.items()}
THIN = Side(style="thin", color="BFBFBF")


def _style_header(ws, ncols, row=1):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", start_color="1F3864", end_color="1F3864")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 32


def write_report(df, kpis, issues, output_path):
    out_dir = os.path.dirname(os.path.abspath(output_path))
    os.makedirs(out_dir, exist_ok=True)
    over = df[[c for c in OVERVIEW_ORDER if c in df.columns]].copy()

    with pd.ExcelWriter(output_path, engine="openpyxl", datetime_format="dd-mmm-yyyy", date_format="dd-mmm-yyyy") as xw:
        over.to_excel(xw, sheet_name="Fleet_Overview", index=False)
        kpis.to_excel(xw, sheet_name="Executive_KPIs", index=False)
        (issues if len(issues) else pd.DataFrame([{"Vehicle_ID": "-", "Source_Row": None, "Field": "-", "Issue": "No data issues found", "Action": "-"}])
         ).to_excel(xw, sheet_name="Data_Quality", index=False)
        wb = xw.book

        # ---------------- Fleet_Overview
        ws = wb["Fleet_Overview"]
        n = len(over)
        cols = {name: i + 1 for i, name in enumerate(over.columns)}
        _style_header(ws, len(over.columns))
        ws.freeze_panes = "B2"
        ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(over.columns)), n + 1)
        widths = {"Customer_Email": 38, "Customer_Name": 24, "Anomaly_Reason": 56, "Recommended_Action": 60, "Data_Quality_Flag": 50,
                  "Days_Message": 18, "Service_Status": 18}
        for name, idx in cols.items():
            ws.column_dimensions[get_column_letter(idx)].width = widths.get(name, max(12, min(26, len(name) + 3)))
        fmt = {"Distance_KM": "#,##0.0", "Consumption_Units": "#,##0.00", "Operating_Expense": "#,##0.00", "Cost_Per_KM": "0.00",
               "Efficiency_Value": "0.00", "Consumption_Per_100km": "0.00", "L_Per_100km": "0.00", "Efficiency_Index": "0.0",
               "Cost_Anomaly_Threshold": "0.00", "Last_Service_Date": "dd-mmm-yyyy", "Next_Service_Date": "dd-mmm-yyyy"}
        for name, f in fmt.items():
            if name in cols:
                for r in range(2, n + 2):
                    ws.cell(row=r, column=cols[name]).number_format = f

        def colrng(name):
            L = get_column_letter(cols[name])
            return "%s2:%s%d" % (L, L, n + 1)

        pri, sta = colrng("Maintenance_Priority"), colrng("Service_Status")
        for text, fill in [("Critical", "red"), ("High", "orange"), ("Medium", "yellow"), ("Low", "blue"), ("Normal", "green"), ("Review", "grey")]:
            ws.conditional_formatting.add(pri, CellIsRule(operator="equal", formula=['"%s"' % text], fill=FILL[fill], font=Font(bold=True)))
        for text, fill in [("Overdue", "red"), ("Due This Week", "orange"), ("1 Month Reminder", "yellow"), ("6 Month Reminder", "blue"),
                           ("Operational", "green"), ("Unknown", "grey")]:
            ws.conditional_formatting.add(sta, CellIsRule(operator="equal", formula=['"%s"' % text], fill=FILL[fill]))
        for name in ("Anomaly_Flag", "Cost_Anomaly", "Efficiency_Anomaly", "Priority_Escalated"):
            ws.conditional_formatting.add(colrng(name), CellIsRule(operator="equal", formula=['"Yes"'], font=Font(bold=True, color="9C0006"), fill=FILL["red"]))
        ws.conditional_formatting.add(colrng("Email_Valid"), CellIsRule(operator="equal", formula=['"No"'], font=Font(bold=True, color="9C0006")))
        L = get_column_letter(cols["Data_Quality_Flag"])
        ws.conditional_formatting.add(colrng("Data_Quality_Flag"), FormulaRule(formula=['%s2<>"OK"' % L], fill=FILL["yellow"]))
        ws.conditional_formatting.add(colrng("Cost_Per_KM"), DataBarRule(start_type="min", end_type="max", color="5B9BD5"))

        # ---------------- Executive_KPIs
        wk = wb["Executive_KPIs"]
        _style_header(wk, 3)
        wk.column_dimensions["A"].width = 28
        wk.column_dimensions["B"].width = 36
        wk.column_dimensions["C"].width = 18
        sec_fill = {"Overview": "DDEBF7", "Powertrain Breakdown": "E2EFDA", "Average Cost per KM (INR)": "FFF2CC", "Service Status": "FCE4D6",
                    "Maintenance Priority": "EDEDED", "Anomalies": "F8CBAD"}
        first_row = {}
        for r in range(2, len(kpis) + 2):
            sec = wk.cell(row=r, column=1).value
            first_row.setdefault(sec, r)
            for c in (1, 2, 3):
                wk.cell(row=r, column=c).fill = PatternFill("solid", start_color=sec_fill.get(sec, "FFFFFF"), end_color=sec_fill.get(sec, "FFFFFF"))
                wk.cell(row=r, column=c).border = Border(bottom=THIN)
            wk.cell(row=r, column=3).alignment = Alignment(horizontal="right")
            if sec == "Overview" and wk.cell(row=r, column=2).value in ("Total Operating Expense (INR)",):
                wk.cell(row=r, column=3).number_format = "#,##0.00"
        wk.freeze_panes = "A2"

        def block(section):
            r0 = first_row[section]
            r1 = r0
            while r1 + 1 <= len(kpis) + 1 and wk.cell(row=r1 + 1, column=1).value == section:
                r1 += 1
            return r0, r1

        r0, r1 = block("Powertrain Breakdown")
        pie = PieChart()
        pie.title = "Fleet by powertrain"
        pie.add_data(Reference(wk, min_col=3, min_row=r0, max_row=r1), titles_from_data=False)
        pie.set_categories(Reference(wk, min_col=2, min_row=r0, max_row=r1))
        pie.height, pie.width = 7.5, 11
        wk.add_chart(pie, "E2")
        r0, r1 = block("Average Cost per KM (INR)")
        bar = BarChart()
        bar.type = "col"
        bar.title = "Average cost per km by powertrain (INR)"
        bar.add_data(Reference(wk, min_col=3, min_row=r0, max_row=r1), titles_from_data=False)
        bar.set_categories(Reference(wk, min_col=2, min_row=r0, max_row=r1))
        bar.legend = None
        bar.height, bar.width = 7.5, 11
        wk.add_chart(bar, "E18")
        r0, r1 = block("Service Status")
        bar2 = BarChart()
        bar2.type = "bar"
        bar2.title = "Vehicles by service status"
        bar2.add_data(Reference(wk, min_col=3, min_row=r0, max_row=r1), titles_from_data=False)
        bar2.set_categories(Reference(wk, min_col=2, min_row=r0, max_row=r1))
        bar2.legend = None
        bar2.height, bar2.width = 7.5, 11
        wk.add_chart(bar2, "E34")

        # ---------------- Data_Quality
        wq = wb["Data_Quality"]
        _style_header(wq, 5)
        for L_, w in zip("ABCDE", (14, 12, 22, 60, 55)):
            wq.column_dimensions[L_].width = w
        wq.freeze_panes = "A2"
    return output_path


# =========================================================================== 8. public entry point
def process_fleet(input_path, output_path, current_date=None):
    """Run the whole pipeline. Returns a JSON string (easy to read from UiPath).
    Raises FleetEngineError for input problems."""
    if current_date is None:
        today = date.today()
    elif isinstance(current_date, str):
        today = datetime.strptime(current_date, "%Y-%m-%d").date()
    elif isinstance(current_date, datetime):
        today = current_date.date()
    else:
        today = current_date

    raw = read_raw(str(input_path))
    clean, issues = sanitize(raw, today)
    if clean.empty:
        raise FleetEngineError("No usable rows after cleaning (all rows had missing or duplicate Vehicle_ID).")
    df = compute_metrics(clean)
    df = apply_service_rules(df, today)
    df = detect_anomalies(df)
    df = add_notification_fields(df)
    kpis = build_kpis(df, today)
    write_report(df, kpis, issues, str(output_path))

    summary = {
        "status": "SUCCESS", "as_of": today.isoformat(), "input": os.path.basename(str(input_path)),
        "output": os.path.abspath(str(output_path)), "rows_read": int(len(raw)), "vehicles_processed": int(len(df)),
        "overdue": int((df["Service_Status"] == "Overdue").sum()), "critical": int((df["Maintenance_Priority"] == "Critical").sum()),
        "customers_to_notify": int((df["Notify_Customer"] == "Yes").sum()), "anomalies": int((df["Anomaly_Flag"] == "Yes").sum()),
        "data_issues": int((df["Data_Quality_Flag"] != "OK").sum()),
    }
    return json.dumps(summary)


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    when = None
    if "--date" in argv:
        k = argv.index("--date")
        try:
            when = argv[k + 1]
            datetime.strptime(when, "%Y-%m-%d")
        except (IndexError, ValueError):
            print(json.dumps({"status": "FAILED", "error": "--date must look like 2026-10-11"}))
            return 2
        del argv[k:k + 2]
    # named form:  --input raw_fleet_data.xlsx --output fleet_processed_report.xlsx
    named = {}
    for flag in ("--input", "--output"):
        if flag in argv:
            k = argv.index(flag)
            if k + 1 >= len(argv):
                print(json.dumps({"status": "FAILED", "error": "%s needs a file name" % flag}))
                return 2
            named[flag] = argv[k + 1]
            del argv[k:k + 2]
    if named:
        argv = [named.get("--input"), named.get("--output")] + argv
    if len(argv) != 2 or None in argv:
        print(json.dumps({"status": "FAILED", "error": "usage: python fleet_engine.py --input <input.xlsx> --output <output.xlsx> [--date YYYY-MM-DD]   (or positional: <input.xlsx> <output.xlsx>)"}))
        return 2
    try:
        print(process_fleet(argv[0], argv[1], when))
        return 0
    except FleetEngineError as exc:
        print(json.dumps({"status": "FAILED", "error_type": "InputError", "error": str(exc)}))
        sys.stderr.write("INPUT ERROR: %s\n" % exc)
        return 2
    except PermissionError as exc:
        print(json.dumps({"status": "FAILED", "error_type": "FileLocked", "error": "Cannot write the output file - is it open in Excel? (%s)" % exc}))
        return 2
    except Exception as exc:
        print(json.dumps({"status": "FAILED", "error_type": type(exc).__name__, "error": str(exc)}))
        sys.stderr.write("UNEXPECTED ERROR: %s\n" % exc)
        return 1


if __name__ == "__main__":
    sys.exit(main())
