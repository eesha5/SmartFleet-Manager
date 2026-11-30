"""
reference_dispatch_simulator.py  -  a PYTHON stand-in for the UiPath bot (Part 1 helper)

It does, step by step, exactly what the Main.xaml workflow should do, so that:
  * the team can check the three parts fit together before the UiPath project is finished
  * the UiPath developer has "expected results" to compare the bot against
    (same rows filtered, same e-mails rendered, same skips, same executive summary)

It sends NOTHING. It writes the rendered e-mails as .html files and a dispatch log.

    python reference_dispatch_simulator.py <fleet_processed_report.xlsx> <email_template.html> [out_folder]
"""
import html
import re
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

NOTIFY = ["Overdue", "Due This Week", "1 Month Reminder", "6 Month Reminder"]      # same list as the Filter Data Table step
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[A-Za-z]{2,}$")


def render(template: str, row) -> str:
    """Same replacements the UiPath Assign activity makes. Values are HTML-encoded (customer names can contain & or <)."""
    pairs = {
        "{{CustomerName}}": row["Customer_Name"], "{{VehicleID}}": row["Vehicle_ID"], "{{VehicleType}}": row["Vehicle_Type"],
        "{{ServiceStatus}}": row["Service_Status"], "{{NextServiceDate}}": row["Next_Service_Date_Text"],
        "{{RecommendedAction}}": row["Recommended_Action"], "{{StatusColor}}": row["Status_Color"], "{{DaysMessage}}": row["Days_Message"],
    }
    out = template
    for key, val in pairs.items():
        out = out.replace(key, html.escape(str(val)))
    return out


def main(report, template_path, out_dir):
    out = Path(out_dir)
    (out / "emails").mkdir(parents=True, exist_ok=True)
    template = Path(template_path).read_text(encoding="utf-8")
    leftover = [p for p in ("{{CustomerName}}", "{{VehicleID}}", "{{VehicleType}}", "{{ServiceStatus}}", "{{NextServiceDate}}",
                            "{{RecommendedAction}}") if p not in template]
    if leftover:
        raise SystemExit("Template is missing placeholders: %s" % leftover)

    fleet = pd.read_excel(report, sheet_name="Fleet_Overview")                   # Read Range Workbook
    kpi = pd.read_excel(report, sheet_name="Executive_KPIs")
    todo = fleet[fleet["Service_Status"].isin(NOTIFY)]                           # Filter Data Table
    log = []
    for _, r in todo.iterrows():                                                 # For Each Row in Data Table
        email = r["Customer_Email"] if isinstance(r["Customer_Email"], str) else ""
        base = {"Vehicle_ID": r["Vehicle_ID"], "Customer_Email": email, "Service_Status": r["Service_Status"],
                "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
        if not EMAIL_RE.match(email) or "@@" in email:                           # validation step before sending
            log.append({**base, "Result": "SKIPPED", "Detail": "Invalid or missing recipient e-mail"})
            continue
        body = render(template, r)
        (out / "emails" / ("%s_%s.html" % (r["Vehicle_ID"], r["Service_Status"].replace(" ", ""))) ).write_text(body, encoding="utf-8")
        log.append({**base, "Result": "SENT (simulated)", "Detail": r["Days_Message"]})

    logdf = pd.DataFrame(log)
    logdf.to_excel(out / "Email_Dispatch_Log.xlsx", index=False)

    k = {(a, b): c for a, b, c in zip(kpi["Section"], kpi["Metric"], kpi["Value"])}
    summary = [
        "Fleet status summary - %s" % k[("Overview", "Report Date")],
        "Total vehicles: %s | Critical/Overdue: %s | High priority: %s | Anomalies: %s | Data issues: %s"
        % (k[("Overview", "Total Vehicles")], k[("Overview", "Critical / Overdue Count")], k[("Overview", "High Priority Count")],
           k[("Overview", "Anomaly Count")], k[("Overview", "Vehicles With Data Issues")]),
        "Customer notifications: %d sent, %d skipped" % ((logdf["Result"].str.startswith("SENT")).sum(), (logdf["Result"] == "SKIPPED").sum()),
    ]
    (out / "Executive_Email_Body.txt").write_text("\n".join(summary), encoding="utf-8")
    print("\n".join(summary))
    print("Rows matching the filter:", len(todo), "| e-mails rendered:", int(logdf["Result"].str.startswith("SENT").sum()))
    print("Skipped:", logdf[logdf["Result"] == "SKIPPED"][["Vehicle_ID", "Customer_Email", "Detail"]].to_dict("records"))
    return logdf


if __name__ == "__main__":
    if len(sys.argv) < 3:
        raise SystemExit(__doc__)
    main(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else "simulator_output")
