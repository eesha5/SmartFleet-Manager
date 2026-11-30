# Data Contract: `raw_fleet_data.xlsx` (Part 3: Data & Excel lead)

This file is the agreement between the three parts of the project.
If a column name or rule changes, tell the Python engine owner and the UiPath owner first.

## 1. File and sheet

| Item | Value |
|---|---|
| File name | `raw_fleet_data.xlsx` |
| Sheet read by the engine | `FleetData` (exact spelling) |
| Extra sheets | `Data_Dictionary`, `Seeded_Cases` are for humans; the engine ignores them |
| Header row | Row 1, exactly the column names below (case and underscores must match) |
| Data rows | Row 2 downwards. One row = one vehicle for one reporting period |
| Currency | INR (Indian rupees) |

## 2. Columns

| # | Column | Type | Required | Format / allowed values | Example |
|---|---|---|---|---|---|
| 1 | `Vehicle_ID` | text | yes | Unique. Two capital letters, a dash, three digits | `EV-003`, `PT-012` |
| 2 | `Vehicle_Type` | text | yes | `EV`, `Petrol`, `Diesel` or `Hybrid` | `Diesel` |
| 3 | `Customer_Name` | text | yes | 1 to 80 characters | `Orbit Logistics` |
| 4 | `Customer_Email` | text | yes (see rules) | `name@domain.tld`, single `@`, no spaces | `fleet@orbit.example` |
| 5 | `Distance_KM` | number | yes | 0 to 100 000, kilometres in the period | `3973.4` |
| 6 | `Consumption_Units` | number | yes | 0 or more. **kWh for EV, litres for Petrol / Diesel / Hybrid** | `424.41` |
| 7 | `Operating_Expense` | number (INR) | yes | 0 or more, total cost in the same period | `43903.70` |
| 8 | `Last_Service_Date` | date | yes | `YYYY-MM-DD`, not in the future | `2026-04-20` |
| 9 | `Next_Service_Date` | date | yes | `YYYY-MM-DD`, after `Last_Service_Date` | `2026-10-17` |

Prefix convention: `EV-` electric, `PT-` petrol, `DS-` diesel, `HY-` hybrid.

## 3. Validation rules

The workbook has Excel data validation on the first 200 rows (drop-down for `Vehicle_Type`, numbers at least 0,
dates must be real dates, e-mail must contain one `@`). The engine re-checks everything, because data can also arrive from other sources.

| Rule | Engine behaviour when violated |
|---|---|
| `Vehicle_ID` missing | Row dropped, listed in the `Data_Quality` sheet |
| `Vehicle_ID` duplicated | First row kept, later rows dropped and listed |
| `Vehicle_Type` not one of the four (synonyms such as "electric" or "gasoline" are mapped) | Kept as `Unknown`; efficiency not computed |
| `Customer_Email` blank or malformed | Vehicle analysed normally, `Email_Valid = No`, `Notify_Customer = No` |
| `Distance_KM`, `Consumption_Units`, `Operating_Expense` text, blank or negative | Treated as missing (blank result) and listed |
| `Distance_KM` = 0 | Allowed but listed; cost per km and efficiency are left blank (no division by zero) |
| `Distance_KM` above 100 000 | Treated as missing and listed |
| Dates blank or not real dates | `Next_Service_Date` missing gives `Service_Status = Unknown`, `Maintenance_Priority = Review` |
| `Next_Service_Date` not after `Last_Service_Date` | Kept and listed for review |

Realistic ranges used in the mock data:

| Type | Consumption | Efficiency (km per unit) | Cost per km (INR) |
|---|---|---|---|
| EV | 15 to 22 kWh/100 km | 4.5 to 6.7 km/kWh | 4.5 to 7.5 |
| Petrol | 8 to 12 L/100 km | 8.3 to 12.5 km/L | 9 to 13 |
| Diesel | 6 to 10 L/100 km | 10 to 16.7 km/L | 8 to 11.5 |
| Hybrid | 6 to 8 L/100 km | 12.5 to 16.7 km/L | 7 to 10 |

## 4. Mock dataset: what is seeded (50 rows, as-of date = the day you generate)

| Case | Count | How it appears |
|---|---|---|
| Overdue | 4 | Next service 3, 9, 20 and 45 days ago |
| Urgent (0 to 7 days) | 5 | Due in 0, 2, 4, 6 and 7 days |
| Approaching (8 to 30 days) | 6 | Due in 9, 12, 15, 21, 25 and 30 days |
| Future (31 to 180 days) | 6 | Due in 31, 55, 90, 120, 150 and 180 days |
| Operational (more than 180 days) | 29 | Everything else |
| Anomalous high expense | 2 | One diesel at about Rs 31/km (inside the 8-to-30-day window, to show escalation), one petrol at about Rs 42/km |
| Data anomaly | 1 | Hybrid with `Distance_KM = 0` and an expense of Rs 12 500 |
| Extra: inefficient EV | 1 | 32 kWh/100 km = 3.1 km/kWh, below the 3.5 threshold (also in the 8-to-30-day window) |
| Extra: invalid e-mails | 2 | One malformed (`accounts@@blueleaf-rentals`), one blank. These test UiPath's invalid-recipient handling |

The `Seeded_Cases` sheet lists the exact Vehicle_ID for each case, so the team can check the engine's output against it.

Customer e-mail addresses in the mock data rotate through the three team inboxes, so test e-mails land with the team.

## 5. Generating the data

```
pip install pandas numpy openpyxl
python generate_mock_data.py --today 2026-10-11     # or no argument for today's date
```
Generate and run the engine on the same day, or pass the same date to the engine with `--date`.
The service dates are built relative to the as-of date, so the seeded counts only hold for that date.

## 6. Hand-off to the other parts

| To | What they need from this part |
|---|---|
| Python engine | `raw_fleet_data.xlsx` with the `FleetData` sheet exactly as above |
| UiPath | `email_template.html` (placeholders below) and the knowledge that the engine, not UiPath, decides who should be notified |

Template placeholders (UiPath replaces each with `String.Replace`):

| Placeholder | Source column in `fleet_processed_report.xlsx` | Required by the brief |
|---|---|---|
| `{{CustomerName}}` | `Customer_Name` | yes |
| `{{VehicleID}}` | `Vehicle_ID` | yes |
| `{{VehicleType}}` | `Vehicle_Type` | yes |
| `{{ServiceStatus}}` | `Service_Status` | yes |
| `{{NextServiceDate}}` | `Next_Service_Date_Text` (text such as `17 Oct 2026`) | yes |
| `{{RecommendedAction}}` | `Recommended_Action` | yes |
| `{{StatusColor}}` | `Status_Color` (hex, drives the badge colour) | extra, needed for the red / amber / blue badges |
| `{{DaysMessage}}` | `Days_Message` (for example `9 days overdue`) | extra |

The two extra placeholders keep the template to one file for all statuses. Without `{{StatusColor}}` every badge would be the same colour.
