# Output workbook design: `fleet_processed_report.xlsx` (Part 3: Data & Excel lead)

The Python engine writes this workbook. This document is the layout agreement, so the UiPath bot knows exactly
what to read. The engine in `02_Analytics_Python/fleet_engine.py` already produces this design.

## Sheet 1: `Fleet_Overview` (one row per vehicle)

Header in row 1 (dark blue, white bold text), data from row 2, first column and header row frozen, filter on all columns.
Columns, in order:

| Group | Columns | Notes |
|---|---|---|
| Raw (copied from input) | `Vehicle_ID`, `Vehicle_Type`, `Customer_Name`, `Customer_Email`, `Distance_KM`, `Consumption_Units`, `Operating_Expense`, `Last_Service_Date`, `Next_Service_Date` | Dates are real Excel dates shown as `dd-mmm-yyyy` |
| Metrics | `Cost_Per_KM`, `Efficiency_Value`, `Efficiency_Unit`, `Consumption_Per_100km`, `Consumption_Per_100km_Unit`, `L_Per_100km`, `Efficiency_Index` | `Efficiency_Unit` is `km/kWh` for EV and `km/L` for the rest. `L_Per_100km` is filled for Petrol, Diesel and Hybrid only. `Efficiency_Index` is 100 for the typical vehicle of the same type, so EV and fuel vehicles can be compared |
| Service | `Days_Until_Service`, `Service_Status`, `Maintenance_Priority`, `Priority_Escalated` | Whole numbers and fixed text values (below) |
| Anomalies | `Cost_Anomaly`, `Cost_Anomaly_Threshold`, `Efficiency_Anomaly`, `Anomaly_Flag`, `Anomaly_Reason` | `Yes` / `No` text |
| For the e-mail bot | `Notify_Customer`, `Email_Valid`, `Next_Service_Date_Text`, `Days_Message`, `Status_Color`, `Recommended_Action` | Plain text, ready to paste into the template |
| Quality | `Data_Quality_Flag` | `OK` or a description of what was wrong |

Fixed values the bot can rely on:

| Column | Possible values |
|---|---|
| `Service_Status` | `Overdue`, `Due This Week`, `1 Month Reminder`, `6 Month Reminder`, `Operational`, `Unknown` |
| `Maintenance_Priority` | `Critical`, `High`, `Medium`, `Low`, `Normal`, `Review` |
| `Notify_Customer` | `Yes` when the status is one of the first four AND the e-mail is valid, otherwise `No` |
| `Email_Valid`, `Anomaly_Flag`, `Priority_Escalated` | `Yes` or `No` |

### Conditional formatting (applied by the engine)

| Column | Rule | Fill | Font |
|---|---|---|---|
| `Maintenance_Priority` | = `Critical` | light red `F8CBAD` | bold |
| | = `High` | light orange `FFD8A8` | bold |
| | = `Medium` | light yellow `FFF2CC` | bold |
| | = `Low` | light blue `DDEBF7` | bold |
| | = `Normal` | light green `E2EFDA` | bold |
| | = `Review` | grey `EDEDED` | bold |
| `Service_Status` | `Overdue` / `Due This Week` / `1 Month Reminder` / `6 Month Reminder` / `Operational` / `Unknown` | red / orange / yellow / blue / green / grey (same palette) | normal |
| `Anomaly_Flag`, `Cost_Anomaly`, `Efficiency_Anomaly`, `Priority_Escalated` | = `Yes` | light red | dark red bold |
| `Email_Valid` | = `No` | none | dark red bold |
| `Data_Quality_Flag` | not `OK` | light yellow | normal |
| `Cost_Per_KM` | data bar (minimum to maximum) | blue bar | normal |

Number formats: `Distance_KM` `#,##0.0`, `Consumption_Units` and `Operating_Expense` `#,##0.00`, `Cost_Per_KM` and `Efficiency_Value` `0.00`, dates `dd-mmm-yyyy`.

## Sheet 2: `Executive_KPIs` (flat table the bot can read)

Layout: one table in `A1:C(n)` with the header `Section | Metric | Value`. A flat table is deliberate: UiPath's
Read Range gives a DataTable and the bot looks up a value by `Metric`. Section colours help human readers.

| Section | Metrics (the `Metric` column) |
|---|---|
| Overview | `Report Date`, `Total Vehicles`, `Critical / Overdue Count`, `High Priority Count`, `Anomaly Count`, `Vehicles With Data Issues`, `Customers To Notify`, `Total Operating Expense (INR)` |
| Powertrain Breakdown | `EV`, `Petrol`, `Diesel`, `Hybrid` (vehicle counts) |
| Average Cost per KM (INR) | `EV`, `Petrol`, `Diesel`, `Hybrid` |
| Service Status | `Overdue`, `Due This Week`, `1 Month Reminder`, `6 Month Reminder`, `Operational`, `Unknown` |
| Maintenance Priority | `Critical`, `High`, `Medium`, `Low`, `Normal`, `Review` |
| Anomalies | `Cost anomalies`, `Efficiency anomalies`, `Priority escalated Medium -> High` |

Charts (to the right of the table, from column E): pie "Fleet by powertrain" (E2), column chart
"Average cost per km by powertrain" (E18), bar chart "Vehicles by service status" (E34).

## Sheet 3: `Data_Quality` (extra, not required by the brief)

`Vehicle_ID | Source_Row | Field | Issue | Action`. One row per problem found in the input. When the data is clean it contains one row saying so.
`Source_Row` is the Excel row number in `raw_fleet_data.xlsx`.

## Notes for the UiPath reader

* Read `Fleet_Overview` with headers = true. Numeric columns arrive as numbers, text columns as text, blank cells as empty.
* Use the `*_Text` and `Days_Message` columns for e-mail wording. Do not format the date columns yourself.
* `Executive_KPIs` values are numbers except `Report Date`, which is text.
