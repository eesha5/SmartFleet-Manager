# FleetIQ

### Autonomous Vehicle Fleet Expense, Maintenance & Customer Service Management System

FleetIQ is an integrated fleet management solution designed to simplify vehicle expense tracking, monitor maintenance requirements, identify operational anomalies, and streamline customer communication through automation.

By combining Python-based data analytics, Excel data management, UiPath robotic process automation (RPA), and an interactive web dashboard, FleetIQ provides a structured approach to monitoring fleet operations and managing maintenance workflows.

## Key Features

- **Fleet Data Management:** Organizes vehicle information, operational records, expenses, and customer details.
- **Expense Analytics:** Calculates cost per kilometre and evaluates vehicle operating efficiency.
- **Maintenance Monitoring:** Tracks service schedules, identifies overdue vehicles, and prioritizes upcoming maintenance.
- **Anomaly Detection:** Identifies unusual operational and expense patterns for further inspection.
- **Automated Customer Communication:** Generates and dispatches maintenance reminder emails using UiPath.
- **Interactive Dashboard:** Displays fleet KPIs, maintenance status, anomalies, data quality insights, and vehicle-level information.
- **Data Export:** Supports exporting dashboard records for further analysis.

## System Architecture

FleetIQ consists of three integrated processing components and an interactive dashboard.

### 1. Data Preparation — Excel

The data preparation component manages the input fleet dataset and establishes a structured data contract for downstream processing.

Key components:
- Mock fleet data generation
- Raw fleet data workbook
- Data dictionary and data contract
- Output workbook design
- Customer email templates

### 2. Analytics Engine — Python

The Python analytics engine processes fleet records using Pandas and OpenPyXL.

It performs:
- Data validation and preprocessing
- Expense and cost-per-kilometre calculations
- Vehicle efficiency analysis
- Maintenance due-date calculations
- Service status and priority classification
- Operational anomaly detection
- Processed report generation

### 3. Automated Dispatch — UiPath

The UiPath workflow handles customer maintenance reminders using the processed fleet information.

The automation:
- Reads eligible vehicle records
- Applies reminder eligibility conditions
- Generates personalized email content
- Dispatches maintenance reminders
- Records dispatch outcomes and skipped records

Google Sheets is used as the hand-off between the Python analytics engine and UiPath Studio Web.

### 4. Interactive Dashboard — HTML, CSS & JavaScript

The dashboard provides a visual interface for monitoring fleet operations.

It includes:
- Fleet overview and KPI cards
- Expense and efficiency visualizations
- Maintenance status monitoring
- Anomaly reporting
- Data quality indicators
- Searchable and sortable vehicle records
- CSV export functionality
- Customer reminder interface

## Technology Stack

| Layer | Technologies | Role in FleetIQ |
| :--- | :--- | :--- |
| **Data Preparation & Storage** | Microsoft Excel (`.xlsx`), CSV | Manages raw fleet datasets, data dictionaries, output workbook templates, and structured exports. |
| **Analytics Engine** | Python, Pandas, OpenPyXL | Performs data validation, cost-per-kilometre and efficiency calculations, maintenance prioritization, anomaly detection, and workbook generation. |
| **Data Hand-off & Integration** | Google Sheets | Bridges processed analytics output from Python into the cloud automation pipeline. |
| **Robotic Process Automation (RPA)** | UiPath, UiPath Studio Web | Evaluates reminder eligibility, populates customer email templates, dispatches maintenance notifications, and logs delivery outcomes. |
| **Frontend Dashboard** | HTML5, CSS3, JavaScript | Powers the interactive web interface with KPI cards, visualizations, data quality indicators, searchable/sortable tables, and CSV export. |

## Contributors 

1. Eesha
2. Arnav (R1zE)
3. Kaustubh 
