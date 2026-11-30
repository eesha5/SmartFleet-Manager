"""
process_fleet_data.py  -  hand-over name for the analytics engine.

All logic lives in fleet_engine.py (one place for rules and thresholds). This file only lets the team call it by the
agreed name:

    python process_fleet_data.py --input raw_fleet_data.xlsx --output fleet_processed_report.xlsx [--date YYYY-MM-DD]

and gives UiPath / other scripts the same entry point:  from process_fleet_data import process_fleet
"""
import sys

from fleet_engine import process_fleet, main   # noqa: F401  (re-exported)

if __name__ == "__main__":
    sys.exit(main())
