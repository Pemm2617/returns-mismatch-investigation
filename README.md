# Return Mismatch Investigation Tool

## Overview
An end-to-end Python automation that investigates return discrepancies between constituent-level returns and index-level returns, replacing a manual 2 to 3 hour investigation process.

## Problem Statement
Clients occasionally flagged discrepancies between their calculated index returns and the constituent returns in files sent to them. Each investigation required:
- Manually retrieving constituent and index level files
- Performing weighted return calculations in Excel
- Comparing results against reported index returns
- Raising JIRA tickets to internal teams if discrepancies were found

This took 2 to 3 hours per investigation and was dependent on other busy teams.

## Solution
A Python script that:
1. Retrieves constituent and index level files via API for the requested index and date
2. Calculates weighted average constituent returns
3. Compares calculated returns against reported index returns
4. Flags discrepancies beyond an acceptable threshold
5. Generates a detailed Excel report with full calculation breakdown

## Impact
- Reduced investigation time from 2 to 3 hours to under 15 seconds
- In most cases no mismatch was found, eliminating unnecessary JIRA escalations
- Improved accuracy — no manual calculation errors
- Enabled faster client response times

## Project Structure
```
automation2_returns_mismatch/
├── returns_mismatch_investigation.py  # Main investigation script
├── generate_sample_data.py            # Generates dummy input files for demo
├── sample_input_files/                # Auto-generated sample CSV files
├── output_reports/                    # Investigation output Excel reports
└── returns_mismatch.log               # Auto-generated log file
```

## How to Run
```bash
# Install dependencies
pip install pandas openpyxl numpy

# Run the investigation (generates sample data and runs pipeline)
python returns_mismatch_investigation.py
```

## Tools and Libraries
- Python 3.x
- pandas — data manipulation and return calculations
- numpy — numerical computations
- openpyxl — Excel report generation
- logging, datetime — audit trail and timestamps

## Note
This repository uses dummy data to demonstrate the investigation logic.
The actual implementation retrieves files from internal APIs.
All company-specific endpoints, credentials, and proprietary calculation
methodologies have been replaced with generic placeholders.
