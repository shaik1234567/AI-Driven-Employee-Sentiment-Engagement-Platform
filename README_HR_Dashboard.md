# HR Automation Dashboard

This project provides a fully automated, Excel-based HR Dashboard designed to consolidate employee data from India and US geographies. It offers real-time insights, automated HR alerts, and dynamic reporting hierarchies.

## Features

- **Global Employee Databases**: Consolidated tabs for India and US employees with detailed metadata.
- **Executive Dashboard**: A central high-level view of headcount, quarterly attrition, and total risks.
- **Automated Alerts**:
  - **Intern LWD Alert**: Automatically flags interns whose Last Working Day is within the next 45 days.
  - **Probation Alert**: Flags employees whose 180-day probation confirmation is due within the next 30 days.
- **Dynamic Org Hierarchy**: An expandable summary (using Excel's Outlining feature) reflecting the reporting counts for key managers.
- **Live Risk Monitoring**: A real-time summary section on the dashboard that reflects updates made in the Risk tab.
- **Financial & Productivity Summaries**: Summarized views of monthly CTC (USD) and average productivity.

## Prerequisites

To run the generator script, you need:

1. **Python 3.7+**
2. **openpyxl library** (for Excel workbook generation)

## Installation & Usage

### 1. Install Dependencies
```bash
pip install openpyxl
```

### 2. Generate the Dashboard
Run the provided Python script to build the workbook from the complete dataset:
```bash
python generate_dashboard.py
```

### 3. Access the File
Open `HR_Automation_Dashboard.xlsx` in Microsoft Excel.

## Workbook Details

- **Dashboard**: The primary interface with executive metrics and critical alerts.
- **India/US Databases**: Source of truth for all active employees.
- **RM Data / Finance / Productivity**: Live data tabs that feed the dashboard summaries.
- **Risk Report**: Maintained by HR; reflected instantly on the main dashboard.
- **Offboarded Resources**: Exit records used for automatic quarterly attrition calculation.

## Automation Logic
The dashboard is built entirely with Excel formulas (`COUNTIFS`, `SUMIFS`, `IFERROR`, etc.) and dynamic date functions (`TODAY`, `DATE`, `YEAR`). This ensures that as soon as data is added or modified in the database tabs, the Dashboard reflects those changes without any manual intervention.
