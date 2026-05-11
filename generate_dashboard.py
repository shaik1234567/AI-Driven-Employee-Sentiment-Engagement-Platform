import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import datetime, timedelta

def create_dashboard():
    wb = openpyxl.Workbook()

    # Define tabs
    tabs = {
        "Dashboard": [],
        "India Database": [
            "Employee ID", "Name", "Department", "Designation", "Reporting Manager",
            "Skillset", "DOJ", "Employment Status", "LWD"
        ],
        "US Database": [
            "Employee ID", "Name", "Department", "Designation", "Reporting Manager",
            "Current Allocation (%)", "CTC", "Skillset", "DOJ", "Employment Status", "LWD"
        ],
        "RM Data": [
            "Employee ID", "Name", "Jan", "Feb", "Mar", "Apr", "May", "Jun",
            "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"
        ],
        "Finance": [
            "Employee ID", "Name", "Annual CTC (INR)", "Monthly CTC (INR)",
            "Annual CTC (USD)", "Monthly CTC (USD)"
        ],
        "Productivity": [
            "Employee ID", "Name", "Month", "Productivity Avg (%)"
        ],
        "Risk Report": [
            "Employee ID", "Name", "Department", "Risk Level", "HR Comments", "Mitigation Plan"
        ],
        "Offboarded Resources": [
            "Employee ID", "Name", "Department", "Designation", "DOJ", "LWD", "Reason"
        ]
    }

    if "Sheet" in wb.sheetnames: del wb["Sheet"]

    header_fill = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    center_align = Alignment(horizontal="center", vertical="center")

    for sheet_name, headers in tabs.items():
        ws = wb.create_sheet(sheet_name)
        if headers:
            ws.append(headers)
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center_align
            for i, _ in enumerate(headers, 1):
                ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 20

    # Populate Sample Data based on user dataset
    india_ws = wb["India Database"]
    india_data = [
        ["IN1000", "Priya Martin", "HR", "Talent Acquisition", "Arjun Joshi", "Recruitment", "2023-03-17", "Confirmed", "N/A"],
        ["IN1001", "Gaurav Garcia", "Finance", "Finance Analyst", "Melissa Harris", "Excel", "2025-05-15", "Confirmed", "N/A"],
        ["IN1018", "Reema Gupta", "Legal", "Legal Manager", "Divya Shah", "Compliance", "2025-05-01", "Under Probation", "N/A"],
        ["IN1020", "Akash Thompson", "Product", "Intern", "Priya Menon", "Agile", "2023-07-16", "Intern", "2025-06-15"],
    ]
    for row in india_data: india_ws.append(row)

    us_ws = wb["US Database"]
    us_data = [
        ["US1000", "James Wilson", "Engineering", "Tech Lead", "Sarah Connor", 100, 160000, "Node", "2023-01-10", "Confirmed", "N/A"],
        ["US1003", "Sarah Walker", "Product", "Associate", "Priya Menon", 80, 80000, "Agile", "2024-11-20", "Under Probation", "N/A"],
    ]
    for row in us_data: us_ws.append(row)

    # Finance tab - using ID column as key
    fin_ws = wb["Finance"]
    fin_ws.append(["IN1000", "Priya Martin", 1200000, 100000, 14400, 1200])
    fin_ws.append(["IN1001", "Gaurav Garcia", 1800000, 150000, 21600, 1800])
    fin_ws.append(["US1000", "James Wilson", 13280000, 1106666, 160000, 13333])

    risk_ws = wb["Risk Report"]
    risk_ws.append(["IN1001", "Gaurav", "Finance", "High", "Burnout", "Approved"])

    off_ws = wb["Offboarded Resources"]
    off_ws.append(["IN099", "Ex-E", "HR", "Dev", "2023-01-01", "2025-04-15", "Personal"])

    # --- Dashboard ---
    dash_ws = wb["Dashboard"]
    dash_ws.sheet_view.showGridLines = False
    accent_color = "4472C4"

    # 1. Title
    dash_ws.merge_cells('B2:M3')
    dash_ws['B2'] = "GLOBAL HR PERFORMANCE DASHBOARD"
    dash_ws['B2'].font = Font(size=22, bold=True, color="FFFFFF")
    dash_ws['B2'].fill = PatternFill(start_color=accent_color, end_color=accent_color, fill_type="solid")
    dash_ws['B2'].alignment = Alignment(horizontal="center", vertical="center")

    # 2. Key Metrics
    dash_ws['B5'] = "EXECUTIVE SUMMARY"
    dash_ws['B5'].font = Font(size=14, bold=True, color=accent_color)

    q_start = "DATE(YEAR(TODAY()), FLOOR(MONTH(TODAY())-1, 3)+1, 1)"
    q_end = "DATE(YEAR(TODAY()), FLOOR(MONTH(TODAY())-1, 3)+4, 1)-1"

    metrics = [
        ("HEADCOUNT", "=COUNTA('India Database'!A:A)+COUNTA('US Database'!A:A)-2"),
        ("AVG PRODUCTIVITY (%)", "=IFERROR(AVERAGE(Productivity!D:D), \"N/A\")"),
        ("MONTHLY CTC (USD)", "=SUM(Finance!F:F)"),
        ("ATTRITION RATE (%)", f"=IFERROR(COUNTIFS('Offboarded Resources'!F:F,\">=\"&{q_start},'Offboarded Resources'!F:F,\"<=\"&{q_end})/(B7)*100, 0)")
    ]
    for i, (l, f) in enumerate(metrics):
        c = ['B', 'E', 'H', 'K'][i]
        dash_ws[f'{c}6'], dash_ws[f'{c}7'] = l, f
        dash_ws[f'{c}6'].font = Font(bold=True)
        dash_ws[f'{c}7'].font = Font(size=16, bold=True)
        dash_ws[f'{c}7'].number_format = '0.0'

    # 3. Regional Breakdown - Improved SUMIF logic
    dash_ws['B9'] = "REGION-WISE DETAILS"
    dash_ws['B9'].font = Font(size=12, bold=True)
    dash_ws['B10'], dash_ws['D10'], dash_ws['F10'] = "Region", "Headcount", "Monthly CTC (Local/USD)"
    dash_ws['B11'], dash_ws['B12'] = "India", "USA"
    dash_ws['D11'] = "=COUNTA('India Database'!A:A)-1"
    dash_ws['D12'] = "=COUNTA('US Database'!A:A)-1"
    # Using Finance ID column (A) to filter
    dash_ws['F11'] = "=SUMIF(Finance!A:A,\"IN*\",Finance!D:D)"
    dash_ws['F12'] = "=SUMIF(Finance!A:A,\"US*\",Finance!F:F)"

    # 4. HR ALERTS
    dash_ws['B15'] = "HR ACTION ALERTS"
    dash_ws['B15'].font = Font(size=14, bold=True, color="CC0000")
    dash_ws['B16'] = "Intern LWD (45d):"
    dash_ws['D16'] = "=COUNTIFS('India Database'!H:H,\"Intern\",'India Database'!I:I,\">=\"&TODAY(),'India Database'!I:I,\"<=\"&TODAY()+45) + COUNTIFS('US Database'!J:J,\"Intern\",'US Database'!K:K,\">=\"&TODAY(),'US Database'!K:K,\"<=\"&TODAY()+45)"
    dash_ws['G16'] = "Probation Due (30d):"
    dash_ws['I16'] = "=COUNTIFS('India Database'!H:H,\"Under Probation\",'India Database'!G:G,\">=\"&TODAY()-180,'India Database'!G:G,\"<=\"&TODAY()-150) + COUNTIFS('US Database'!J:J,\"Under Probation\",'US Database'!I:I,\">=\"&TODAY()-180,'US Database'!I:I,\"<=\"&TODAY()-150)"

    # 5. EXPANDABLE HIERARCHY (Linked to DB)
    dash_ws['B20'] = "REPORTING HIERARCHY SUMMARY"
    dash_ws['B20'].font = Font(size=14, bold=True, color=accent_color)
    managers = ["Sarah Connor", "Arjun Joshi", "William Nair", "Melissa Harris", "Priya Menon"]
    for i, m in enumerate(managers):
        r = 21 + i
        dash_ws[f'B{r}'], dash_ws[f'D{r}'] = m, f"=COUNTIF('India Database'!E:E, B{r}) + COUNTIF('US Database'!E:E, B{r})"
        dash_ws.row_dimensions[r].outline_level = 1
        dash_ws.row_dimensions[r].hidden = True

    # 6. RISK MONITORING (Dynamic)
    dash_ws['B28'] = "LIVE RISK MONITORING"
    dash_ws['B28'].font = Font(size=14, bold=True, color=accent_color)
    for i in range(1, 21):
        r = 29 + i
        dash_ws[f'B{r}'] = f"=IF('Risk Report'!B{i+1}<>\"\", 'Risk Report'!B{i+1}, \"\")"
        dash_ws[f'F{r}'] = f"=IF('Risk Report'!B{i+1}<>\"\", 'Risk Report'!D{i+1}, \"\")"
        dash_ws[f'I{r}'] = f"=IF('Risk Report'!B{i+1}<>\"\", 'Risk Report'!F{i+1}, \"\")"

    wb.save("HR_Automation_Dashboard.xlsx")
    print("Final Automated HR Dashboard generated.")

if __name__ == "__main__":
    create_dashboard()
