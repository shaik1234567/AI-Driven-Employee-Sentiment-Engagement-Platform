import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import datetime, timedelta

def create_dashboard():
    wb = openpyxl.Workbook()

    # Define tabs and headers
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

    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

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

    # --- Sample Data ---
    today = datetime(2025, 5, 11)

    # India
    india_ws = wb["India Database"]
    india_data = [
        ["IN001", "Amit Sharma", "Engineering", "Software Engineer", "Rajesh Kumar", "Python, AWS", "2024-01-15", "Confirmed", ""],
        ["IN002", "Priya Singh", "Product", "Product Manager", "Sanjay Shah", "Agile, Jira", "2024-04-10", "Under Probation", ""],
        ["IN003", "Rohan Das", "Engineering", "Intern", "Amit Sharma", "React, JS", "2025-02-01", "Intern", (today + timedelta(days=20)).strftime("%Y-%m-%d")],
        ["IN004", "Sneha Gupta", "HR", "HR Associate", "Megha Kapoor", "Recruitment", (today - timedelta(days=70)).strftime("%Y-%m-%d"), "Under Probation", ""],
    ]
    for row in india_data: india_ws.append(row)

    # US
    us_ws = wb["US Database"]
    us_data = [
        ["US001", "John Doe", "Sales", "Sales Director", "Sarah Connor", 100, 150000, "B2B Sales", "2023-05-20", "Confirmed", ""],
        ["US002", "Jane Smith", "Engineering", "Data Scientist", "Rajesh Kumar", 80, 130000, "ML, Python", "2024-11-01", "Under Probation", ""],
        ["US003", "Alice Brown", "Design", "UI/UX Intern", "John Doe", 100, 40000, "Figma, Sketch", "2025-03-01", "Intern", (today + timedelta(days=40)).strftime("%Y-%m-%d")],
    ]
    for row in us_data: us_ws.append(row)

    # Offboarded
    off_ws = wb["Offboarded Resources"]
    off_data = [
        ["IN099", "Old Employee", "Engineering", "Dev", "2023-01-01", "2025-04-15", "Better Opportunity"],
        ["US088", "Former Sale", "Sales", "Lead", "2022-06-01", "2025-05-01", "Personal"],
    ]
    for row in off_data: off_ws.append(row)

    # Finance
    fin_ws = wb["Finance"]
    fin_data = [
        ["IN001", "Amit Sharma", 1800000, 150000, 21500, 1790],
        ["IN002", "Priya Singh", 2400000, 200000, 28500, 2375],
        ["US001", "John Doe", 12600000, 1050000, 150000, 12500],
    ]
    for row in fin_data: fin_ws.append(row)

    # Productivity
    prod_ws = wb["Productivity"]
    for row in [["IN001", "Amit", "May", 95], ["IN002", "Priya", "May", 88], ["US001", "John", "May", 92]]:
        prod_ws.append(row)

    # RM Data (Allocation)
    rm_ws = wb["RM Data"]
    for i in range(1, 4):
        rm_ws.append([f"IN00{i}", f"Emp {i}"] + [100]*12)

    # --- Dashboard Design ---
    dash_ws = wb["Dashboard"]
    dash_ws.sheet_view.showGridLines = False
    accent_color = "4472C4"

    # 1. Title
    dash_ws.merge_cells('B2:M3')
    dash_ws['B2'] = "GLOBAL HR PERFORMANCE DASHBOARD"
    dash_ws['B2'].font = Font(size=22, bold=True, color="FFFFFF")
    dash_ws['B2'].fill = PatternFill(start_color=accent_color, end_color=accent_color, fill_type="solid")
    dash_ws['B2'].alignment = Alignment(horizontal="center", vertical="center")

    # 2. Executive Metrics
    dash_ws['B5'] = "EXECUTIVE SUMMARY"
    dash_ws['B5'].font = Font(size=14, bold=True, color=accent_color)

    # Dynamic Attrition: Uses current quarter based on MONTH(TODAY())
    # Q1: 1,2,3; Q2: 4,5,6; Q3: 7,8,9; Q4: 10,11,12
    # Simple logic: Quarter = ROUNDUP(MONTH/3, 0)
    # We'll use a slightly more robust formula for the current quarter.
    q_start = "DATE(YEAR(TODAY()), ROUNDUP(MONTH(TODAY())/3,0)*3-2, 1)"
    q_end = "DATE(YEAR(TODAY()), ROUNDUP(MONTH(TODAY())/3,0)*3, 31)" # Approximation for 31st

    metrics = [
        ("HEADCOUNT", "=COUNTA('India Database'!A:A)+COUNTA('US Database'!A:A)-2"),
        ("AVG PRODUCTIVITY (%)", "=AVERAGE(Productivity!D:D)"),
        ("MONTHLY CTC (USD)", "=SUM(Finance!F:F)"),
        ("ATTRITION RATE (%)", f"=IFERROR(COUNTIFS('Offboarded Resources'!F:F,\">=\"&{q_start},'Offboarded Resources'!F:F,\"<=\"&{q_end})/(B7)*100, 0)")
    ]

    cols = ['B', 'E', 'H', 'K']
    for i, (label, formula) in enumerate(metrics):
        c = cols[i]
        dash_ws[f'{c}6'] = label
        dash_ws[f'{c}6'].font = Font(bold=True)
        dash_ws[f'{c}7'] = formula
        dash_ws[f'{c}7'].font = Font(size=16, bold=True)
        dash_ws[f'{c}7'].number_format = '#,##0.0'

    # 3. Geo-wise Allocation & CTC Breakdown
    dash_ws['B9'] = "GEOGRAPHY & FINANCE BREAKDOWN"
    dash_ws['B9'].font = Font(size=12, bold=True)

    geo_data = [
        ("India", "=COUNTA('India Database'!A:A)-1", "=SUM(Finance!D:D)"),
        ("USA", "=COUNTA('US Database'!A:A)-1", "=SUM(Finance!F:F)*83") # Approx conversion back to INR for comparison or show USD
    ]
    dash_ws['B10'], dash_ws['D10'], dash_ws['F10'] = "Region", "Headcount", "Total Monthly CTC"
    for i, (reg, hc, ctc) in enumerate(geo_data):
        dash_ws[f'B{11+i}'], dash_ws[f'D{11+i}'], dash_ws[f'F{11+i}'] = reg, hc, ctc

    # 4. HR ALERTS
    dash_ws['B14'] = "CRITICAL HR ALERTS"
    dash_ws['B14'].font = Font(size=14, bold=True, color="CC0000")
    dash_ws['B15'] = "Intern LWD (45d):"
    dash_ws['C15'] = "=COUNTIFS('India Database'!H:H,\"Intern\",'India Database'!I:I,\"<=\"&TODAY()+45) + COUNTIFS('US Database'!J:J,\"Intern\",'US Database'!K:K,\"<=\"&TODAY()+45)"
    dash_ws['F15'] = "Probation Due (30d):"
    dash_ws['G15'] = "=COUNTIFS('India Database'!H:H,\"Under Probation\",'India Database'!G:G,\"<=\"&TODAY()-60)"

    # 5. EXPANDABLE ORG HIERARCHY
    dash_ws['B18'] = "REPORTING HIERARCHY (Expand to see teams)"
    dash_ws['B18'].font = Font(size=14, bold=True, color=accent_color)

    hierarchy = [
        (0, "CEO: Sarah Connor"),
        (1, "VP Engineering: Rajesh Kumar"),
        (2, "Amit Sharma"), (2, "Jane Smith"),
        (1, "VP Product: Sanjay Shah"),
        (2, "Priya Singh"),
        (1, "Sales Director: John Doe"),
        (2, "Alice Brown")
    ]
    for i, (lvl, name) in enumerate(hierarchy):
        row = 19 + i
        dash_ws[f'B{row}'] = name
        dash_ws[f'B{row}'].alignment = Alignment(indent=lvl*2)
        if lvl > 0:
            dash_ws.row_dimensions[row].outline_level = lvl
            dash_ws.row_dimensions[row].hidden = True

    # 6. RISK REPORT (Dynamic links)
    dash_ws['B29'] = "ACTIVE RISK REPORTS"
    dash_ws['B29'].font = Font(size=14, bold=True, color=accent_color)
    for i in range(1, 6):
        r = 30 + i
        dash_ws[f'B{r}'] = f"=IF('Risk Report'!B{i+1}<>\"\", 'Risk Report'!B{i+1} & \" (\" & 'Risk Report'!D{i+1} & \")\", \"\")"
        dash_ws[f'F{r}'] = f"='Risk Report'!F{i+1}"

    dash_ws.sheet_properties.outlinePr.summaryBelow = False
    for col in range(1, 14):
        dash_ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 15
    dash_ws.column_dimensions['B'].width = 30
    dash_ws.column_dimensions['F'].width = 30

    wb.save("HR_Automation_Dashboard.xlsx")
    print("Final Dashboard generated.")

if __name__ == "__main__":
    create_dashboard()
