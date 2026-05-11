import openpyxl
import csv
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

def create_dashboard():
    wb = openpyxl.Workbook()

    files = {
        "India Employee Database": "india.csv",
        "US Employee Database": "us.csv",
        "RM Data": "rm.csv",
        "Finance": "finance.csv",
        "Productivity": "productivity.csv",
        "Risk Report": "risk.csv",
        "Offboarded Resources": "offboarded.csv"
    }

    if "Sheet" in wb.sheetnames: del wb["Sheet"]

    header_fill = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    # 1. Load Data Tabs from CSVs
    for sheet_name, csv_file in files.items():
        ws = wb.create_sheet(sheet_name)
        try:
            with open(csv_file, 'r', encoding='utf-8') as f:
                reader = csv.reader(f)
                for row in reader:
                    ws.append(row)
        except Exception as e:
            print(f"Error reading {csv_file}: {e}")

        # Format headers
        if ws.max_row >= 1:
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")
        for i in range(1, ws.max_column + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 15

    # 2. Create Dashboard
    dash = wb.create_sheet("Dashboard", 0)
    dash.sheet_view.showGridLines = False

    # Title
    dash.merge_cells('B2:M3')
    dash['B2'] = "COMPLETE HR AUTOMATION DASHBOARD"
    dash['B2'].font = Font(size=22, bold=True, color="FFFFFF")
    dash['B2'].fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    dash['B2'].alignment = Alignment(horizontal="center", vertical="center")

    # Metrics Section
    dash['B5'] = "EXECUTIVE SUMMARY"
    dash['B5'].font = Font(size=14, bold=True, color="4472C4")

    # Headcount, Attrition, Risks, Alerts
    metrics = [
        ("TOTAL HEADCOUNT", "=COUNTA('India Employee Database'!A:A)+COUNTA('US Employee Database'!A:A)-2"),
        ("QTR ATTRITION (%)", "=IFERROR(COUNTIF('Offboarded Resources'!I:I,\"Q2-2025\")/(B7)*100, 0)"),
        ("TOTAL RISKS", "=COUNTA('Risk Report'!A:A)-1"),
        ("INTERN ALERTS (45d)", "=COUNTIFS('India Employee Database'!H:H,\"Intern\",'India Employee Database'!I:I,\">=\"&TODAY(),'India Employee Database'!I:I,\"<=\"&TODAY()+45) + COUNTIFS('US Employee Database'!J:J,\"Intern\",'US Employee Database'!K:K,\">=\"&TODAY(),'US Employee Database'!K:K,\"<=\"&TODAY()+45)")
    ]
    cols = ['B', 'E', 'H', 'K']
    for i, (l, f) in enumerate(metrics):
        c = cols[i]
        dash[f'{c}6'], dash[f'{c}7'] = l, f
        dash[f'{c}6'].font = Font(bold=True)
        dash[f'{c}7'].font = Font(size=18, bold=True)
        dash[f'{c}7'].number_format = '0.0'

    # Probation Alert (30d)
    dash['B10'] = "PROBATION CONFIRMATION ALERTS (DUE 30D)"
    dash['B10'].font = Font(size=12, bold=True, color="CC0000")
    # Assuming 180 day probation: DOJ between Today-180 and Today-150
    dash['B11'] = "=COUNTIFS('India Employee Database'!H:H,\"Under Probation\",'India Employee Database'!G:G,\">=\"&TODAY()-180,'India Employee Database'!G:G,\"<=\"&TODAY()-150) + COUNTIFS('US Employee Database'!J:J,\"Under Probation\",'US Employee Database'!I:I,\">=\"&TODAY()-180,'US Employee Database'!I:I,\"<=\"&TODAY()-150)"
    dash['B11'].font = Font(size=14, bold=True)

    # Org Hierarchy Summary
    dash['B14'] = "REPORTING HIERARCHY SUMMARY"
    dash['B14'].font = Font(bold=True)
    managers = ["Arjun Joshi", "Melissa Harris", "William Nair", "Divya Shah", "Priya Menon", "Anjali Garcia", "Pooja Shah", "Chitra Kumar"]
    for i, m in enumerate(managers):
        r = 15 + i
        dash[f'B{r}'], dash[f'D{r}'] = m, f"=COUNTIF('India Employee Database'!E:E, B{r}) + COUNTIF('US Employee Database'!E:E, B{r})"
        dash.row_dimensions[r].outline_level = 1
        dash.row_dimensions[r].hidden = True

    # Risk Report Link
    dash['B25'] = "LIVE RISK MONITORING"
    dash['B25'].font = Font(bold=True)
    for i in range(1, 21):
        r = 25 + i
        dash[f'B{r}'] = f"=IF('Risk Report'!B{i+1}<>\"\", 'Risk Report'!B{i+1}, \"\")"
        dash[f'F{r}'] = f"=IF('Risk Report'!F{i+1}<>\"\", 'Risk Report'!F{i+1}, \"\")"

    # Productivity & Finance summary
    dash['H10'] = "PRODUCTIVITY AVG"
    dash['H11'] = "=AVERAGE(Productivity!Q:Q)"
    dash['K10'] = "MONTHLY CTC (USD)"
    dash['K11'] = "=SUM(Finance!H:H)"
    for c in ['H11', 'K11']: dash[c].font = Font(size=14, bold=True)

    wb.save("HR_Automation_Dashboard.xlsx")
    print("Dashboard with FULL dataset generated successfully.")

if __name__ == "__main__":
    create_dashboard()
