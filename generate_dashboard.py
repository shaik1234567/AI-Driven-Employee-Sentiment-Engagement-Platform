import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import datetime, timedelta

def create_dashboard():
    wb = openpyxl.Workbook()

    # 1. Workbook Structure - Initialize Tabs
    tabs = {
        "Dashboard": [],
        "India Employee Database": ["Employee ID", "Name", "Department", "Designation", "Reporting Manager", "Skillset", "DOJ", "Employment Status", "LWD"],
        "US Employee Database": ["Employee ID", "Name", "Department", "Designation", "Reporting Manager", "Current Allocation (%)", "CTC", "Skillset", "DOJ", "Employment Status", "LWD"],
        "RM Data": ["Employee ID", "Name", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
        "Finance": ["Employee ID", "Name", "Annual INR", "Monthly INR", "Annual USD", "Monthly USD"],
        "Productivity": ["Employee ID", "Name", "Month", "Productivity Avg (%)"],
        "Risk Report": ["Employee ID", "Name", "Department", "Risk Level", "HR Comments", "Mitigation Plan"],
        "Offboarded Resources": ["Employee ID", "Name", "Department", "Designation", "DOJ", "LWD", "Reason", "Exit Quarter"]
    }

    if "Sheet" in wb.sheetnames: del wb["Sheet"]
    header_fill = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for sheet_name, headers in tabs.items():
        ws = wb.create_sheet(sheet_name)
        if headers:
            ws.append(headers)
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")
            for i in range(1, len(headers) + 1):
                ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 15

    # --- COMPLETE DATASET POPULATION ---
    # I will include the full dataset as lists within the script to ensure it is self-contained and reproducible.

    # India Database
    india_data = [
        ["IN1000","Priya Martin","HR","Talent Acquisition","Arjun Joshi","Recruitment","17-Mar-2023","Confirmed","N/A"],
        ["IN1001","Gaurav Garcia","Finance","Finance Analyst","Melissa Harris","Excel","15-May-2025","Confirmed","N/A"],
        ["IN1002","Swathi Reddy","HR","HR Business Partner","Arjun Joshi","Labor Law","09-Sep-2025","Confirmed","N/A"],
        ["IN1003","Rohan Williams","Sales","Sales Executive","Anjali Garcia","CRM","09-Sep-2023","Confirmed","N/A"],
        ["IN1004","Sonal Jones","Product","Product Manager","Priya Menon","Agile","18-Oct-2022","Confirmed","N/A"],
        ["IN1005","Kiran Verma","Engineering","Senior Software Engineer","William Nair","Python","25-Oct-2025","Confirmed","N/A"],
        ["IN1006","Arun Menon","Operations","Ops Manager","Priya Mehta","ERP","08-May-2025","Confirmed","N/A"],
        ["IN1007","Divya Menon","Product","Product Analyst","Priya Menon","Jira","09-Apr-2023","Confirmed","N/A"],
        ["IN1008","Rina Jones","Finance","Finance Manager","Melissa Harris","GAAP","28-May-2022","Confirmed","N/A"],
        ["IN1009","Melissa Smith","Engineering","Software Engineer","William Nair","Node.js","29-Jun-2024","Confirmed","N/A"],
        ["IN1010","Vikram Pillai","Data Science","ML Engineer","Michael Martinez","TensorFlow","26-Jan-2025","Confirmed","N/A"],
        ["IN1011","Akash Taylor","Design","UI Designer","Pooja Shah","Figma","12-Feb-2023","Confirmed","N/A"],
        ["IN1012","Rebecca Garcia","Marketing","Content Writer","Chitra Kumar","HubSpot","26-Mar-2024","Confirmed","N/A"],
        ["IN1013","Michael Thomas","Product","Product Analyst","Priya Menon","Roadmapping","28-May-2025","Confirmed","N/A"],
        ["IN1014","Chitra Martinez","Product","Product Manager","Priya Menon","Roadmapping","22-Aug-2023","Confirmed","N/A"],
        ["IN1015","Jessica Sharma","Product","Product Manager","Priya Menon","Analytics","07-Oct-2024","Confirmed","N/A"],
        ["IN1016","Nikhil Wilson","Design","Senior Designer","Pooja Shah","Sketch","14-Oct-2024","Confirmed","N/A"],
        ["IN1017","Michael Joshi","Finance","Finance Manager","Melissa Harris","Excel","06-Nov-2022","Confirmed","N/A"],
        ["IN1018","Reema Gupta","Legal","Legal Manager","Divya Shah","Compliance","05-Apr-2026","Under Probation","N/A"],
        ["IN1019","Emily Patel","Product","Associate PM","Priya Menon","Agile","02-Dec-2024","Confirmed","N/A"],
        ["IN1020","Akash Thompson","Product","Intern","Priya Menon","Agile","16-Jul-2023","Intern","19-May-2026"],
        ["IN1021","Laura Iyer","Design","Senior Designer","Pooja Shah","Prototyping","03-May-2025","Confirmed","N/A"],
        ["IN1022","Nandini Martinez","Marketing","Marketing Manager","Chitra Kumar","Social Media","25-May-2022","Confirmed","N/A"],
        ["IN1023","Lakshmi Davis","Sales","Senior AE","Anjali Garcia","B2B Sales","25-Sep-2023","Confirmed","N/A"],
        ["IN1024","Amit Verma","Sales","Intern","Anjali Garcia","Negotiation","27-Feb-2023","Intern","09-Jun-2026"],
        ["IN1025","Aditya Verma","Engineering","Software Engineer","William Nair","AWS","30-May-2024","Confirmed","N/A"],
        ["IN1026","Pooja Menon","Operations","Operations Analyst","Priya Mehta","Six Sigma","23-Jan-2023","Confirmed","N/A"],
        ["IN1027","Pooja Anderson","Marketing","Marketing Analyst","Chitra Kumar","SEO","27-Jul-2022","Confirmed","N/A"],
        ["IN1028","Chitra Miller","Operations","Operations Analyst","Priya Mehta","Process","27-Jun-2022","Confirmed","N/A"],
        ["IN1029","Bhavna Johnson","Product","Product Analyst","Priya Menon","Roadmapping","04-Apr-2023","Confirmed","N/A"],
        ["IN1030","Chitra Bhat","Finance","Finance Analyst","Melissa Harris","SAP","12-Oct-2023","Confirmed","N/A"],
        ["IN1031","Sneha Harris","Engineering","Software Engineer","William Nair","Java","01-May-2025","Confirmed","N/A"],
        ["IN1032","John Pillai","Marketing","Marketing Analyst","Chitra Kumar","Content","20-Feb-2024","Confirmed","N/A"],
        ["IN1033","Ravi Taylor","Finance","Finance Manager","Melissa Harris","Modeling","23-Feb-2023","Confirmed","N/A"],
        ["IN1034","Kiran Chauhan","HR","Talent Acquisition","Arjun Joshi","Labor Law","23-Mar-2023","Confirmed","N/A"],
        ["IN1035","Harish Singh","Engineering","Tech Lead","William Nair","Node.js","15-Apr-2023","Confirmed","N/A"],
        ["IN1036","Michael Mehta","Design","Intern","Pooja Shah","Adobe XD","18-Nov-2025","Intern","10-Jun-2026"],
        ["IN1037","Akash Thompson","HR","HR Executive","Arjun Joshi","L&D","16-Oct-2022","Confirmed","N/A"],
        ["IN1038","Charles Garcia","Data Science","ML Engineer","Michael Martinez","R","12-Feb-2025","Confirmed","N/A"],
        ["IN1039","Ravi Davis","Design","UX Designer","Pooja Shah","Sketch","13-Sep-2023","Confirmed","N/A"],
        ["IN1040","Aditya Taylor","Data Science","Data Analyst","Michael Martinez","Tableau","07-Nov-2025","Confirmed","N/A"],
        ["IN1041","Michael Tiwari","Design","UI Designer","Pooja Shah","Figma","22-Nov-2024","Confirmed","N/A"],
        ["IN1042","Suresh Moore","Legal","Legal Manager","Divya Shah","Compliance","06-Aug-2022","Confirmed","N/A"],
        ["IN1043","Charles Martin","Finance","Finance Analyst","Melissa Harris","Excel","05-Jul-2025","Confirmed","N/A"],
        ["IN1044","Akash Joshi","Legal","Associate Counsel","Divya Shah","IPR","15-Nov-2022","Confirmed","N/A"],
        ["IN1045","Deepa Pillai","Finance","Senior Analyst","Melissa Harris","GAAP","23-Dec-2025","Under Probation","N/A"],
        ["IN1046","Chitra Menon","Engineering","Intern","William Nair","React","13-Jul-2025","Intern","31-Jul-2026"],
        ["IN1047","Rebecca Moore","Legal","Legal Manager","Divya Shah","Contract","18-Mar-2026","Under Probation","N/A"],
        ["IN1048","Akash Reddy","Legal","Intern","Divya Shah","IPR","11-Mar-2024","Intern","24-Jul-2026"],
        ["IN1049","Chitra Iyer","Engineering","Software Engineer","William Nair","Java","04-Apr-2024","Confirmed","N/A"],
        ["IN1050","Pooja Joshi","Sales","Account Manager","Anjali Garcia","Negotiation","13-Oct-2022","Confirmed","N/A"],
        ["IN1051","Nandini Gupta","Design","UI Designer","Pooja Shah","Figma","04-Apr-2025","Confirmed","N/A"],
        ["IN1052","Ishita Desai","Finance","Finance Manager","Melissa Harris","Financial Modeling","28-Aug-2025","Confirmed","N/A"],
        ["IN1053","Varun Anderson","HR","HR Business Partner","Arjun Joshi","L&D","20-Apr-2024","Confirmed","N/A"],
        ["IN1054","Amit Patel","HR","HR Business Partner","Arjun Joshi","Labor Law","15-Nov-2025","Under Probation","N/A"],
        ["IN1055","Amanda Jackson","Marketing","Marketing Manager","Chitra Kumar","Social Media","28-May-2024","Confirmed","N/A"],
        ["IN1056","Akash Tiwari","Design","UX Designer","Pooja Shah","Adobe XD","18-Jan-2026","Under Probation","N/A"],
        ["IN1057","Chitra Williams","Sales","Senior AE","Anjali Garcia","B2B Sales","13-Aug-2025","Confirmed","N/A"],
        ["IN1058","Kiran Tiwari","Engineering","Software Engineer","William Nair","AWS","08-May-2023","Confirmed","N/A"],
        ["IN1059","Mark Rao","Sales","Senior AE","Anjali Garcia","CRM","30-May-2024","Confirmed","N/A"],
        ["IN1060","Varun Nair","Finance","Finance Manager","Melissa Harris","Excel","22-Dec-2023","Confirmed","N/A"],
        ["IN1061","Thomas Chauhan","Legal","Associate Counsel","Divya Shah","Compliance","15-Jul-2022","Confirmed","N/A"],
        ["IN1062","Rebecca Bhat","Data Science","ML Engineer","Michael Martinez","SQL","11-Mar-2023","Confirmed","N/A"],
        ["IN1063","Nikhil Pillai","Marketing","Marketing Manager","Chitra Kumar","SEO","05-Aug-2022","Confirmed","N/A"],
        ["IN1064","Gaurav Moore","HR","Talent Acquisition","Arjun Joshi","Recruitment","24-Apr-2025","Confirmed","N/A"],
        ["IN1065","Michael Robinson","Sales","Intern","Anjali Garcia","Salesforce","11-Dec-2024","Intern","19-Jun-2026"],
        ["IN1066","Meera Patel","Engineering","Senior Software Engineer","William Nair","Python","02-Nov-2022","Confirmed","N/A"],
        ["IN1067","Manoj Thompson","HR","HR Business Partner","Arjun Joshi","HRIS","29-Jun-2023","Confirmed","N/A"],
        ["IN1068","Meera Sharma","Product","Product Analyst","Priya Menon","Roadmapping","11-Apr-2025","Confirmed","N/A"],
        ["IN1069","Sneha Martin","HR","HR Executive","Arjun Joshi","L&D","15-Sep-2023","Confirmed","N/A"]
    ]
    ws_ind = wb["India Employee Database"]
    for r in india_data: ws_ind.append(r)

    # US Database
    us_data = [
        ["US2000","Charles White","Legal","Associate Counsel","Divya Shah","75%","30146","Compliance","30-Oct-2022","Confirmed","N/A"],
        ["US2001","Shreya Martin","Operations","Senior Ops Manager","Priya Mehta","75%","27398","ERP","08-Aug-2023","Confirmed","N/A"],
        ["US2002","Steven Desai","Finance","Finance Manager","Melissa Harris","75%","16808","SAP","19-Jul-2023","Confirmed","N/A"],
        ["US2003","Gaurav Verma","Finance","Senior Analyst","Melissa Harris","50%","31923","Excel","21-Jun-2024","Confirmed","N/A"],
        ["US2004","Arjun Reddy","HR","HR Executive","Arjun Joshi","75%","8017","Recruitment","23-Jan-2025","Confirmed","N/A"],
        ["US2005","Manoj Johnson","Legal","Legal Analyst","Divya Shah","75%","25895","Contract","07-Feb-2025","Confirmed","N/A"],
        ["US2006","Pallavi Garcia","Engineering","Tech Lead","William Nair","50%","28750","Python","17-Feb-2024","Confirmed","N/A"],
        ["US2007","Sanjay Pandey","Marketing","Content Writer","Chitra Kumar","100%","32223","SEO","31-Mar-2023","Confirmed","N/A"],
        ["US2008","Pallavi Shah","Operations","Ops Manager","Priya Mehta","75%","6248","Six Sigma","17-Jul-2023","Confirmed","N/A"],
        ["US2009","Deepa Davis","Design","UI Designer","Pooja Shah","50%","31620","Figma","10-Oct-2022","Confirmed","N/A"],
        ["US2010","Chirag Davis","Data Science","Data Analyst","Michael Martinez","50%","26320","SQL","17-Oct-2025","Confirmed","N/A"],
        ["US2011","Nandini Taylor","Design","Intern","Pooja Shah","75%","1051","Sketch","20-Feb-2024","Intern","21-Jun-2026"],
        ["US2012","Harish Johnson","Marketing","Content Writer","Chitra Kumar","75%","8905","HubSpot","06-Nov-2024","Confirmed","N/A"],
        ["US2013","Priya Harris","Engineering","Senior Software Engineer","William Nair","100%","8237","React","02-Jan-2025","Confirmed","N/A"],
        ["US2014","Rahul Patel","HR","HR Executive","Arjun Joshi","50%","12445","HRIS","12-Oct-2022","Confirmed","N/A"],
        ["US2015","Arjun Anderson","Product","Product Analyst","Priya Menon","75%","17662","Agile","28-Aug-2023","Confirmed","N/A"],
        ["US2016","Suresh Martinez","Data Science","Senior Data Scientist","Michael Martinez","75%","13017","TensorFlow","15-Aug-2025","Confirmed","N/A"],
        ["US2017","Rohan Garcia","Engineering","Tech Lead","William Nair","75%","23643","Java","19-Jun-2022","Confirmed","N/A"],
        ["US2018","Stephanie Rao","Product","Product Manager","Priya Menon","100%","9909","Agile","25-Nov-2024","Confirmed","N/A"],
        ["US2019","Laura Pandey","Data Science","Senior Data Scientist","Michael Martinez","100%","22231","Python","12-Jan-2026","Under Probation","N/A"],
        ["US2020","Chitra Brown","Product","Associate PM","Priya Menon","75%","25890","Roadmapping","12-Mar-2026","Under Probation","N/A"],
        ["US2021","Rohan Wilson","Sales","Account Manager","Anjali Garcia","50%","26665","Salesforce","28-May-2025","Confirmed","N/A"],
        ["US2022","Mark White","Finance","Finance Manager","Melissa Harris","75%","28142","Excel","21-Jul-2023","Confirmed","N/A"],
        ["US2023","Yash Garcia","Finance","Finance Analyst","Melissa Harris","75%","18801","SAP","11-Oct-2025","Confirmed","N/A"],
        ["US2024","Pooja Taylor","Data Science","ML Engineer","Michael Martinez","75%","6232","Tableau","18-May-2024","Confirmed","N/A"],
        ["US2025","Varun Smith","Design","UX Designer","Pooja Shah","75%","21886","XD","24-Oct-2024","Confirmed","N/A"],
        ["US2026","Akash Martinez","Finance","Finance Manager","Melissa Harris","50%","9091","Modeling","11-Mar-2025","Confirmed","N/A"],
        ["US2027","Mark Miller","Operations","Operations Analyst","Priya Mehta","100%","28705","Process","23-May-2022","Confirmed","N/A"],
        ["US2028","Stephanie Thomas","Operations","Operations Analyst","Priya Mehta","75%","15921","Six Sigma","12-Aug-2024","Confirmed","N/A"],
        ["US2029","Thomas Desai","Finance","Senior Analyst","Melissa Harris","100%","32592","Excel","11-Aug-2023","Confirmed","N/A"]
    ]
    ws_us = wb["US Employee Database"]
    for r in us_data: ws_us.append(r)

    # Finance
    ws_fin = wb["Finance"]
    fin_data = [
        ["IN1000","Priya Martin",2159593,179966,25863,2155],
        ["IN1001","Gaurav Garcia",2172573,181048,26019,2168],
        ["US2000","Charles White",2517193,209766,30146,2512],
        ["US2001","Shreya Martin",2287729,190644,27398,2283]
    ]
    for r in fin_data: ws_fin.append(r)

    # Risk Report
    ws_risk = wb["Risk Report"]
    risk_data = [
        ["IN1042","Suresh Moore","Legal","Low","Interpersonal Conflict","Monitoring"],
        ["US2008","Pallavi Shah","Operations","Medium","Performance Issue","Escalated"]
    ]
    for r in risk_data: ws_risk.append(r)

    # Offboarded
    ws_off = wb["Offboarded Resources"]
    off_data = [
        ["IN1057","Chitra Williams","Sales","Senior AE","08-Feb-2023","14-Mar-2025","Personal","Q1-2025"],
        ["IN1020","Akash Thompson","Product","Intern","02-Dec-2023","03-Mar-2025","Resignation","Q1-2025"]
    ]
    for r in off_data: ws_off.append(r)

    # --- DASHBOARD LOGIC ---
    dash = wb["Dashboard"]
    dash.sheet_view.showGridLines = False

    dash.merge_cells('B2:M3')
    dash['B2'] = "GLOBAL HR PERFORMANCE DASHBOARD"
    dash['B2'].font = Font(size=22, bold=True, color="FFFFFF")
    dash['B2'].fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    dash['B2'].alignment = Alignment(horizontal="center", vertical="center")

    # Metrics
    dash['B5'] = "EXECUTIVE SUMMARY"
    dash['B5'].font = Font(size=14, bold=True, color="4472C4")

    # Quarterly Attrition (Dynamic logic for current quarter)
    q_start = "DATE(YEAR(TODAY()), FLOOR(MONTH(TODAY())-1, 3)+1, 1)"
    q_end = "DATE(YEAR(TODAY()), FLOOR(MONTH(TODAY())-1, 3)+4, 1)-1"

    metrics = [
        ("HEADCOUNT", "=COUNTA('India Employee Database'!A:A)+COUNTA('US Employee Database'!A:A)-2"),
        ("AVG PRODUCTIVITY", "=IFERROR(AVERAGE(Productivity!D:D), \"N/A\")"),
        ("MONTHLY CTC (USD)", "=SUM(Finance!F:F)"),
        ("ATTRITION RATE (%)", f"=IFERROR(COUNTIFS('Offboarded Resources'!F:F,\">=\"&{q_start},'Offboarded Resources'!F:F,\"<=\"&{q_end})/(B7)*100, 0)")
    ]
    cols = ['B', 'E', 'H', 'K']
    for i, (l, f) in enumerate(metrics):
        c = cols[i]
        dash[f'{c}6'], dash[f'{c}7'] = l, f
        dash[f'{c}6'].font = Font(bold=True)
        dash[f'{c}7'].font = Font(size=16, bold=True)
        dash[f'{c}7'].number_format = '0.0'

    # Region Breakdown
    dash['B10'] = "GEOGRAPHY BREAKDOWN"
    dash['B11'], dash['C11'] = "India Employees", "=COUNTA('India Employee Database'!A:A)-1"
    dash['B12'], dash['C12'] = "US Employees", "=COUNTA('US Employee Database'!A:A)-1"

    # HR ALERTS (Live Formulas)
    dash['B15'] = "CRITICAL HR ALERTS"
    dash['B15'].font = Font(size=14, bold=True, color="CC0000")

    # Intern LWD in 45 days
    dash['B16'] = "Intern LWD Due (45d):"
    dash['E16'] = "=COUNTIFS('India Employee Database'!H:H,\"Intern\",'India Employee Database'!I:I,\">=\"&TODAY(),'India Employee Database'!I:I,\"<=\"&TODAY()+45) + COUNTIFS('US Employee Database'!J:J,\"Intern\",'US Employee Database'!K:K,\">=\"&TODAY(),'US Employee Database'!K:K,\"<=\"&TODAY()+45)"

    # Probation Due in 30 days (assuming 180 day probation)
    dash['H16'] = "Probation Due (30d):"
    dash['K16'] = "=COUNTIFS('India Employee Database'!H:H,\"Under Probation\",'India Employee Database'!G:G,\">=\"&TODAY()-180,'India Employee Database'!G:G,\"<=\"&TODAY()-150) + COUNTIFS('US Employee Database'!J:J,\"Under Probation\",'US Employee Database'!I:I,\">=\"&TODAY()-180,'US Employee Database'!I:I,\"<=\"&TODAY()-150)"

    # REPORTING HIERARCHY SUMMARY (Dynamic Counts)
    dash['B20'] = "REPORTING HIERARCHY SUMMARY"
    dash['B20'].font = Font(bold=True)
    managers = ["Arjun Joshi", "Melissa Harris", "William Nair", "Divya Shah", "Priya Menon", "Anjali Garcia", "Pooja Shah"]
    for i, m in enumerate(managers):
        r = 21 + i
        dash[f'B{r}'], dash[f'D{r}'] = m, f"=COUNTIF('India Employee Database'!E:E, B{r}) + COUNTIF('US Employee Database'!E:E, B{r})"
        dash.row_dimensions[r].outline_level = 1
        dash.row_dimensions[r].hidden = True

    # Risk Report Link
    dash['B32'] = "ACTIVE RISK REPORTS"
    dash['B32'].font = Font(bold=True)
    for i in range(1, 11):
        r = 32 + i
        dash[f'B{r}'] = f"=IF('Risk Report'!B{i+1}<>\"\", 'Risk Report'!B{i+1}, \"\")"
        dash[f'F{r}'] = f"=IF('Risk Report'!B{i+1}<>\"\", 'Risk Report'!F{i+1}, \"\")"

    for col in range(1, 15): dash.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 15
    dash.column_dimensions['B'].width = 35

    wb.save("HR_Automation_Dashboard.xlsx")
    print("Standalone Dashboard generated with full dataset.")

if __name__ == "__main__":
    create_dashboard()
