"""Build the Excel tracker with 120 sample records."""
import random
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

random.seed(5)
ROLES = ["Data Analyst", "Python Developer", "Embedded Engineer", "QA Engineer"]
STATUSES = ["Applied", "Screening", "Interview Scheduled", "Awaiting Feedback", "Selected", "Rejected"]
MODES = ["Online", "In person", "Phone"]
HEADERS = ["Candidate ID", "Candidate Name", "Role", "Status", "Interview Date", "Mode", "Follow-up Date", "Notes"]
LAST = 500  # rows covered by formulas and dropdowns


def header(ws, row=1):
    for cell in ws[row]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")


wb = Workbook()
dash = wb.active
dash.title = "Dashboard"
ws = wb.create_sheet("Tracker")
ws.append(HEADERS)
header(ws)
for i in range(1, 121):
    status = random.choice(STATUSES)
    interview = date(2026, 10, 1) + timedelta(random.randrange(60))
    ws.append([f"C{i:03d}", f"Sample Candidate {i:03d}", random.choice(ROLES), status,
               None if status in ("Applied", "Screening") else interview, random.choice(MODES),
               None if status in ("Selected", "Rejected") else interview + timedelta(random.randrange(3, 60)), ""])
for letter, width in zip("ABCDEFGH", [14, 26, 22, 22, 16, 12, 16, 30]):
    ws.column_dimensions[letter].width = width
for row in range(2, LAST + 1):
    ws[f"E{row}"].number_format = ws[f"G{row}"].number_format = "dd-mmm-yyyy"
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:H{LAST}"

for column, options in (("C", ROLES), ("D", STATUSES), ("F", MODES)):
    rule = DataValidation(type="list", formula1=f'"{",".join(options)}"', allow_blank=True,
                          showErrorMessage=True, error="Choose a value from the list")
    ws.add_data_validation(rule)
    rule.add(f"{column}2:{column}{LAST}")
for column in "EG":
    rule = DataValidation(type="date", operator="greaterThan", formula1="DATE(2020,1,1)",
                          allow_blank=True, showErrorMessage=True, error="Enter a valid date")
    ws.add_data_validation(rule)
    rule.add(f"{column}2:{column}{LAST}")

overdue = 'AND($G2<>"",$G2<TODAY(),$D2<>"Selected",$D2<>"Rejected")'
ws.conditional_formatting.add(f"A2:H{LAST}", FormulaRule(formula=[overdue], fill=PatternFill("solid", bgColor="FFC7CE")))

status, follow = f"Tracker!$D$2:$D${LAST}", f"Tracker!$G$2:$G${LAST}"
dash["A1"] = "Recruitment Dashboard (sample data)"
dash["A1"].font = Font(name="Arial", size=16, bold=True)
dash.append([])
dash.append(["Status", "Count"])
header(dash, 3)
for s in STATUSES:
    dash.append([s, f'=COUNTIF({status},A{dash.max_row + 1})'])
dash.append(["Total candidates", f"=COUNTA(Tracker!$A$2:$A${LAST})"])          # row 10
dash.append(["Pending candidates", '=B10-COUNTIF(' + status + ',"Selected")-COUNTIF(' + status + ',"Rejected")'])
dash.append(["Overdue follow-ups", f'=COUNTIFS({follow},"<"&TODAY(),{status},"<>Selected",{status},"<>Rejected")'])
dash.append(["Follow-ups in next 7 days", f'=COUNTIFS({follow},">="&TODAY(),{follow},"<="&(TODAY()+7),{status},"<>Selected",{status},"<>Rejected")'])
dash.append([])
dash.append(["Edit the Tracker sheet. Overdue rows are shaded red."])
dash.column_dimensions["A"].width = 30

chart = BarChart()
chart.title = "Candidates by status"
chart.add_data(Reference(dash, min_col=2, min_row=3, max_row=9), titles_from_data=True)
chart.set_categories(Reference(dash, min_col=1, min_row=4, max_row=9))
chart.legend = None
chart.roundedCorners = False
chart.title.overlay = False
chart.x_axis.delete = False
chart.y_axis.delete = False
chart.width = 18
dash.add_chart(chart, "D3")
wb.save("recruitment_tracker.xlsx")
print("Created recruitment_tracker.xlsx")
