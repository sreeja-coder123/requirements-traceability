"""Requirements Traceability Matrix: links each requirement to its test cases."""
import csv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

def read(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))

requirements = read("data/requirements.csv")
tests = read("data/test_cases.csv")

def status(results):
    if not results:
        return "Not covered"
    if "Fail" in results:
        return "Failed"
    if all(r == "Pass" for r in results):
        return "Verified"
    return "Pending"

wb = Workbook()
ws = wb.active
ws.title = "RTM"
ws.append(["Req ID", "Requirement", "Test cases", "Status"])
for r in requirements:
    linked = [t for t in tests if t["req_id"] == r["req_id"]]
    ws.append([r["req_id"], r["requirement"], ", ".join(t["test_id"] for t in linked),
               status([t["result"] for t in linked])])
last = ws.max_row

s = wb.create_sheet("Summary")
s.append(["Status", "Count"])
for i, name in enumerate(["Verified", "Failed", "Pending", "Not covered"], start=2):
    s.append([name, f'=COUNTIF(RTM!$D$2:$D${last},A{i})'])
s.append(["Test coverage %", f"=IFERROR(1-B5/COUNTA(RTM!$A$2:$A${last}),0)"])
s["B6"].number_format = "0.0%"

for sheet, widths in ((ws, [10, 36, 18, 14]), (s, [18, 10])):
    for row in sheet.iter_rows():
        for cell in row:
            cell.font = Font(name="Arial")
    for cell in sheet[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F3864")
    for letter, width in zip("ABCD", widths):
        sheet.column_dimensions[letter].width = width

wb.save("rtm_report.xlsx")

for row in ws.iter_rows(min_row=2, values_only=True):
    print(f"{row[0]}: {row[3]}")
covered = sum(row[3] != "Not covered" for row in ws.iter_rows(min_row=2, values_only=True))
print(f"Test coverage: {covered / len(requirements):.1%}")
