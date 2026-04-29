from openpyxl.styles import Font, PatternFill
import openpyxl

wb = openpyxl.load_workbook(r"C:\Users\AGUSTIN\Desktop\Trabajos\Employee Report Generator\data.xlsx")
ws = wb.active

for row in ws.iter_rows(values_only=True):
    print(row)

rows = list(ws.iter_rows(values_only=True))[1:]


wb_report = openpyxl.Workbook()
ws_report = wb_report.active
ws_report.title = "Report"

header_font = Font(bold=True, color="FFFFFF")
header_fill = PatternFill(fill_type="solid", fgColor="2F75B6")

ws_report.append(["Name", "Department", "Monthly Salary", "Annual Salary"])

for cell in ws_report[1]:
    cell.font = header_font
    cell.fill = header_fill

total = 0

for row in rows:
    name = row[0]
    department = row[1]
    monthly_salary = row[2]
    annual_salary = monthly_salary * 12
    print(f"{name} — Annual Salary: ${annual_salary}")
    ws_report.append([name, department, monthly_salary, annual_salary])
    total += annual_salary

ws_report.append(["Total", "", "", total])

total_row = ws_report.max_row
for cell in ws_report[total_row]:
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill(fill_type="solid", fgColor="70AD47")

for column in ws_report.columns:
    max_length = 0
    column_letter = column[0].column_letter
    for cell in column:
        if cell.value:
            max_length = max(max_length, len(str(cell.value)))
    ws_report.column_dimensions[column_letter].width = max_length + 4

wb_report.save("report.xlsx")
print("Report generated!")