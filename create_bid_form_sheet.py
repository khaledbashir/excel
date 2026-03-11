from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb = Workbook()
ws = wb.active
ws.title = "Bid Form Items"

# Styles
header_font = Font(bold=True, size=12)
section_font = Font(bold=True, size=11)
section_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
section_font_white = Font(bold=True, size=11, color="FFFFFF")
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# Headers
headers = ["Section", "Item", "Description", "Response"]
for col, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    cell.font = Font(bold=True, size=12, color="FFFFFF")
    cell.alignment = Alignment(horizontal='center')
    cell.border = thin_border

# Data
sections_data = {
    "(1-4) 9A Underpass 1-4": [
        "1.5 SMD LED", "1.5 SMD Processors", "1.5 SMD Players", "1.5 SMD Installation",
        "1.5 SMD Tax", "1.5 SMD Tariffs", "1.5 SMD Freight",
        "1.5 GOB LED", "1.5 GOB Processors", "1.5 GOB Players", "1.5 GOB Installation",
        "1.5 GOB Tax", "1.5 GOB Tariffs", "1.5 GOB Freight",
        "2.5 SMD LED", "2.5 SMD Processors", "2.5 SMD Players", "2.5 SMD Installation",
        "2.5 SMD Tax", "2.5 SMD Tariffs", "2.5 SMD Freight",
        "2.5 GOB LED", "2.5 GOB Processors", "2.5 GOB Players", "2.5 GOB Installation",
        "2.5 GOB Taxes", "2.5 GOB Tariffs", "2.5 GOB Freight", "Other"
    ],
    "(5) Concourse": [
        "1.5 SMD LED", "1.5 SMD Processors", "1.5 SMD Players", "1.5 SMD Installation",
        "1.5 SMD Tax", "1.5 SMD Tariffs", "1.5 SMD Freight",
        "1.5 GOB LED", "1.5 GOB Processors", "1.5 GOB Players", "1.5 GOB Installation",
        "1.5 GOB Tax", "1.5 GOB Tariffs", "1.5 GOB Freight",
        "2.5 SMD LED", "2.5 SMD Processors", "2.5 SMD Players", "2.5 SMD Installation",
        "2.5 SMD Tax", "2.5 SMD Tariffs", "2.5 SMD Freight",
        "2.5 GOB LED", "2.5 GOB Processors", "2.5 GOB Players", "2.5 GOB Installation",
        "2.5 GOB Taxes", "2.5 GOB Tariffs", "2.5 GOB Freight", "Other"
    ],
    "(6-9) T4-B1 Screens 6-9": [
        "1.5 SMD LED", "1.5 SMD Processors", "1.5 SMD Players", "1.5 SMD Installation",
        "1.5 SMD Tax", "1.5 SMD Tariffs", "1.5 SMD Freight",
        "1.5 GOB LED", "1.5 GOB Processor", "1.5 GOB Players", "1.5 GOB Installation",
        "1.5 GOB Tax", "1.5 GOB Tariffs", "1.5 GOB Freight",
        "2.5 SMD LED", "2.5 SMD Processors", "2.5 SMD Players", "2.5 SMD Installation",
        "2.5 SMD Tax", "2.5 SMD Tariffs", "2.5 SMD Freight",
        "2.5 GOB LED", "2.5 GOB Processors", "2.5 GOB Players", "2.5 GOB Installation",
        "2.5 GOB Tax", "2.5 GOB Tariffs", "2.5 GOB Freight", "Other"
    ],
    "(19) T4 Lobby Elevator": [
        "10 x 10 Mesh", "Players", "Processors", "PDUs", "Installation",
        "Servicing Additions", "Tariffs", "Taxes", "Freight", "Other"
    ],
    "Quividi": [
        "Cameras", "Install", "Integration"
    ],
    "(10-18) T4-B2 Screens 10-18": [
        "1.5 SMD LED", "1.5 SMD Processors", "1.5 SMD Players", "1.5 SMD Installation",
        "1.5 SMD Tax", "1.5 SMD Tariffs", "1.5 SMD Freight",
        "1.5 GOB LED", "1.5 GOB Processors", "1.5 GOB Players", "1.5 GOB Installation",
        "1.5 GOB Tax", "1.5 GOB Tariffs", "1.5 GOB Freight",
        "2.5 SMD LED", "2.5 SMD Processors", "2.5 SMD Players", "2.5 SMD Installation",
        "2.5 SMD Tax", "2.5 SMD Tariffs", "2.5 SMD Freight",
        "2.5 GOB LED", "2.5 GOB Processors", "2.5 GOB Players", "2.5 GOB Installation",
        "2.5 GOB Tax", "2.5 GOB Tariffs", "2.5 GOB Freight", "Other"
    ],
    "(20-22) T2-B1": [
        "1.5 SMD LED", "1.5 SMD Processors", "1.5 SMD Players", "1.5 SMD Installation",
        "1.5 SMD Tax", "1.5 SMD Tariffs", "1.5 SMD Freight",
        "1.5 GOB LED", "1.5 GOB Processors", "1.5 GOB Players", "1.5 GOB Installation",
        "1.5 GOB Tax", "1.5 GOB Tariffs", "1.5 GOB Freight",
        "2.5 SMD LED", "2.5 SMD Processors", "2.5 SMD Players", "2.5 SMD Installation",
        "2.5 SMD Tax", "2.5 SMD Tariffs", "2.5 SMD Freight",
        "2.5 GOB LED", "2.5 GOB Processors", "2.5 GOB Players", "2.5 GOB Installation",
        "2.5 GOB Tax", "2.5 GOB Tariffs", "2.5 GOB Freight", "Other"
    ],
    "(23-24) PATH Hall 14x48": [
        "1.5 SMD LED 14x48", "1.5 SMD Processors", "1.5 SMD Players", "1.5 SMD Installation",
        "1.5 SMD Tax", "1.5 SMD Tariff", "1.5 SMD Freight",
        "1.5 GOB LED 14x48", "1.5 GOB Processors", "1.5 GOB Players", "1.5 GOB Installation",
        "1.5 GOB Tax", "1.5 GOB Tariffs", "1.5 GOB Freight",
        "2.5 SMD LED 14x48", "2.5 SMD Processors", "2.5 SMD Players", "2.5 SMD Installation",
        "2.5 SMD Tax", "2.5 SMD Tariffs", "2.5 SMD Freight",
        "2.5 GOB LED 14x48", "2.5 GOB Processors", "2.5 GOB Players", "2.5 GOB Installation",
        "2.5 GOB Tax", "2.5 GOB Tariffs", "2.5 GOB Freight", "Other"
    ],
    "(23-24) PATH HALL 13x65": [
        "1.5 SMD LED 13x65", "1.5 SMD Processors", "1.5 SMD Players", "1.5 SMD Installation",
        "1.5 SMD Taxes", "1.5 SMD Tariffs", "1.5 SMD Freight",
        "1.5 GOB LED 13x65", "1.5 GOB Processors", "1.5 GOB Players", "1.5 GOB Installation",
        "1.5 GOB Tax", "1.5 GOB Tariffs", "1.5 GOB Freight",
        "2.5 SMD LED 13x65", "2.5 SMD Processors", "2.5 SMD Players", "2.5 SMD Installation",
        "2.5 SMD Tax", "2.5 SMD Tariffs", "2.5 SMD Freight",
        "2.5 GOB LED 13x65", "2.5 GOB Processors", "2.5 GOB Players", "2.5 GOB Installation",
        "2.5 GOB Tax", "2.5 GOB Tariffs", "2.5 GOB Freight", "Other"
    ],
    "Annual Costs": [
        "Maintenance and Monitoring", "Software Licensing", "Additional Service Additions"
    ]
}

row = 2
for section, items in sections_data.items():
    for item in items:
        ws.cell(row=row, column=1, value=section).border = thin_border
        ws.cell(row=row, column=2, value=item).border = thin_border
        ws.cell(row=row, column=3, value="—").border = thin_border
        ws.cell(row=row, column=4, value="$0.00").border = thin_border
        row += 1

# Adjust column widths
ws.column_dimensions['A'].width = 30
ws.column_dimensions['B'].width = 30
ws.column_dimensions['C'].width = 20
ws.column_dimensions['D'].width = 15

# Freeze header row
ws.freeze_panes = 'A2'

wb.save('/home/user/excel/Procore_Bid_Form_Items.xlsx')
print(f"Created Excel file with {row-2} line items")
