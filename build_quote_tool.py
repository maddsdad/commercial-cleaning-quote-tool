"""
Commercial Cleaning Quote Tool Builder
Creates an Excel file with Quote Input, Rate Tables, and PDF Template sheets
"""

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from datetime import datetime, timedelta

# Create workbook
wb = Workbook()

# ============================================================================
# SHEET 1: RATE TABLES (Create first so we can reference it)
# ============================================================================
ws_rates = wb.active
ws_rates.title = "Rate Tables"

# Styles
header_font = Font(bold=True, size=11)
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font_white = Font(bold=True, size=11, color="FFFFFF")
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# Building Type Rates (A1:C8)
ws_rates['A1'] = "Building Type Rates"
ws_rates['A1'].font = Font(bold=True, size=14)
ws_rates.merge_cells('A1:C1')

headers = ["Building Type", "Base Rate (per sq ft)", "Description"]
for col, header in enumerate(headers, 1):
    cell = ws_rates.cell(row=2, column=col, value=header)
    cell.font = header_font_white
    cell.fill = header_fill
    cell.border = thin_border

building_types = [
    ("Standard Office", 0.12, "General office spaces, cubicles"),
    ("Medical/Dental", 0.20, "Healthcare facilities, clinics"),
    ("Retail", 0.11, "Stores, shopping centers"),
    ("Restaurant", 0.15, "Food service, commercial kitchens"),
    ("Gym/Fitness", 0.14, "Fitness centers, gyms"),
    ("Industrial/Warehouse", 0.08, "Warehouses, light industrial"),
]

for row, (btype, rate, desc) in enumerate(building_types, 3):
    ws_rates.cell(row=row, column=1, value=btype).border = thin_border
    cell = ws_rates.cell(row=row, column=2, value=rate)
    cell.number_format = '$#,##0.00'
    cell.border = thin_border
    ws_rates.cell(row=row, column=3, value=desc).border = thin_border

# Frequency Multipliers (E1:G9)
ws_rates['E1'] = "Frequency Settings"
ws_rates['E1'].font = Font(bold=True, size=14)
ws_rates.merge_cells('E1:G1')

freq_headers = ["Frequency", "Visits/Month", "Discount/Premium"]
for col, header in enumerate(freq_headers, 5):
    cell = ws_rates.cell(row=2, column=col, value=header)
    cell.font = header_font_white
    cell.fill = header_fill
    cell.border = thin_border

frequencies = [
    ("Daily (5x/week)", 20, 1.0),
    ("3x per Week", 12, 1.0),
    ("2x per Week", 8, 1.0),
    ("Weekly", 4, 1.0),
    ("Bi-Weekly", 2, 1.05),
    ("Monthly", 1, 1.10),
    ("One-Time", 1, 1.25),
]

for row, (freq, visits, mult) in enumerate(frequencies, 3):
    ws_rates.cell(row=row, column=5, value=freq).border = thin_border
    ws_rates.cell(row=row, column=6, value=visits).border = thin_border
    cell = ws_rates.cell(row=row, column=7, value=mult)
    cell.number_format = '0%'
    cell.border = thin_border

# Additional Charges (A11:C15)
ws_rates['A11'] = "Additional Charges (per visit)"
ws_rates['A11'].font = Font(bold=True, size=14)
ws_rates.merge_cells('A11:C11')

add_headers = ["Item", "Charge", "Notes"]
for col, header in enumerate(add_headers, 1):
    cell = ws_rates.cell(row=12, column=col, value=header)
    cell.font = header_font_white
    cell.fill = header_fill
    cell.border = thin_border

additional = [
    ("Per Restroom", 35.00, "Standard restroom cleaning"),
    ("Per Breakroom/Kitchen", 20.00, "Includes appliance surfaces"),
    ("Per Floor (multi-story)", 50.00, "Additional floor access"),
]

for row, (item, charge, notes) in enumerate(additional, 13):
    ws_rates.cell(row=row, column=1, value=item).border = thin_border
    cell = ws_rates.cell(row=row, column=2, value=charge)
    cell.number_format = '$#,##0.00'
    cell.border = thin_border
    ws_rates.cell(row=row, column=3, value=notes).border = thin_border

# Add-On Services (E11:G22)
ws_rates['E11'] = "Add-On Services"
ws_rates['E11'].font = Font(bold=True, size=14)
ws_rates.merge_cells('E11:G11')

addon_headers = ["Service", "Price", "Unit"]
for col, header in enumerate(addon_headers, 5):
    cell = ws_rates.cell(row=12, column=col, value=header)
    cell.font = header_font_white
    cell.fill = header_fill
    cell.border = thin_border

addons = [
    ("Window Cleaning (Interior)", 8.00, "per window"),
    ("Window Cleaning (Exterior)", 12.00, "per window"),
    ("Carpet Shampooing", 0.15, "per sq ft"),
    ("Floor Stripping & Waxing", 0.35, "per sq ft"),
    ("High Dusting", 75.00, "per hour"),
    ("Sanitization/Disinfection", 0.05, "per sq ft"),
    ("Pressure Washing", 95.00, "per hour"),
    ("Blinds Cleaning", 15.00, "per blind"),
]

for row, (service, price, unit) in enumerate(addons, 13):
    ws_rates.cell(row=row, column=5, value=service).border = thin_border
    cell = ws_rates.cell(row=row, column=6, value=price)
    cell.number_format = '$#,##0.00'
    cell.border = thin_border
    ws_rates.cell(row=row, column=7, value=unit).border = thin_border

# Column widths
ws_rates.column_dimensions['A'].width = 22
ws_rates.column_dimensions['B'].width = 18
ws_rates.column_dimensions['C'].width = 30
ws_rates.column_dimensions['D'].width = 3
ws_rates.column_dimensions['E'].width = 28
ws_rates.column_dimensions['F'].width = 14
ws_rates.column_dimensions['G'].width = 16

# ============================================================================
# SHEET 2: QUOTE INPUT
# ============================================================================
ws_input = wb.create_sheet("Quote Input")

# Title
ws_input['A1'] = "COMMERCIAL CLEANING QUOTE"
ws_input['A1'].font = Font(bold=True, size=18, color="4472C4")
ws_input.merge_cells('A1:D1')

# Company Info Section (user will customize)
ws_input['A3'] = "YOUR COMPANY NAME"
ws_input['A3'].font = Font(bold=True, size=14)
ws_input['A4'] = "123 Business Street, City, ST 12345"
ws_input['A5'] = "Phone: (555) 123-4567 | Email: info@yourcompany.com"

# Quote Info
ws_input['F3'] = "Quote #:"
ws_input['G3'] = "Q-2026-001"
ws_input['G3'].font = Font(bold=True)
ws_input['F4'] = "Date:"
ws_input['G4'] = datetime.now().strftime("%B %d, %Y")
ws_input['F5'] = "Valid Until:"
ws_input['G5'] = (datetime.now() + timedelta(days=30)).strftime("%B %d, %Y")

# Section: Client Information
ws_input['A7'] = "CLIENT INFORMATION"
ws_input['A7'].font = header_font_white
ws_input['A7'].fill = header_fill
ws_input.merge_cells('A7:D7')

labels_client = [
    ("A8", "Client/Company Name:", "B8"),
    ("A9", "Contact Person:", "B9"),
    ("A10", "Email:", "B10"),
    ("A11", "Phone:", "B11"),
    ("A12", "Service Address:", "B12"),
]

for label_cell, label, input_cell in labels_client:
    ws_input[label_cell] = label
    ws_input[label_cell].font = Font(bold=True)
    ws_input[input_cell].border = thin_border
    # Merge input cells for more space
    ws_input.merge_cells(f'{input_cell}:D{input_cell[1:]}')

# Section: Facility Details
ws_input['A14'] = "FACILITY DETAILS"
ws_input['A14'].font = header_font_white
ws_input['A14'].fill = header_fill
ws_input.merge_cells('A14:D14')

ws_input['A15'] = "Square Footage:"
ws_input['A15'].font = Font(bold=True)
ws_input['B15'] = 5000
ws_input['B15'].number_format = '#,##0'
ws_input['B15'].border = thin_border

ws_input['A16'] = "Building Type:"
ws_input['A16'].font = Font(bold=True)
ws_input['B16'] = "Standard Office"
ws_input['B16'].border = thin_border

ws_input['A17'] = "Number of Restrooms:"
ws_input['A17'].font = Font(bold=True)
ws_input['B17'] = 2
ws_input['B17'].border = thin_border

ws_input['A18'] = "Number of Breakrooms:"
ws_input['A18'].font = Font(bold=True)
ws_input['B18'] = 1
ws_input['B18'].border = thin_border

ws_input['A19'] = "Number of Floors:"
ws_input['A19'].font = Font(bold=True)
ws_input['B19'] = 1
ws_input['B19'].border = thin_border

# Section: Service Details
ws_input['A21'] = "SERVICE DETAILS"
ws_input['A21'].font = header_font_white
ws_input['A21'].fill = header_fill
ws_input.merge_cells('A21:D21')

ws_input['A22'] = "Cleaning Frequency:"
ws_input['A22'].font = Font(bold=True)
ws_input['B22'] = "Weekly"
ws_input['B22'].border = thin_border

# Section: Add-On Services
ws_input['A24'] = "ADD-ON SERVICES"
ws_input['A24'].font = header_font_white
ws_input['A24'].fill = header_fill
ws_input.merge_cells('A24:D24')

addons_input = [
    ("A25", "Window Cleaning (Interior) - Qty:", "B25", 0),
    ("A26", "Window Cleaning (Exterior) - Qty:", "B26", 0),
    ("A27", "Carpet Shampooing (sq ft):", "B27", 0),
    ("A28", "Floor Stripping & Waxing (sq ft):", "B28", 0),
    ("A29", "High Dusting (hours):", "B29", 0),
    ("A30", "Sanitization/Disinfection (sq ft):", "B30", 0),
    ("A31", "Pressure Washing (hours):", "B31", 0),
    ("A32", "Blinds Cleaning (qty):", "B32", 0),
]

for label_cell, label, input_cell, default in addons_input:
    ws_input[label_cell] = label
    ws_input[label_cell].font = Font(bold=True)
    ws_input[input_cell] = default
    ws_input[input_cell].border = thin_border

# ============================================================================
# CALCULATIONS SECTION (Right side)
# ============================================================================
ws_input['F7'] = "QUOTE CALCULATION"
ws_input['F7'].font = header_font_white
ws_input['F7'].fill = header_fill
ws_input.merge_cells('F7:H7')

# Lookup formulas
ws_input['F9'] = "Base Rate (per sq ft):"
ws_input['G9'] = '=VLOOKUP(B16,\'Rate Tables\'!A3:B8,2,FALSE)'
ws_input['G9'].number_format = '$#,##0.00'

ws_input['F10'] = "Visits per Month:"
ws_input['G10'] = '=VLOOKUP(B22,\'Rate Tables\'!E3:F9,2,FALSE)'

ws_input['F11'] = "Frequency Multiplier:"
ws_input['G11'] = '=VLOOKUP(B22,\'Rate Tables\'!E3:G9,3,FALSE)'
ws_input['G11'].number_format = '0%'

# Cost Breakdown
ws_input['F13'] = "COST BREAKDOWN"
ws_input['F13'].font = header_font_white
ws_input['F13'].fill = PatternFill(start_color="5B9BD5", end_color="5B9BD5", fill_type="solid")
ws_input.merge_cells('F13:H13')

ws_input['F14'] = "Base Cleaning:"
ws_input['G14'] = '=B15*G9'
ws_input['G14'].number_format = '$#,##0.00'
ws_input['H14'] = "/visit"

ws_input['F15'] = "Restrooms:"
ws_input['G15'] = '=B17*\'Rate Tables\'!B13'
ws_input['G15'].number_format = '$#,##0.00'
ws_input['H15'] = "/visit"

ws_input['F16'] = "Breakrooms:"
ws_input['G16'] = '=B18*\'Rate Tables\'!B14'
ws_input['G16'].number_format = '$#,##0.00'
ws_input['H16'] = "/visit"

ws_input['F17'] = "Extra Floors:"
ws_input['G17'] = '=MAX(0,B19-1)*\'Rate Tables\'!B15'
ws_input['G17'].number_format = '$#,##0.00'
ws_input['H17'] = "/visit"

ws_input['F18'] = "Per Visit Subtotal:"
ws_input['F18'].font = Font(bold=True)
ws_input['G18'] = '=SUM(G14:G17)'
ws_input['G18'].number_format = '$#,##0.00'
ws_input['G18'].font = Font(bold=True)

# Add-ons calculation
ws_input['F20'] = "ADD-ON SERVICES"
ws_input['F20'].font = header_font_white
ws_input['F20'].fill = PatternFill(start_color="5B9BD5", end_color="5B9BD5", fill_type="solid")
ws_input.merge_cells('F20:H20')

ws_input['F21'] = "Windows (Interior):"
ws_input['G21'] = '=B25*\'Rate Tables\'!F13'
ws_input['G21'].number_format = '$#,##0.00'

ws_input['F22'] = "Windows (Exterior):"
ws_input['G22'] = '=B26*\'Rate Tables\'!F14'
ws_input['G22'].number_format = '$#,##0.00'

ws_input['F23'] = "Carpet Shampooing:"
ws_input['G23'] = '=B27*\'Rate Tables\'!F15'
ws_input['G23'].number_format = '$#,##0.00'

ws_input['F24'] = "Floor Strip & Wax:"
ws_input['G24'] = '=B28*\'Rate Tables\'!F16'
ws_input['G24'].number_format = '$#,##0.00'

ws_input['F25'] = "High Dusting:"
ws_input['G25'] = '=B29*\'Rate Tables\'!F17'
ws_input['G25'].number_format = '$#,##0.00'

ws_input['F26'] = "Sanitization:"
ws_input['G26'] = '=B30*\'Rate Tables\'!F18'
ws_input['G26'].number_format = '$#,##0.00'

ws_input['F27'] = "Pressure Washing:"
ws_input['G27'] = '=B31*\'Rate Tables\'!F19'
ws_input['G27'].number_format = '$#,##0.00'

ws_input['F28'] = "Blinds Cleaning:"
ws_input['G28'] = '=B32*\'Rate Tables\'!F20'
ws_input['G28'].number_format = '$#,##0.00'

ws_input['F29'] = "Add-Ons Total:"
ws_input['F29'].font = Font(bold=True)
ws_input['G29'] = '=SUM(G21:G28)'
ws_input['G29'].number_format = '$#,##0.00'
ws_input['G29'].font = Font(bold=True)
ws_input['H29'] = "(one-time)"

# Final Totals
ws_input['F31'] = "MONTHLY TOTAL"
ws_input['F31'].font = Font(bold=True, size=14, color="FFFFFF")
ws_input['F31'].fill = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
ws_input.merge_cells('F31:H31')

ws_input['F32'] = "Per Visit Cost:"
ws_input['G32'] = '=G18*G11'
ws_input['G32'].number_format = '$#,##0.00'

ws_input['F33'] = "Monthly Recurring:"
ws_input['F33'].font = Font(bold=True)
ws_input['G33'] = '=G32*G10'
ws_input['G33'].number_format = '$#,##0.00'
ws_input['G33'].font = Font(bold=True, size=14)

ws_input['F35'] = "First Month Total:"
ws_input['F35'].font = Font(bold=True)
ws_input['G35'] = '=G33+G29'
ws_input['G35'].number_format = '$#,##0.00'
ws_input['G35'].font = Font(bold=True)
ws_input['H35'] = "(includes add-ons)"

# Data Validations (Dropdowns)
# Building Type dropdown
dv_building = DataValidation(
    type="list",
    formula1='"Standard Office,Medical/Dental,Retail,Restaurant,Gym/Fitness,Industrial/Warehouse"',
    allow_blank=False
)
dv_building.error = "Please select from the list"
dv_building.errorTitle = "Invalid Entry"
ws_input.add_data_validation(dv_building)
dv_building.add('B16')

# Frequency dropdown
dv_frequency = DataValidation(
    type="list",
    formula1='"Daily (5x/week),3x per Week,2x per Week,Weekly,Bi-Weekly,Monthly,One-Time"',
    allow_blank=False
)
dv_frequency.error = "Please select from the list"
dv_frequency.errorTitle = "Invalid Entry"
ws_input.add_data_validation(dv_frequency)
dv_frequency.add('B22')

# Column widths
ws_input.column_dimensions['A'].width = 30
ws_input.column_dimensions['B'].width = 20
ws_input.column_dimensions['C'].width = 15
ws_input.column_dimensions['D'].width = 15
ws_input.column_dimensions['E'].width = 3
ws_input.column_dimensions['F'].width = 22
ws_input.column_dimensions['G'].width = 15
ws_input.column_dimensions['H'].width = 15

# ============================================================================
# SHEET 3: PDF TEMPLATE
# ============================================================================
ws_pdf = wb.create_sheet("PDF Template")

# This sheet pulls data from Quote Input and formats it for PDF export
# Set print area and formatting

# Company Header
ws_pdf['A1'] = "YOUR COMPANY NAME"
ws_pdf['A1'].font = Font(bold=True, size=20, color="2E75B6")
ws_pdf.merge_cells('A1:F1')

ws_pdf['A2'] = "123 Business Street, City, ST 12345"
ws_pdf['A3'] = "Phone: (555) 123-4567 | Email: info@yourcompany.com"

# Quote Header
ws_pdf['E2'] = "QUOTE"
ws_pdf['E2'].font = Font(bold=True, size=24, color="2E75B6")
ws_pdf.merge_cells('E2:F3')
ws_pdf['E2'].alignment = Alignment(horizontal='right')

ws_pdf['E4'] = "Quote #:"
ws_pdf['F4'] = "='Quote Input'!G3"
ws_pdf['E5'] = "Date:"
ws_pdf['F5'] = "='Quote Input'!G4"
ws_pdf['E6'] = "Valid Until:"
ws_pdf['F6'] = "='Quote Input'!G5"

# Horizontal line
for col in range(1, 7):
    ws_pdf.cell(row=7, column=col).border = Border(bottom=Side(style='medium', color='2E75B6'))

# Client Info
ws_pdf['A9'] = "PREPARED FOR:"
ws_pdf['A9'].font = Font(bold=True, color="2E75B6")

ws_pdf['A10'] = "='Quote Input'!B8"  # Client name
ws_pdf['A10'].font = Font(bold=True, size=12)
ws_pdf['A11'] = "='Quote Input'!B9"  # Contact
ws_pdf['A12'] = "='Quote Input'!B12"  # Address
ws_pdf['A13'] = "='Quote Input'!B10"  # Email
ws_pdf['A14'] = "='Quote Input'!B11"  # Phone

# Facility Details
ws_pdf['D9'] = "FACILITY DETAILS:"
ws_pdf['D9'].font = Font(bold=True, color="2E75B6")

ws_pdf['D10'] = "Square Footage:"
ws_pdf['E10'] = "='Quote Input'!B15"
ws_pdf['E10'].number_format = '#,##0'

ws_pdf['D11'] = "Building Type:"
ws_pdf['E11'] = "='Quote Input'!B16"

ws_pdf['D12'] = "Restrooms:"
ws_pdf['E12'] = "='Quote Input'!B17"

ws_pdf['D13'] = "Breakrooms:"
ws_pdf['E13'] = "='Quote Input'!B18"

ws_pdf['D14'] = "Floors:"
ws_pdf['E14'] = "='Quote Input'!B19"

# Service Summary Header
ws_pdf['A16'] = "SERVICE SUMMARY"
ws_pdf['A16'].font = header_font_white
ws_pdf['A16'].fill = header_fill
ws_pdf.merge_cells('A16:F16')

ws_pdf['A17'] = "Cleaning Frequency:"
ws_pdf['A17'].font = Font(bold=True)
ws_pdf['B17'] = "='Quote Input'!B22"
ws_pdf['D17'] = "Visits per Month:"
ws_pdf['E17'] = "='Quote Input'!G10"

# Standard Services Included
ws_pdf['A19'] = "Standard Services Included:"
ws_pdf['A19'].font = Font(bold=True, color="2E75B6")

services_included = [
    "Vacuum all carpeted areas",
    "Mop and sanitize hard floors",
    "Clean and sanitize all restrooms",
    "Empty trash and replace liners",
    "Dust all accessible surfaces",
    "Clean breakroom surfaces and appliances",
    "Wipe down door handles and light switches",
    "Spot clean glass and mirrors"
]

for i, service in enumerate(services_included):
    ws_pdf.cell(row=20+i, column=1, value=f"  {service}")

# Pricing Section
ws_pdf['A29'] = "PRICING"
ws_pdf['A29'].font = header_font_white
ws_pdf['A29'].fill = header_fill
ws_pdf.merge_cells('A29:F29')

# Pricing table headers
pricing_headers = ["Description", "", "", "Per Visit", "Monthly"]
for col, header in enumerate(pricing_headers, 1):
    cell = ws_pdf.cell(row=30, column=col, value=header)
    cell.font = Font(bold=True)
    cell.border = Border(bottom=Side(style='thin'))

# Pricing rows
ws_pdf['A31'] = "Base Cleaning"
ws_pdf['B31'] = "='Quote Input'!B15"
ws_pdf['B31'].number_format = '#,##0'
ws_pdf['C31'] = "sq ft"
ws_pdf['D31'] = "='Quote Input'!G14"
ws_pdf['D31'].number_format = '$#,##0.00'
ws_pdf['E31'] = "='Quote Input'!G14*'Quote Input'!G10"
ws_pdf['E31'].number_format = '$#,##0.00'

ws_pdf['A32'] = "Restroom Service"
ws_pdf['B32'] = "='Quote Input'!B17"
ws_pdf['C32'] = "restrooms"
ws_pdf['D32'] = "='Quote Input'!G15"
ws_pdf['D32'].number_format = '$#,##0.00'
ws_pdf['E32'] = "='Quote Input'!G15*'Quote Input'!G10"
ws_pdf['E32'].number_format = '$#,##0.00'

ws_pdf['A33'] = "Breakroom Service"
ws_pdf['B33'] = "='Quote Input'!B18"
ws_pdf['C33'] = "breakrooms"
ws_pdf['D33'] = "='Quote Input'!G16"
ws_pdf['D33'].number_format = '$#,##0.00'
ws_pdf['E33'] = "='Quote Input'!G16*'Quote Input'!G10"
ws_pdf['E33'].number_format = '$#,##0.00'

ws_pdf['A34'] = "Additional Floors"
ws_pdf['B34'] = "=MAX(0,'Quote Input'!B19-1)"
ws_pdf['C34'] = "floors"
ws_pdf['D34'] = "='Quote Input'!G17"
ws_pdf['D34'].number_format = '$#,##0.00'
ws_pdf['E34'] = "='Quote Input'!G17*'Quote Input'!G10"
ws_pdf['E34'].number_format = '$#,##0.00'

# Subtotal line
for col in range(1, 6):
    ws_pdf.cell(row=35, column=col).border = Border(top=Side(style='thin'))

ws_pdf['A36'] = "MONTHLY RECURRING TOTAL"
ws_pdf['A36'].font = Font(bold=True, size=12)
ws_pdf['E36'] = "='Quote Input'!G33"
ws_pdf['E36'].number_format = '$#,##0.00'
ws_pdf['E36'].font = Font(bold=True, size=14)

# Add-ons section (if any)
ws_pdf['A38'] = "Add-On Services (if applicable):"
ws_pdf['A38'].font = Font(bold=True, color="2E75B6")
ws_pdf['E38'] = "='Quote Input'!G29"
ws_pdf['E38'].number_format = '$#,##0.00'

ws_pdf['A40'] = "FIRST MONTH TOTAL (with add-ons):"
ws_pdf['A40'].font = Font(bold=True, size=12)
ws_pdf['E40'] = "='Quote Input'!G35"
ws_pdf['E40'].number_format = '$#,##0.00'
ws_pdf['E40'].font = Font(bold=True, size=14, color="2E75B6")

# Terms and Conditions
ws_pdf['A43'] = "TERMS & CONDITIONS"
ws_pdf['A43'].font = Font(bold=True, color="2E75B6")

terms = [
    "Payment due within 15 days of invoice (Net 15)",
    "Services performed during agreed-upon hours",
    "30-day written notice required for cancellation",
    "Price valid for 30 days from quote date",
    "Client to provide access to water and electricity"
]

for i, term in enumerate(terms):
    ws_pdf.cell(row=44+i, column=1, value=f"  {i+1}. {term}")

# Acceptance Section
ws_pdf['A51'] = "ACCEPTANCE"
ws_pdf['A51'].font = Font(bold=True, color="2E75B6")

ws_pdf['A53'] = "Client Signature: _______________________________"
ws_pdf['D53'] = "Date: _______________"

ws_pdf['A55'] = "Print Name: ___________________________________"

ws_pdf['A58'] = "Thank you for considering our services!"
ws_pdf['A58'].font = Font(italic=True, color="666666")

# Column widths for PDF
ws_pdf.column_dimensions['A'].width = 25
ws_pdf.column_dimensions['B'].width = 12
ws_pdf.column_dimensions['C'].width = 12
ws_pdf.column_dimensions['D'].width = 15
ws_pdf.column_dimensions['E'].width = 15
ws_pdf.column_dimensions['F'].width = 15

# Set print area
ws_pdf.print_area = 'A1:F60'
ws_pdf.page_setup.fitToPage = True
ws_pdf.page_setup.fitToWidth = 1
ws_pdf.page_setup.fitToHeight = 1

# ============================================================================
# SAVE THE WORKBOOK
# ============================================================================
output_path = "Commercial_Cleaning_Quote_Tool.xlsx"
wb.save(output_path)
print(f"Quote tool created successfully: {output_path}")
print("\nNext steps:")
print("1. Upload this file to Google Drive")
print("2. Open with Google Sheets")
print("3. Add the Apps Script for PDF generation")
