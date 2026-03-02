"""
Create Excel Analytics Workbook with Proper Structure
Revenue & Settlement Analytics Dashboard
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime

# Create workbook
wb = openpyxl.Workbook()
wb.remove(wb.active)  # Remove default sheet

# Define styles
header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True, size=11)
title_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
title_font = Font(color="FFFFFF", bold=True, size=14)
subheader_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
subheader_font = Font(bold=True, size=10)
kpi_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
kpi_font = Font(bold=True, size=12)
border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# ============================================================================
# 1. RAW_DATA Sheet (Template for imported data)
# ============================================================================
ws_raw = wb.create_sheet("Raw_Data", 0)
ws_raw.sheet_properties.tabColor = "FF0000"

# Headers for raw data
raw_headers = [
    "Order_ID", "Transaction_Date", "Transaction_Amount", "Payment_Method",
    "Bank", "Gateway", "Student_Name", "Vendor_Amount", "Partner_Pricing",
    "Merchant_Pricing", "Edviron_Buying", "Status", "Capture_Status", "ERP_Commission"
]

for col, header in enumerate(raw_headers, 1):
    cell = ws_raw.cell(row=1, column=col, value=header)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border

# Set column widths
widths = [12, 15, 15, 18, 12, 12, 15, 15, 18, 18, 18, 12, 15, 15]
for col, width in enumerate(widths, 1):
    ws_raw.column_dimensions[get_column_letter(col)].width = width

ws_raw.freeze_panes = "A2"

# Add instruction row
instruction_row = 2
for col in range(1, len(raw_headers) + 1):
    cell = ws_raw.cell(row=instruction_row, column=col)
    cell.value = "[Import data here - do not edit raw values]"
    cell.font = Font(italic=True, color="999999", size=9)

# ============================================================================
# 2. CLEAN_DATA Sheet (Cleaned and typed data)
# ============================================================================
ws_clean = wb.create_sheet("Clean_Data", 1)
ws_clean.sheet_properties.tabColor = "FFC000"

clean_headers = raw_headers + [
    "Data_Issue_Flag",
    "Partner_Type", "Partner_Rate",
    "Merchant_Type", "Merchant_Rate",
    "Edviron_Type", "Edviron_Rate"
]

for col, header in enumerate(clean_headers, 1):
    cell = ws_clean.cell(row=1, column=col, value=header)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border

# Set column widths
clean_widths = widths + [20, 14, 12, 14, 12, 14, 12]
for col, width in enumerate(clean_widths, 1):
    ws_clean.column_dimensions[get_column_letter(col)].width = width

ws_clean.freeze_panes = "A2"

# Add sample row with formulas explanation
sample_row = 2
ws_clean.cell(row=sample_row, column=1, value="[Sample data will appear here]")

# ============================================================================
# 3. CALC_MODEL Sheet (All calculated metrics)
# ============================================================================
ws_calc = wb.create_sheet("Calc_Model", 2)
ws_calc.sheet_properties.tabColor = "00B050"

calc_headers = [
    "Order_ID", "Transaction_Amount", "Partner_Pricing_INR", "Merchant_Pricing_INR",
    "Edviron_Buying_INR", "ERP_Revenue", "Edviron_Net_Revenue", "Edviron_Gross_Revenue",
    "Amount_Payable_To_ERP", "Amount_Retained_By_Edviron",
    "Status", "Is_Pending", "ERP_Payable_Outstanding", "Edviron_Risk_Amount",
    "Gateway", "Payment_Method", "Student_Name", "Transaction_Date"
]

for col, header in enumerate(calc_headers, 1):
    cell = ws_calc.cell(row=1, column=col, value=header)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border

# Set column widths
calc_widths = [12, 15, 16, 18, 16, 12, 18, 18, 18, 20, 12, 10, 18, 16, 12, 16, 15, 15]
for col, width in enumerate(calc_widths, 1):
    ws_calc.column_dimensions[get_column_letter(col)].width = width

ws_calc.freeze_panes = "A2"

# Add formula guide
guide_row = 2
ws_calc.cell(row=guide_row, column=1, value="[Formulas will calculate here from Clean_Data]")

# ============================================================================
# 4. REPORTS Sheet (Summary reports using formulas)
# ============================================================================
ws_reports = wb.create_sheet("Reports", 3)
ws_reports.sheet_properties.tabColor = "FF6600"

# Add report sections with headers
current_row = 1

# Report 1: Daily/Monthly Revenue Summary
title_cell = ws_reports.cell(row=current_row, column=1, value="DAILY/MONTHLY REVENUE SUMMARY")
title_cell.fill = title_fill
title_cell.font = title_font
ws_reports.merge_cells(f'A{current_row}:J{current_row}')
current_row += 2

headers_summary = ["Date", "Total_Txns", "GMV", "ERP_Revenue", "Edviron_Net", "Edviron_Gross", "Pending_Exposure", "Unique_Users"]
for col, header in enumerate(headers_summary, 1):
    cell = ws_reports.cell(row=current_row, column=col, value=header)
    cell.fill = subheader_fill
    cell.font = subheader_font
    cell.border = border
current_row += 1

# Add sample data instruction
ws_reports.cell(row=current_row, column=1, value="[PivotTable or SUMIF data will appear here]")
current_row += 4

# Report 2: Partner-wise Performance
title_cell = ws_reports.cell(row=current_row, column=1, value="PARTNER-WISE PERFORMANCE")
title_cell.fill = title_fill
title_cell.font = title_font
ws_reports.merge_cells(f'A{current_row}:J{current_row}')
current_row += 2

headers_partner = ["Partner/ERP", "Transactions", "GMV", "ERP_Revenue", "Edviron_Net", "Avg_Take_Rate_%"]
for col, header in enumerate(headers_partner, 1):
    cell = ws_reports.cell(row=current_row, column=col, value=header)
    cell.fill = subheader_fill
    cell.font = subheader_font
    cell.border = border
current_row += 1

ws_reports.cell(row=current_row, column=1, value="[Partner breakdown will appear here]")
current_row += 4

# Report 3: Gateway & Payment Method Analysis
title_cell = ws_reports.cell(row=current_row, column=1, value="GATEWAY & PAYMENT METHOD ANALYSIS")
title_cell.fill = title_fill
title_cell.font = title_font
ws_reports.merge_cells(f'A{current_row}:J{current_row}')
current_row += 2

headers_gateway = ["Gateway/Method", "Volume", "GMV", "Revenue", "Success_Rate_%"]
for col, header in enumerate(headers_gateway, 1):
    cell = ws_reports.cell(row=current_row, column=col, value=header)
    cell.fill = subheader_fill
    cell.font = subheader_font
    cell.border = border
current_row += 1

ws_reports.cell(row=current_row, column=1, value="[Gateway analysis will appear here]")
current_row += 4

# Report 4: Pending vs Settled Exposure
title_cell = ws_reports.cell(row=current_row, column=1, value="PENDING VS SETTLED EXPOSURE REPORT")
title_cell.fill = title_fill
title_cell.font = title_font
ws_reports.merge_cells(f'A{current_row}:J{current_row}')
current_row += 2

headers_exposure = ["Partner", "Capture_Pending_Cnt", "Capture_Pending_Amt", "ERP_Outstanding", "Edviron_Risk"]
for col, header in enumerate(headers_exposure, 1):
    cell = ws_reports.cell(row=current_row, column=col, value=header)
    cell.fill = subheader_fill
    cell.font = subheader_font
    cell.border = border

# Set column widths for reports
for col in range(1, 11):
    ws_reports.column_dimensions[get_column_letter(col)].width = 16

# ============================================================================
# 5. DASHBOARD Sheet (Interactive KPI Dashboard)
# ============================================================================
ws_dashboard = wb.create_sheet("Dashboard", 4)
ws_dashboard.sheet_properties.tabColor = "0070C0"

# Title
title_cell = ws_dashboard.cell(row=1, column=1, value="EDVIRON REVENUE & SETTLEMENT ANALYTICS DASHBOARD")
title_cell.fill = title_fill
title_cell.font = title_font
ws_dashboard.merge_cells('A1:H1')
ws_dashboard.row_dimensions[1].height = 25

# Add date and filter info
ws_dashboard.cell(row=2, column=1, value="Report Generated:")
ws_dashboard.cell(row=2, column=2, value=datetime.now().strftime("%Y-%m-%d %H:%M"))
ws_dashboard.cell(row=3, column=1, value="Status: Active")

# KPI Section Header
current_row = 5
kpi_header = ws_dashboard.cell(row=current_row, column=1, value="KEY PERFORMANCE INDICATORS (KPIs)")
kpi_header.fill = subheader_fill
kpi_header.font = subheader_font
ws_dashboard.merge_cells(f'A{current_row}:H{current_row}')
current_row += 1

# Create 8 KPI tiles (2 rows x 4 columns)
kpi_titles = [
    "Total Transactions",
    "Total GMV (₹)",
    "ERP Revenue (₹)",
    "Edviron Net Revenue (₹)",
    "Edviron Gross Revenue (₹)",
    "Pending Exposure (₹)",
    "Unique Users",
    "Avg Payment Frequency"
]

kpi_row = current_row
kpi_col = 1

for idx, kpi_title in enumerate(kpi_titles):
    if idx > 0 and idx % 4 == 0:
        kpi_row += 4
        kpi_col = 1
    
    # KPI Title
    title_cell = ws_dashboard.cell(row=kpi_row, column=kpi_col, value=kpi_title)
    title_cell.font = Font(bold=True, size=10)
    ws_dashboard.merge_cells(f'{get_column_letter(kpi_col)}{kpi_row}:{get_column_letter(kpi_col+1)}{kpi_row}')
    
    # KPI Value
    value_cell = ws_dashboard.cell(row=kpi_row+1, column=kpi_col, value=f"[KPI {idx+1}]")
    value_cell.fill = kpi_fill
    value_cell.font = kpi_font
    ws_dashboard.merge_cells(f'{get_column_letter(kpi_col)}{kpi_row+1}:{get_column_letter(kpi_col+1)}{kpi_row+1}')
    ws_dashboard.row_dimensions[kpi_row+1].height = 30
    
    kpi_col += 2

# Filters Section
current_row = kpi_row + 5
filter_header = ws_dashboard.cell(row=current_row, column=1, value="FILTERS & CONTROLS")
filter_header.fill = subheader_fill
filter_header.font = subheader_font
ws_dashboard.merge_cells(f'A{current_row}:H{current_row}')
current_row += 1

filters = [
    "Date Range: [Timeline Slicer]",
    "Partner/ERP: [Dropdown/Slicer]",
    "Gateway: [Dropdown/Slicer]",
    "Payment Method: [Dropdown/Slicer]"
]

for filter_text in filters:
    ws_dashboard.cell(row=current_row, column=1, value=filter_text)
    current_row += 1

# Charts section
current_row += 1
chart_header = ws_dashboard.cell(row=current_row, column=1, value="CHARTS & VISUALIZATIONS")
chart_header.fill = subheader_fill
chart_header.font = subheader_font
ws_dashboard.merge_cells(f'A{current_row}:H{current_row}')
current_row += 1

charts = [
    "1. Revenue Split (Edviron vs ERP) - Pie Chart",
    "2. Time Trend (Monthly) - Line Chart",
    "3. Gateway Contribution - Column Chart",
    "4. Payment Method Mix - Pie Chart"
]

for chart_text in charts:
    ws_dashboard.cell(row=current_row, column=1, value=chart_text)
    current_row += 1

ws_dashboard.column_dimensions['A'].width = 25
ws_dashboard.column_dimensions['B'].width = 25

# ============================================================================
# 6. ASSUMPTIONS_NOTES Sheet (Documentation)
# ============================================================================
ws_notes = wb.create_sheet("Assumptions_Notes", 5)
ws_notes.sheet_properties.tabColor = "92D050"

ws_notes.column_dimensions['A'].width = 120

# Title
title_cell = ws_notes.cell(row=1, column=1, value="REVENUE LOGIC & ASSUMPTIONS DOCUMENTATION")
title_cell.fill = title_fill
title_cell.font = title_font
ws_notes.row_dimensions[1].height = 20

current_row = 3

# Add sections
sections = [
    ("1. PRICING CONVERSION LOGIC", [
        "• Flat Pricing: Applied as fixed ₹ amount per transaction",
        "• Percentage Pricing: Applied as % of Transaction Amount",
        "• Formula: INR_Value = IF(Type='FLAT', Rate, TransAmount * Rate / 100)",
        ""
    ]),
    ("2. REVENUE DEFINITIONS", [
        "• ERP Revenue = Merchant_Pricing_INR - Partner_Pricing_INR",
        "• Edviron Net Revenue = Partner_Pricing_INR - Edviron_Buying_INR",
        "• Edviron Gross Revenue = ERP_Revenue + Edviron_Net_Revenue",
        ""
    ]),
    ("3. SETTLEMENT LOGIC", [
        "• Amount Payable to ERP = ERP_Revenue (or ERP Commission if provided)",
        "• Amount Retained by Edviron = Edviron_Net_Revenue",
        "• Gateway settles entire Gross Amount to Edviron",
        "• Edviron later settles ERP's share based on ERP_Revenue",
        ""
    ]),
    ("4. PENDING vs SETTLED EXPOSURE", [
        "• Is_Pending = 1 if Status='PENDING' OR Capture Status indicates pending",
        "• ERP_Payable_Outstanding = IF(Is_Pending, ERP_Revenue, 0)",
        "• Edviron_Risk_Amount = IF(Is_Pending, Transaction_Amount, 0)",
        ""
    ]),
    ("5. DATA QUALITY FLAGS", [
        "• Missing Transaction Amount → Cannot compute % pricing",
        "• Negative ERP Revenue → Merchant pricing < Partner pricing",
        "• Negative Edviron Net Revenue → Partner pricing < Edviron buying",
        "• Duplicate Order IDs → Data quality issue",
        "• All flags tracked in Data_Issue_Flag column",
        ""
    ]),
    ("6. DASHBOARD DESIGN RATIONALE", [
        "• 8 KPIs cover: Volume, GMV, Revenue splits, Exposure, Users",
        "• 4 Charts show: Revenue composition, Time trend, Gateway split, Payment method split",
        "• 4 Filters enable: Date selection, Partner filter, Gateway filter, Payment method filter",
        "• All charts connected to slicers for dynamic filtering",
        ""
    ]),
    ("7. KEY ASSUMPTIONS (VERIFY WITH BUSINESS)", [
        "• % Pricing is applied on Transaction Amount (not other bases)",
        "• ERP Commission field (if available) represents actual payable",
        "• Status='PENDING' indicates unsettled transactions",
        "• All amounts in INR",
        "• One Student_Name may have multiple transactions (frequency tracked separately)",
        ""
    ]),
]

for section_title, content in sections:
    # Section header
    section_cell = ws_notes.cell(row=current_row, column=1, value=section_title)
    section_cell.fill = subheader_fill
    section_cell.font = subheader_font
    ws_notes.row_dimensions[current_row].height = 16
    current_row += 1
    
    # Section content
    for line in content:
        ws_notes.cell(row=current_row, column=1, value=line)
        ws_notes.row_dimensions[current_row].height = 14
        current_row += 1

# Save workbook
output_path = r"c:\Users\mr\OneDrive\Attachments\Desktop\Edviron Revenue & Settlement Analytics\Revenue_Analytics.xlsx"
wb.save(output_path)
print(f"✓ Workbook created successfully: {output_path}")
print(f"✓ Sheets created: {', '.join([sheet.title for sheet in wb.sheetnames])}")
