"""
Generate Sample Transaction Data for Testing
Edviron Revenue & Settlement Analytics
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import datetime, timedelta
import random

# Create workbook
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Sample_Data"

# Sample data parameters
num_rows = 100
start_date = datetime(2026, 2, 1)
gateways = ["Razorpay", "PayU", "Instamojo", "Paytm"]
payment_methods = ["Credit Card", "Debit Card", "UPI", "Wallet", "NetBanking"]
banks = ["HDFC", "ICICI", "Axis", "SBI", "IDBI"]
statuses = ["SUCCESS", "PENDING", "FAILED"]
capture_statuses = ["CAPTURED", "CAPTURE_PENDING", "NOT_CAPTURED"]
erps = ["ERP_Partner_A", "ERP_Partner_B", "ERP_Partner_C"]

# Headers
headers = [
    "Order_ID", "Transaction_Date", "Transaction_Amount", "Payment_Method",
    "Bank", "Gateway", "Student_Name", "Vendor_Amount", "Partner_Pricing",
    "Merchant_Pricing", "Edviron_Buying", "Status", "Capture_Status", "ERP_Commission"
]

# Add headers with styling
header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True, size=11)
border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

for col, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border

# Generate sample data
random.seed(42)  # For reproducibility
student_names = [f"Student_{i}" for i in range(1, 21)]

for row in range(2, num_rows + 2):
    # Order ID
    order_id = f"ORD_{(row-1):05d}"
    
    # Transaction Date
    days_offset = random.randint(0, 29)
    trans_date = start_date + timedelta(days=days_offset)
    
    # Transaction Amount (1000 to 50000)
    trans_amount = random.choice([1000, 2000, 3000, 5000, 7500, 10000, 15000, 20000, 50000])
    
    # Payment Method
    payment_method = random.choice(payment_methods)
    
    # Bank
    bank = random.choice(banks)
    
    # Gateway
    gateway = random.choice(gateways)
    
    # Student Name
    student_name = random.choice(student_names)
    
    # Vendor Amount (95-100% of transaction)
    vendor_amount = trans_amount * random.uniform(0.95, 1.00)
    
    # Partner Pricing (Flat or %)
    # Examples: "50" (flat), "1.5%" (percent)
    if random.random() > 0.5:
        partner_pricing = random.choice([25, 50, 75, 100, 150])  # Flat
    else:
        partner_pricing = f"{random.choice([0.5, 1.0, 1.5, 2.0])}%"  # Percent
    
    # Merchant Pricing (Flat or %)
    if random.random() > 0.5:
        merchant_pricing = random.choice([75, 100, 150, 200, 250])  # Flat
    else:
        merchant_pricing = f"{random.choice([1.0, 1.5, 2.0, 2.5, 3.0])}%"  # Percent
    
    # Edviron Buying (Flat or %)
    if random.random() > 0.5:
        edviron_buying = random.choice([10, 15, 20, 25])  # Flat
    else:
        edviron_buying = f"{random.choice([0.25, 0.5, 0.75, 1.0])}%"  # Percent
    
    # Status
    status = random.choice(statuses)
    
    # Capture Status (depends on Status)
    if status == "SUCCESS":
        capture_status = "CAPTURED"
    elif status == "PENDING":
        capture_status = "CAPTURE_PENDING"
    else:
        capture_status = "NOT_CAPTURED"
    
    # ERP Commission (1-3% of transaction)
    erp_commission = trans_amount * random.uniform(0.01, 0.03)
    
    # Write row data
    ws.cell(row=row, column=1, value=order_id)
    ws.cell(row=row, column=2, value=trans_date)
    ws.cell(row=row, column=3, value=trans_amount)
    ws.cell(row=row, column=4, value=payment_method)
    ws.cell(row=row, column=5, value=bank)
    ws.cell(row=row, column=6, value=gateway)
    ws.cell(row=row, column=7, value=student_name)
    ws.cell(row=row, column=8, value=vendor_amount)
    ws.cell(row=row, column=9, value=partner_pricing)
    ws.cell(row=row, column=10, value=merchant_pricing)
    ws.cell(row=row, column=11, value=edviron_buying)
    ws.cell(row=row, column=12, value=status)
    ws.cell(row=row, column=13, value=capture_status)
    ws.cell(row=row, column=14, value=erp_commission)
    
    # Format date column
    ws.cell(row=row, column=2).number_format = 'YYYY-MM-DD'
    
    # Format currency columns
    for col in [3, 8, 14]:
        ws.cell(row=row, column=col).number_format = '₹ #,##0.00'
    
    # Apply border
    for col in range(1, 15):
        ws.cell(row=row, column=col).border = border

# Set column widths
widths = [15, 15, 15, 18, 12, 12, 15, 15, 15, 18, 15, 12, 18, 15]
for col, width in enumerate(widths, 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width

ws.freeze_panes = "A2"

# Add instructions sheet
ws_instructions = wb.create_sheet("Instructions")
ws_instructions.column_dimensions['A'].width = 100

instructions = [
    ("SAMPLE DATA STRUCTURE", [
        "This sheet contains 100 sample transactions for testing.",
        "",
        "Column Definitions:",
        "• Order_ID: Unique transaction identifier",
        "• Transaction_Date: When the transaction occurred",
        "• Transaction_Amount: Total amount in INR",
        "• Payment_Method: How the payment was made",
        "• Bank: Which bank processed the transaction",
        "• Gateway: Payment gateway used",
        "• Student_Name: Customer identifier",
        "• Vendor_Amount: Amount credited to vendor",
        "• Partner_Pricing: Commission to Partner (Flat ₹ or %)",
        "• Merchant_Pricing: Commission to Merchant (Flat ₹ or %)",
        "• Edviron_Buying: What Edviron buys from Partner (Flat ₹ or %)",
        "• Status: Transaction status (SUCCESS, PENDING, FAILED)",
        "• Capture_Status: Payment capture status",
        "• ERP_Commission: Commission owed to ERP",
        "",
        "Data Characteristics:",
        "• Date range: 2026-02-01 to 2026-02-29",
        "• 100 transactions across 4 gateways and 5 payment methods",
        "• 20 unique students with varying transaction frequency",
        "• Mix of SUCCESS, PENDING, and FAILED transactions",
        "• Pricing in both Flat and Percentage formats",
        "• Realistic margins between pricing layers",
        "",
        "Next Steps:",
        "1. Copy this Sample_Data sheet to your Revenue_Analytics.xlsx",
        "2. Rename it to Raw_Data",
        "3. Follow the IMPLEMENTATION_ROADMAP.md for formulas",
        "4. Build Clean_Data, Calc_Model, Reports, and Dashboard sheets",
        "",
        "Testing Checklist:",
        "✓ All formulas calculate without errors",
        "✓ Revenue totals match across sheets",
        "✓ Slicers filter correctly",
        "✓ KPIs update dynamically",
        "✓ Charts respond to filter changes",
    ]),
]

current_row = 2
for section_title, content in instructions:
    # Section header
    section_cell = ws_instructions.cell(row=current_row, column=1, value=section_title)
    section_cell.font = Font(bold=True, size=12, color="FFFFFF")
    section_cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    ws_instructions.row_dimensions[current_row].height = 18
    current_row += 1
    
    # Section content
    for line in content:
        ws_instructions.cell(row=current_row, column=1, value=line)
        ws_instructions.row_dimensions[current_row].height = 14
        current_row += 1

# Save workbook
output_path = r"c:\Users\mr\OneDrive\Attachments\Desktop\Edviron Revenue & Settlement Analytics\Sample_Transaction_Data.xlsx"
wb.save(output_path)
print(f"✓ Sample data file created: {output_path}")
print(f"✓ Contains {num_rows} sample transactions")
print(f"✓ Ready to be copied to Revenue_Analytics.xlsx as Raw_Data")
