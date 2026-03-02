# Edviron Revenue & Settlement Analytics - Project Plan

## Workbook Structure (Revenue_Analytics.xlsm)

### 1. Raw_Data Sheet
- Original imported transaction data (no edits)
- Columns: Order ID, Transaction Amount, Payment Method, Bank, Gateway, Student Name, Vendor Amount, Partner Pricing, Merchant Pricing, Edviron Buying, Status, Capture Status, ERP Commission
- Audit trail for all calculations

### 2. Clean_Data Sheet
- Cleaned and typed data
- Added columns:
  - `Data_Issue_Flag` (Missing Amount, Missing Pricing, Unknown Gateway, etc.)
  - `Partner_Pricing_Type` (FLAT or PERCENT)
  - `Partner_Pricing_Rate` (numeric)
  - `Merchant_Pricing_Type` (FLAT or PERCENT)
  - `Merchant_Pricing_Rate` (numeric)
  - `Edviron_Buying_Type` (FLAT or PERCENT)
  - `Edviron_Buying_Rate` (numeric)

### 3. Calc_Model Sheet
- All computed financial metrics
- Columns:
  - `Partner_Pricing_INR` = IF(Type="FLAT", Rate, Amount*Rate/100)
  - `Merchant_Pricing_INR` = IF(Type="FLAT", Rate, Amount*Rate/100)
  - `Edviron_Buying_INR` = IF(Type="FLAT", Rate, Amount*Rate/100)
  - `ERP_Revenue` = Merchant_Pricing_INR - Partner_Pricing_INR
  - `Edviron_Net_Revenue` = Partner_Pricing_INR - Edviron_Buying_INR
  - `Edviron_Gross_Revenue` = ERP_Revenue + Edviron_Net_Revenue
  - `Amount_Payable_To_ERP` = ERP_Revenue
  - `Amount_Retained_By_Edviron` = Edviron_Net_Revenue
  - `Is_Pending` = IF(Status="PENDING" OR CapturePending, 1, 0)
  - `ERP_Payable_Outstanding` = IF(Is_Pending, Amount_Payable_To_ERP, 0)
  - `Edviron_Risk_Amount` = IF(Is_Pending, Transaction_Amount, 0)

### 4. Reports Sheet
- PivotTables and supporting summaries:
  - Daily/Weekly/Monthly Revenue Summary
  - Partner-wise Performance
  - Gateway & Payment Method Analysis
  - Pending vs Settled Exposure Report

### 5. Dashboard Sheet
- Interactive visual dashboard with:
  - KPI Tiles (8 required):
    - Total Transactions
    - Total GMV
    - ERP Revenue
    - Edviron Net Revenue
    - Edviron Gross Revenue
    - Pending Exposure
    - Unique Users
    - Frequency of payment by same user
  - Charts:
    - Revenue Split (Edviron vs ERP) - Pie/Donut
    - Time Trend - Line Chart
    - Gateway Contribution - Column Chart
    - Payment Method Mix - Pie Chart
  - Mandatory Slicers:
    - Date Range (Timeline)
    - Partner/ERP
    - Gateway
    - Payment Method

### 6. Assumptions_Notes Sheet
- Revenue Logic Explanation
- Pricing Conversion Assumptions
- Settlement Logic Interpretation
- Dashboard Design Rationale
- Data Limitations & Flags

## Key Financial Formulas

### Pricing Conversion (Flat vs %)
```
Partner_Pricing_INR = IF(Partner_Type="FLAT", Partner_Rate, Transaction_Amount*Partner_Rate/100)
Merchant_Pricing_INR = IF(Merchant_Type="FLAT", Merchant_Rate, Transaction_Amount*Merchant_Rate/100)
Edviron_Buying_INR = IF(Edviron_Type="FLAT", Edviron_Rate, Transaction_Amount*Edviron_Rate/100)
```

### Revenue Metrics
```
ERP_Revenue = Merchant_Pricing_INR - Partner_Pricing_INR
Edviron_Net_Revenue = Partner_Pricing_INR - Edviron_Buying_INR
Edviron_Gross_Revenue = ERP_Revenue + Edviron_Net_Revenue
```

### Settlement & Exposure
```
Amount_Payable_To_ERP = ERP_Revenue
Amount_Retained_By_Edviron = Edviron_Net_Revenue
ERP_Payable_Outstanding = IF(Is_Pending, Amount_Payable_To_ERP, 0)
Edviron_Risk_Amount = IF(Is_Pending, Transaction_Amount, 0)
```

## VBA Automation (Optional but Valuable)
- Refresh Dashboard button - clears and rebuilds all pivot tables
- Export Summary Report - exports dashboard KPIs to PDF
- Exception flagging - highlights negative margins, duplicates, missing data

## Timeline
- Workbook creation & structure: 30 min
- Data cleaning & normalization: 1 hour
- Revenue calculations: 45 min
- Reports & PivotTables: 1 hour
- Dashboard building: 1.5 hours
- VBA automation: 45 min
- Documentation & testing: 45 min
- **Total: ~6-7 hours**

---

**Status**: Template Ready - Awaiting actual dataset to populate
