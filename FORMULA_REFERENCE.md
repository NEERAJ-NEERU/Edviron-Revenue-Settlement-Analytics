# FORMULA REFERENCE GUIDE
## Edviron Revenue & Settlement Analytics

---

## 1. DATA CLEANING FORMULAS (Clean_Data Sheet)

### Flag Missing or Invalid Data
```excel
=IF(ISBLANK(B2), "Missing Amount", 
   IF(ISBLANK(C2), "Missing Partner Pricing",
   IF(ISBLANK(D2), "Missing Merchant Pricing", "")))
```

### Extract Pricing Type (Flat vs Percent)
If pricing column has format like "500" or "2.5%" or "0.025":

```excel
# For Partner_Pricing_Type
=IF(ISERROR(FIND("%", C2)), "FLAT", "PERCENT")

# For Partner_Pricing_Rate (extract numeric value)
=IF(FIND("%", C2)>0, VALUE(LEFT(C2, FIND("%", C2)-1)), VALUE(C2))
```

Alternative (if pricing is in separate value field):
```excel
=TRIM(C2)  # Just clean up spacing
```

---

## 2. PRICING CONVERSION TO INR (Calc_Model Sheet)

### Convert Partner Pricing to INR
Assumes: Clean_Data!E:E = Type, Clean_Data!F:F = Rate, Column B = Transaction_Amount

```excel
=IF(Clean_Data!E2="FLAT", 
    Clean_Data!F2, 
    B2 * Clean_Data!F2 / 100)
```

**For named ranges (recommended):**
```excel
=IF([@Partner_Type]="FLAT", 
    [@Partner_Rate], 
    [@Transaction_Amount] * [@Partner_Rate] / 100)
```

### Convert Merchant Pricing to INR
```excel
=IF([@Merchant_Type]="FLAT", 
    [@Merchant_Rate], 
    [@Transaction_Amount] * [@Merchant_Rate] / 100)
```

### Convert Edviron Buying to INR
```excel
=IF([@Edviron_Type]="FLAT", 
    [@Edviron_Rate], 
    [@Transaction_Amount] * [@Edviron_Rate] / 100)
```

---

## 3. REVENUE METRICS (Calc_Model Sheet)

### ERP Revenue
Definition: Merchant Pricing INR - Partner Pricing INR

```excel
=E2 - D2
```

Or with named ranges:
```excel
=[@Merchant_Pricing_INR] - [@Partner_Pricing_INR]
```

**Business interpretation**: How much ERP makes from this transaction.

---

### Edviron Net Revenue
Definition: Partner Pricing INR - Edviron Buying INR

```excel
=D2 - F2
```

Or with named ranges:
```excel
=[@Partner_Pricing_INR] - [@Edviron_Buying_INR]
```

**Business interpretation**: How much Edviron makes from its involvement (net of what it buys from partner).

---

### Edviron Gross Revenue
Definition: ERP Revenue + Edviron Net Revenue

```excel
=G2 + H2
```

Or with named ranges:
```excel
=[@ERP_Revenue] + [@Edviron_Net_Revenue]
```

**Business interpretation**: Total value generated from the transaction.

---

## 4. SETTLEMENT & EXPOSURE LOGIC (Calc_Model Sheet)

### Amount Payable to ERP
Option 1: Based on calculated ERP Revenue
```excel
=G2  # or =[@ERP_Revenue]
```

Option 2: Based on ERP Commission field (if provided, use this)
```excel
=M2  # Assuming ERP_Commission in column M
```

**Choose ONE approach and document your choice in Assumptions_Notes sheet.**

---

### Amount Retained by Edviron
```excel
=H2  # or =[@Edviron_Net_Revenue]
```

**Business interpretation**: This is what Edviron keeps.

---

### Is Pending (Flag)
Definition: 1 if transaction is still pending settlement, 0 otherwise

```excel
=IF(OR(L2="PENDING", M2="PENDING"), 1, 0)
```

Or with status mapping:
```excel
=IF(OR([@Status]="PENDING", [@Capture_Status]="PENDING", [@Capture_Status]="CAPTURE_PENDING"), 1, 0)
```

---

### ERP Payable Outstanding
Definition: Only count as outstanding if transaction is still pending

```excel
=IF(I2=1, G2, 0)
```

Or with named ranges:
```excel
=IF([@Is_Pending]=1, [@Amount_Payable_To_ERP], 0)
```

**Business interpretation**: How much ERP is waiting to receive (not yet settled).

---

### Edviron Risk Amount
Definition: Full transaction amount at risk if pending

```excel
=IF(I2=1, B2, 0)
```

Or with named ranges:
```excel
=IF([@Is_Pending]=1, [@Transaction_Amount], 0)
```

**Business interpretation**: Money in flight that hasn't been settled yet.

---

## 5. KPI CALCULATIONS (Dashboard Sheet)

### Total Transactions
```excel
=COUNTA(Calc_Model!A:A) - 1  # Excludes header
```

Or with structured references:
```excel
=COUNTA(Calc_Model[Order_ID])
```

---

### Total GMV (Gross Merchandise Value)
```excel
=SUM(Calc_Model!B:B)
```

Or with structured references:
```excel
=SUM(Calc_Model[Transaction_Amount])
```

---

### Total ERP Revenue
```excel
=SUM(Calc_Model!G:G)
```

Or with structured references:
```excel
=SUM(Calc_Model[ERP_Revenue])
```

---

### Total Edviron Net Revenue
```excel
=SUM(Calc_Model!H:H)
```

Or with structured references:
```excel
=SUM(Calc_Model[Edviron_Net_Revenue])
```

---

### Total Edviron Gross Revenue
```excel
=SUM(Calc_Model!I:I)
```

Or with structured references:
```excel
=SUM(Calc_Model[Edviron_Gross_Revenue])
```

**Verification**: Should equal ERP Revenue + Edviron Net Revenue.

---

### Total Pending Exposure
```excel
=SUM(Calc_Model!N:N)
```

Or with structured references:
```excel
=SUM(Calc_Model[Edviron_Risk_Amount])
```

---

### Unique Users
```excel
=SUMPRODUCT(1/COUNTIF(Calc_Model!R:R, Calc_Model!R:R&""))
```

Better approach (avoiding blank issues):
```excel
=SUMPRODUCT((Calc_Model[Student_Name]<>"")/COUNTIF(Calc_Model[Student_Name], Calc_Model[Student_Name]&""))
```

Or simpler (if using Pivot):
```excel
=COUNTA(UNIQUE(Calc_Model[Student_Name]))  # Excel 365+ only
```

---

### Average Payment Frequency
Definition: Total transactions ÷ Unique users

```excel
=COUNTA(Calc_Model[Order_ID]) / SUMPRODUCT((Calc_Model[Student_Name]<>"")/COUNTIF(Calc_Model[Student_Name], Calc_Model[Student_Name]&""))
```

---

## 6. REPORT FORMULAS (Reports Sheet)

### Daily Revenue Summary using SUMIF
Assumes your data has a date column (Q) in Calc_Model

```excel
# Total Transactions for a Date
=SUMPRODUCT((Calc_Model[Transaction_Date]=A2)*1)

# GMV for a Date
=SUMIF(Calc_Model[Transaction_Date], A2, Calc_Model[Transaction_Amount])

# ERP Revenue for a Date
=SUMIF(Calc_Model[Transaction_Date], A2, Calc_Model[ERP_Revenue])

# Edviron Net Revenue for a Date
=SUMIF(Calc_Model[Transaction_Date], A2, Calc_Model[Edviron_Net_Revenue])

# Unique Users for a Date
=SUMPRODUCT((Calc_Model[Transaction_Date]=A2) / COUNTIFS(Calc_Model[Student_Name], Calc_Model[Student_Name], Calc_Model[Transaction_Date], A2))
```

---

### Partner-wise Summary
Assumes Gateway/Partner in column O

```excel
# Transactions by Gateway
=COUNTIF(Calc_Model[Gateway], A2)

# Revenue by Gateway
=SUMIF(Calc_Model[Gateway], A2, Calc_Model[ERP_Revenue])

# Average Take Rate
=AVERAGEIF(Calc_Model[Gateway], A2, Calc_Model[ERP_Revenue]) / AVERAGEIF(Calc_Model[Gateway], A2, Calc_Model[Transaction_Amount])
```

---

### Pending vs Settled Exposure
```excel
# Capture Pending Count
=SUMPRODUCT((Calc_Model[Gateway]=A2)*(Calc_Model[Is_Pending]=1)*1)

# Capture Pending Amount
=SUMIF(Calc_Model[Gateway], A2, Calc_Model[Edviron_Risk_Amount])

# ERP Outstanding
=SUMIF(Calc_Model[Gateway], A2, Calc_Model[ERP_Payable_Outstanding])
```

---

## 7. ERROR HANDLING FORMULAS

### Safe Division (avoid #DIV/0!)
```excel
# Instead of: =A/B
# Use:
=IFERROR(A/B, 0)

# Or with error message:
=IFERROR(A/B, "N/A")
```

### Safe VLOOKUP
```excel
=IFERROR(VLOOKUP(lookup_value, table, col_index, FALSE), "Not Found")
```

### Safe Unique Count with Blanks
```excel
=SUMPRODUCT((Calc_Model[Student_Name]<>"") / COUNTIFS(Calc_Model[Student_Name], Calc_Model[Student_Name], Calc_Model[Student_Name], "<>"))
```

---

## 8. SLICER INTEGRATION FORMULAS

When using slicers, you need GETPIVOTDATA or FILTER function:

### Get Filtered Value from PivotTable
```excel
=GETPIVOTDATA("Sum of ERP_Revenue", Reports!$A$3, 
              "Gateway", Dashboard!$B$10)
```

**Better approach**: Use PivotCharts connected to slicers (automatic filtering).

### Alternative: FILTER function (Excel 365+)
```excel
=SUM(FILTER(Calc_Model[ERP_Revenue], 
            Calc_Model[Gateway]="Razorpay",
            Calc_Model[Status]="SUCCESS"))
```

---

## 9. FORMATTING & DISPLAY FORMULAS

### Format Amount as Currency
```excel
# In cell formula:
=TEXT(A2, "₹ #,##0.00")

# Number format directly: ₹ #,##0.00
```

### Format Percentage with 2 Decimals
```excel
# In formula:
=TEXT(A2/B2, "0.00%")

# Number format directly: 0.00%
```

### Format Large Numbers with K/M
```excel
=IF(A2>=1000000, TEXT(A2/1000000, "0.00") & "M",
   IF(A2>=1000, TEXT(A2/1000, "0.00") & "K", A2))
```

---

## 10. COMMON PITFALLS & SOLUTIONS

### Pitfall 1: Negative Margins
**Issue**: Merchant_Pricing_INR < Partner_Pricing_INR

**Solution**: Add validation
```excel
=IF(E2-D2 < 0, "⚠ NEGATIVE", E2-D2)
```

---

### Pitfall 2: Inconsistent Date Format
**Issue**: Dates as text vs date values

**Solution**: Normalize dates
```excel
=IF(ISNUMBER(B2), B2, DATEVALUE(B2))
```

---

### Pitfall 3: Percentage Calculations
**Issue**: 0.5% entered as "0.005" vs "0.5%"

**Solution**: Standardize in Clean_Data
```excel
=IF(C2>1, C2/100, C2)  # If value > 1, assume it's entered as whole %
```

---

## 11. QUICK REFERENCE SUMMARY

| Metric | Formula | Where |
|--------|---------|-------|
| Partner_Pricing_INR | IF(Type="FLAT", Rate, Amount*Rate/100) | Calc_Model, Col D |
| Merchant_Pricing_INR | IF(Type="FLAT", Rate, Amount*Rate/100) | Calc_Model, Col E |
| Edviron_Buying_INR | IF(Type="FLAT", Rate, Amount*Rate/100) | Calc_Model, Col F |
| ERP_Revenue | Merchant_INR - Partner_INR | Calc_Model, Col G |
| Edviron_Net_Revenue | Partner_INR - Edviron_INR | Calc_Model, Col H |
| Edviron_Gross_Revenue | ERP_Revenue + Edviron_Net_Revenue | Calc_Model, Col I |
| Is_Pending | IF(OR(Status="PENDING", Capture="PENDING"), 1, 0) | Calc_Model, Col L |
| Total Transactions | COUNTA(Order_ID) | Dashboard |
| Total GMV | SUM(Transaction_Amount) | Dashboard |
| Pending Exposure | SUM(Edviron_Risk_Amount) | Dashboard |
| Unique Users | SUMPRODUCT(1/COUNTIF(...)) | Dashboard |

---

**All formulas use Excel 2019+ syntax. Adjust for your specific column letters and sheet names.**

**Remember**: Always test formulas on sample data first before applying to entire dataset!
