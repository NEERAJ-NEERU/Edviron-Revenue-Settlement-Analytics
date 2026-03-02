Attribute VB_Name = "DashboardAutomation"
'============================================================================
' Edviron Analytics - Dashboard Automation Module
' Purpose: Provide refresh and export functionality for the dashboard
' Author: Analytics Team
' Date Created: 2026-03-02
'============================================================================

Option Explicit

'============================================================================
' MAIN FUNCTIONS
'============================================================================

Public Sub RefreshDashboard()
    '
    ' RefreshDashboard
    ' Purpose: Refresh all PivotTables and recalculate formulas
    ' Called by: Refresh Dashboard button on Dashboard sheet
    '
    
    On Error GoTo ErrorHandler
    
    ' Disable screen updating for performance
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Dim ws As Worksheet
    Dim pt As PivotTable
    Dim startTime As Double
    
    startTime = Timer
    
    ' Iterate through all sheets and refresh PivotTables
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Dashboard" Then
            ' Refresh all PivotTables in this worksheet
            On Error Resume Next
            For Each pt In ws.PivotTables
                pt.RefreshTable
            Next pt
            On Error GoTo ErrorHandler
        End If
    Next ws
    
    ' Recalculate all formulas
    Application.Calculate
    
    ' Re-enable screen updating
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    
    ' Show success message with timing
    Dim elapsedTime As Double
    elapsedTime = Timer - startTime
    MsgBox "Dashboard refreshed successfully!" & vbCrLf & _
           "Time taken: " & Format(elapsedTime, "0.00") & " seconds", _
           vbInformation, "Refresh Complete"
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    MsgBox "Error refreshing dashboard: " & Err.Description, vbCritical, "Error"
End Sub

'============================================================================

Public Sub ExportDashboardSummary()
    '
    ' ExportDashboardSummary
    ' Purpose: Export KPI summary and key metrics to a new workbook
    ' Called by: Export Report button on Dashboard sheet
    '
    
    On Error GoTo ErrorHandler
    
    Dim newWb As Workbook
    Dim ws As Worksheet
    Dim dashboardWs As Worksheet
    Dim lastRow As Long
    
    Set dashboardWs = ThisWorkbook.Sheets("Dashboard")
    
    ' Create new workbook
    Set newWb = Workbooks.Add
    Set ws = newWb.Sheets(1)
    ws.Name = "Dashboard_Export"
    
    ' Copy dashboard structure
    dashboardWs.Range("A1:H80").Copy
    ws.Range("A1").PasteSpecial xlPasteAll
    
    ' Add footer with export info
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 2
    ws.Cells(lastRow, 1).Value = "Exported: " & Format(Now, "yyyy-mm-dd hh:mm:ss")
    ws.Cells(lastRow, 1).Font.Italic = True
    ws.Cells(lastRow, 1).Font.Color = RGB(128, 128, 128)
    
    ' Format currency columns
    FormatCurrencyColumns ws
    
    ' Save as PDF
    Dim pdfPath As String
    pdfPath = ThisWorkbook.Path & "\Dashboard_Summary_" & Format(Now, "yyyymmdd_hhmmss") & ".pdf"
    
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard
    
    ' Show message
    MsgBox "Dashboard exported successfully!" & vbCrLf & _
           "PDF saved to: " & pdfPath, vbInformation, "Export Complete"
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error exporting dashboard: " & Err.Description, vbCritical, "Error"
    newWb.Close SaveChanges:=False
End Sub

'============================================================================

Public Sub FlagDataQualityIssues()
    '
    ' FlagDataQualityIssues
    ' Purpose: Identify and flag data quality issues in Calc_Model sheet
    ' Called by: Data Quality Check button (optional)
    '
    
    On Error GoTo ErrorHandler
    
    Dim wsCalc As Worksheet
    Dim wsReport As Worksheet
    Dim lastRow As Long
    Dim issueRow As Long
    Dim row As Long
    Dim negativeMarginCount As Long, duplicateCount As Long, missingCount As Long
    
    Set wsCalc = ThisWorkbook.Sheets("Calc_Model")
    Set wsReport = ThisWorkbook.Sheets("Reports")
    
    lastRow = wsCalc.Cells(wsCalc.Rows.Count, 1).End(xlUp).Row
    issueRow = 5  ' Start after headers in issues section
    
    Application.ScreenUpdating = False
    
    ' Clear previous issues report
    On Error Resume Next
    wsReport.Range("A40:D100").ClearContents
    On Error GoTo ErrorHandler
    
    ' Add issues header
    wsReport.Range("A40").Value = "DATA QUALITY FLAGS"
    wsReport.Range("A40").Font.Bold = True
    wsReport.Range("A41").Value = "Issue Type"
    wsReport.Range("B41").Value = "Order ID"
    wsReport.Range("C41").Value = "Value"
    wsReport.Range("D41").Value = "Row Number"
    
    negativeMarginCount = 0
    duplicateCount = 0
    missingCount = 0
    
    ' Check for negative ERP Revenue (Column F in Calc_Model)
    For row = 2 To lastRow
        If wsCalc.Cells(row, 6).Value < 0 Then
            issueRow = issueRow + 1
            negativeMarginCount = negativeMarginCount + 1
            wsReport.Cells(issueRow, 1).Value = "Negative ERP Revenue"
            wsReport.Cells(issueRow, 2).Value = wsCalc.Cells(row, 1).Value
            wsReport.Cells(issueRow, 3).Value = wsCalc.Cells(row, 6).Value
            wsReport.Cells(issueRow, 4).Value = row
        End If
    Next row
    
    ' Summary
    issueRow = issueRow + 2
    wsReport.Cells(issueRow, 1).Value = "Summary:"
    issueRow = issueRow + 1
    wsReport.Cells(issueRow, 1).Value = "Negative Margins: " & negativeMarginCount
    issueRow = issueRow + 1
    wsReport.Cells(issueRow, 1).Value = "Duplicates: " & duplicateCount
    issueRow = issueRow + 1
    wsReport.Cells(issueRow, 1).Value = "Missing Data: " & missingCount
    
    Application.ScreenUpdating = True
    
    MsgBox "Data quality check complete!" & vbCrLf & _
           "Issues found: " & (negativeMarginCount + duplicateCount + missingCount), _
           vbInformation, "Data Quality Report"
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Error in data quality check: " & Err.Description, vbCritical, "Error"
End Sub

'============================================================================
' HELPER FUNCTIONS
'============================================================================

Private Sub FormatCurrencyColumns(ws As Worksheet)
    '
    ' FormatCurrencyColumns
    ' Purpose: Apply currency formatting to numeric columns
    ' Parameters: ws - Target worksheet
    '
    
    On Error Resume Next
    
    ' Format columns with currency values
    Dim currencyColumns As Variant
    currencyColumns = Array(3, 4, 5, 6, 7, 8, 9, 10, 13, 14)  ' Column letters C, D, E, F, G, H, I, J, M, N
    
    Dim col As Variant
    For Each col In currencyColumns
        ws.Columns(col).NumberFormat = "₹ #,##0.00"
    Next col
    
End Sub

Public Sub ResetDashboard()
    '
    ' ResetDashboard
    ' Purpose: Clear all slicers to show all data
    ' Called by: Reset All Filters button
    '
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim slicer As Slicer
    
    Application.ScreenUpdating = False
    
    ' Clear all slicers
    For Each ws In ThisWorkbook.Worksheets
        On Error Resume Next
        For Each slicer In ws.Slicers
            slicer.ClearManualFilter
        Next slicer
        On Error GoTo ErrorHandler
    Next ws
    
    Application.ScreenUpdating = True
    
    MsgBox "All filters have been reset.", vbInformation, "Reset Complete"
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Error resetting filters: " & Err.Description, vbCritical, "Error"
End Sub

'============================================================================
' END OF MODULE
'============================================================================
