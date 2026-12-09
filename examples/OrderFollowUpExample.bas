' ==============================================================================
' DESCRIPTION: Builds a formatted follow-up report For high-value unfilled orders.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Creates sample orders, filters actionable orders, And totals a report.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub RunOrderFollowUpExample()
    Dim started As Double: started = U_Time.StartTimer()
    Dim output As Workbook: Set output = Workbooks.Add(xlWBATWorksheet)
    Dim source As Worksheet: Set source = output.Worksheets(1)
    source.Name = "Orders"
    With source
    .Range("A1:E1").Value = Array("Order", "Customer", "Status", "Amount", "Owner")
    .Range("A2:E2").Value = Array("SO-1001", "Northwind", "Open", 1200, "Alex")
    .Range("A3:E3").Value = Array("SO-1002", "Contoso", "Pending", 650, "Sam")
    .Range("A4:E4").Value = Array("SO-1003", "Fabrikam", "Closed", 2400, "Alex")
    .Range("A5:E5").Value = Array("SO-1004", "Tailspin", "Open", 300, "Lee")
    .Range("A6:E6").Value = Array("SO-1005", "Wingtip", "Pending", 1800, "Sam")
    .Range("A7:E7").Value = Array("SO-1006", "Adventure", "Open", 950, "Lee")
    End With

    Dim sourceRange As Range: Set sourceRange = U_Range.GetDataRange(source.Range("A1"))
    U_Style.CreateHeader sourceRange
    U_Style.CreateBorders sourceRange
    source.Columns("D").NumberFormat = "#,##0.00"
    source.Columns("A:E").AutoFit

    Dim statuses As New CriteriaObj
    statuses.Add "=", Array("Open", "Pending")
    Dim amounts As New CriteriaObj
    amounts.Add ">=", 1000
    Dim filters As New FiltersObj
    filters.MatchMode = MatchAll
    filters.FilterColumn 3, statuses
    filters.FilterColumn 4, amounts
    Dim matches As Variant
    matches = U_Array.FilterRows(sourceRange.Value, filters, SkipRowsCount:=1)

    Dim report As Worksheet: Set report = output.Worksheets.Add(After:=source)
    report.Name = "Follow-up"
    If IsEmpty(matches) Then
    report.Range("A1").Value = "No open Or pending orders meet the minimum amount."
    report.Columns("A").AutoFit
    MsgBox "No orders need follow-up For these criteria.", vbInformation, "Order follow-up"
    Exit Sub
    End If

    Dim reportRange As Range
    Set reportRange = U_Data.InsertDataRange(matches, report.Range("A1"))
    U_Style.CreateHeader reportRange
    U_Style.CreateBorders reportRange
    report.Columns("D").NumberFormat = "#,##0.00"
    Dim body As Range: Set body = U_Range.GetBodyRange(reportRange)
    report.Range("G1:H1").Value = Array("Metric", "Value")
    report.Range("G2:H2").Value = Array("Orders To follow up", body.Rows.Count)
    report.Range("G3:H3").Value = Array("Order value", Application.WorksheetFunction.Sum(body.Columns(4)))
    report.Range("G4:H4").Value = Array("Generated", U_Time.GetTimestamp())
    report.Range("G5:H5").Value = Array("Elapsed", U_Time.GetFormattedSeconds(U_Time.GetTimeTaken(started)))
    report.Range("H3").NumberFormat = "#,##0.00"
    U_Style.CreateHeader report.Range("G1:H5"), Filter:=False
    report.Columns("A:H").AutoFit
    report.Activate
End Sub
