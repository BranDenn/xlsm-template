' ==============================================================================
' DESCRIPTION: Refreshes a stock table And clears rows left behind when it shrinks.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Creates before/incoming data And replaces a five-row table With three rows.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub RunTableRefreshExample()
    Dim output As Workbook: Set output = Workbooks.Add(xlWBATWorksheet)
    Dim before As Worksheet: Set before = output.Worksheets(1)
    before.Name = "Before"
    With before
    .Range("A1:C1").Value = Array("Item", "Quantity", "Unit price")
    .Range("A2:C2").Value = Array("Keyboard", 12, 45)
    .Range("A3:C3").Value = Array("Mouse", 30, 20)
    .Range("A4:C4").Value = Array("Monitor", 8, 220)
    .Range("A5:C5").Value = Array("Dock", 5, 150)
    .Range("A6:C6").Value = Array("Cable", 50, 8)
    End With
    Dim original As Range: Set original = U_Range.GetDataRange(before.Range("A1"))
    U_Style.CreateHeader original
    U_Style.CreateBorders original
    before.Columns("C").NumberFormat = "#,##0.00"
    before.Columns("A:C").AutoFit

    Dim incoming As Worksheet: Set incoming = output.Worksheets.Add(After:=before)
    incoming.Name = "Incoming"
    With incoming
    .Range("A1:C1").Value = Array("Item", "Quantity", "Unit price")
    .Range("A2:C2").Value = Array("Keyboard", 15, 44)
    .Range("A3:C3").Value = Array("Monitor", 10, 210)
    .Range("A4:C4").Value = Array("Headset", 6, 65)
    End With
    Dim incomingRange As Range: Set incomingRange = U_Range.GetDataRange(incoming.Range("A1"))
    U_Style.CreateHeader incomingRange
    U_Style.CreateBorders incomingRange
    incoming.Columns("C").NumberFormat = "#,##0.00"
    incoming.Columns("A:C").AutoFit
    Dim incomingBody As Range: Set incomingBody = U_Range.GetBodyRange(incomingRange)

    Dim refreshed As Worksheet: Set refreshed = output.Worksheets.Add(After:=incoming)
    refreshed.Name = "Refreshed"
    Dim initial As Range: Set initial = U_Data.InsertDataRange(original.Value, refreshed.Range("A1"))
    Dim stock As ListObject
    Set stock = refreshed.ListObjects.Add(SourceType:=xlSrcRange, Source:=initial, XlListObjectHasHeaders:=xlYes)
    stock.Name = "ExampleStock"
    stock.TableStyle = "TableStyleMedium2"

    U_Table.ResizeTableRows stock, incomingBody.Rows.Count
    Dim written As Range
    Set written = U_Data.InsertDataRange(incomingBody.Value, stock.DataBodyRange.Cells(1, 1))
    U_Style.CreateHeader stock.Range, Filter:=False
    stock.ListColumns("Unit price").DataBodyRange.NumberFormat = "#,##0.00"
    refreshed.Range("E1:F1").Value = Array("Previous rows", original.Rows.Count - 1)
    refreshed.Range("E2:F2").Value = Array("Current rows", written.Rows.Count)
    refreshed.Range("E4").Value = "Former table cells A5:C6 are now empty."
    refreshed.Columns("A:F").AutoFit
    refreshed.Activate
End Sub
