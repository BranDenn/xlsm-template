'namespace=Modules\Utilities

Option Explicit

Public Function ThisWB() As Workbook: Set ThisWB = ThisWorkbook: End Function

Public Function GetSheet(SheetName As String, Optional WB As Workbook) As Worksheet:
    On Error GoTo ErrorHandler
    
    If WB Is Nothing Then
        Set WB = ThisWB
    End If
    
    Set GetSheet = WB.Sheets(SheetName)
    Exit Function
ErrorHandler:
    Error.Throw "The sheet """ & SheetName & """ does not exist in this workbook."
End Function

Public Function GetRange(Sheet As Worksheet, RangeName As String) As Range:
    On Error GoTo ErrorHandler
    Set GetRange = Sheet.Range(RangeName)
    Exit Function
ErrorHandler:
    Error.Throw "The range """ & RangeName & """ does not exist on sheet """ & Sheet.Name & """."
End Function

Public Function GetTable(Sheet As Worksheet, TableName As String) As ListObject
    On Error GoTo ErrorHandler
    Set GetTable = Sheet.ListObjects(TableName)
    Exit Function
ErrorHandler:
    Error.Throw "The table """ & TableName & """ does not exist on sheet """ & Sheet.Name & """."
End Function

Public Function GetPivot(Sheet As Worksheet, PivotTableName As String) As PivotTable
    On Error GoTo ErrorHandler
    Set GetPivot = Sheet.PivotTables(PivotTableName)
    Exit Function
ErrorHandler:
    Error.Throw "The pivot table """ & PivotTableName & """ does not exist on sheet """ & Sheet.Name & """."
End Function

Public Function GetChart(Sheet As Worksheet, ChartName As String) As ChartObject
    On Error GoTo ErrorHandler
    Set GetChart = Sheet.ChartObjects(ChartName)
    Exit Function
ErrorHandler:
    Error.Throw "The chart """ & ChartName & """ does not exist on sheet """ & Sheet.Name & """."
End Function

Public Function ConfirmClear(Title As String) As Boolean
    Dim Answer As Long
    Answer = MsgBox("Are you sure you want to clear '" & Title & "' sheet?", vbYesNo + vbExclamation, "Confirm Clear of '" & Title & "' sheet")
    If Answer = vbYes Then ConfirmClear = True
End Function

Public Sub Clear(ByVal WS As Worksheet, Optional DeleteCells As Boolean = False)
    If WS.AutoFilterMode Then WS.AutoFilter.ShowAllData
    If DeleteCells Then
        WS.Cells.Delete
    Else
        WS.Cells.Clear
    End If
End Sub