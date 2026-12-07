'namespace=Modules\Utilities

Option Explicit

' ==============================================================================
' DESCRIPTION: Extracts data array from an external workbook without screen flicker.
' INPUTS:      FilePath (String) - Path of the workbook to open.
'              FirstAddress (String) - Top-left cell coordinate (e.g., "A1").
' RETURNS:     2D Variant Array containing the worksheet values.
' ==============================================================================
Public Function GetWorksheetDataFromFile(ByVal FilePath As String, ByVal FirstAddress As String, Optional ByVal SheetName As String = "") As Variant
    Dim WB As Workbook
    Set WB = Workbooks.Open(FileName:=FilePath, ReadOnly:=True, CorruptLoad:=xlRepairFile) ' Opened as ReadOnly for safety
    
    Dim TargetSheet As Worksheet
    Set TargetSheet = Iif(SheetName = "", WB.ActiveSheet, WB.Sheets(SheetName))

    ' Unfilter rows if filter is currently turned on
    If TargetSheet.AutoFilterMode Then TargetSheet.AutoFilter.ShowAllData
    
    ' Dynamically track down the data range
    Dim TotalRange As Range
    Set TotalRange = U_Range.GetDataRange(TargetSheet.Range(FirstAddress))
    
    ' Read values into a highly efficient variant memory array
    Dim Data As Variant
    Data = TotalRange.value
    
    ' Close file without saving changes
    WB.Close SaveChanges:=False
    
    GetWorksheetDataFromFile = Data
End Function

' ==============================================================================
' DESCRIPTION: Inserts data array into sheet from a start range.
' INPUTS:      Data (Variant) - 2D array to insert into sheet.
'              FirstCell (Range) - The top-left starting cell.
' RETURNS:     Range that data is inserted into.
' ==============================================================================
Public Function InsertDataRange(ByVal Data As Variant, ByVal FirstCell As Range) As Range
    ' Ensure only the first cell is selected
    Set FirstCell = FirstCell.Cells(1, 1)
    
    Dim WS As Worksheet
    Set WS = FirstCell.Worksheet
    
    Dim RowCount As Long
    RowCount = UBound(Data)
    
    Dim ColCount As Long
    ColCount = UBound(Data, 2)
    
    Dim LastCell As Range
    Set LastCell = FirstCell.Cells(RowCount, ColCount)
    
    Dim TotalRange As Range
    Set TotalRange = WS.Range(FirstCell, LastCell)
    
    TotalRange.value = Data
    
    ' Returns the range in case of wanting additional transforms
    Set InsertDataRange = TotalRange
End Function