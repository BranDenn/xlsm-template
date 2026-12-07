'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Reads data from workbooks and writes arrays to worksheet ranges.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Reads worksheet values from an external workbook.
' INPUTS:      FilePath (String) - Path of the workbook to open.
'              FirstAddress (String) - Top-left cell address of the data.
'              SheetName (String, Optional) - Worksheet name; blank uses the active sheet.
' RETURNS:     Variant - Two-dimensional array containing the worksheet values.
'==============================================================================
Public Function GetWorksheetDataFromFile(ByVal FilePath As String, ByVal FirstAddress As String, Optional ByVal SheetName As String = "") As Variant
    Dim WB As Workbook
    Set WB = Workbooks.Open(FileName:=FilePath, ReadOnly:=True, CorruptLoad:=xlRepairFile) ' Opened as ReadOnly for safety
    
    Dim TargetSheet As Worksheet
    If SheetName = "" Then
        Set TargetSheet = WB.ActiveSheet
    Else
        Set TargetSheet = WB.Sheets(SheetName)
    End If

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
' DESCRIPTION: Writes a two-dimensional array starting at a worksheet cell.
' INPUTS:      Data (Variant) - Two-dimensional array to write.
'              FirstCell (Range) - Top-left destination cell.
' RETURNS:     Range - Destination range populated by the array.
'==============================================================================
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