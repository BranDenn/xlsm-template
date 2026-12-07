'namespace=Modules\Utilities

Option Explicit

' ==============================================================================
' DESCRIPTION: Evaluates if two range objects reference the exact same spreadsheet cells.
' INPUTS:      R1 (Range), R2 (Range) - Ranges to compare.
' RETURNS:     True if identical coordinates and worksheet, False otherwise.
' ==============================================================================
Public Function SameRange(ByVal R1 As Range, ByVal R2 As Range) As Boolean
    ' External:=True captures the Workbook and Worksheet name for absolute accuracy
    SameRange = (R1.Address(External:=True) = R2.Address(External:=True))
End Function

' ==============================================================================
' DESCRIPTION: Safe validator to check if an address string is a real, valid range.
' INPUTS:      WS (Worksheet) - Context sheet.
'              Address (String) - Coordinate string to test.
' RETURNS:     True if valid range syntax, False if invalid.
' ==============================================================================
Public Function IsRange(ByVal WS As Worksheet, ByVal Address As String) As Boolean
    On Error Resume Next
    Dim R As Range
    Set R = WS.Range(Address)
    IsRange = Not R Is Nothing
    On Error GoTo 0 ' Reset error handler
End Function

' ==============================================================================
' DESCRIPTION: Dynamically expands a starting single cell out to its data boundary.
' INPUTS:      FirstCell (Range) - The top-left starting cell.
' RETURNS:     Expanded Range object encompassing all found data.
' ==============================================================================
Public Function GetDataRange(ByVal FirstCell As Range) As Range
    ' Ensure only the first cell is selected
    Set FirstCell = FirstCell.Cells(1, 1)

    Dim WS As Worksheet
    Set WS = FirstCell.Worksheet
    
    ' Determine the extreme bottom-right data coordinate
    Dim LastCell As Range
    Set LastCell = GetLastCell(FirstCell)
    
    ' Combine the starting point and endpoint into a single total range
    Set GetDataRange = WS.Range(FirstCell, LastCell)
End Function

' ==============================================================================
' DESCRIPTION: Extracts the header row(s) from a given data range.
' INPUTS:      DataRange - The full continuous range containing the dataset.
'              RowAmount - Optional. The number of rows that make up the header. Default is 1.
' RETURNS:     Range - A range object containing only the header row(s).
' ==============================================================================
Public Function GetHeaderRange(ByVal DataRange As Range, Optional ByVal RowAmount As Long = 1) As Range
    ' Check if the input range is valid
    If DataRange Is Nothing Then Exit Function
    
    ' Validate row amount to prevent out-of-bounds errors
    If RowAmount < 1 Then RowAmount = 1
    If RowAmount > DataRange.Rows.Count Then RowAmount = DataRange.Rows.Count
    
    ' Resize the range from the top-left cell to capture the header rows
    Set GetHeaderRange = DataRange.Cells(1, 1).Resize(RowAmount, DataRange.Columns.Count)
End Function

' ==============================================================================
' DESCRIPTION: Extracts the data body rows from a range by skipping the headers.
' INPUTS:      DataRange - The full continuous range containing the dataset.
'              SkipRowAmount - Optional. The number of header rows to bypass. Default is 1.
' RETURNS:     Range - A range object containing only the body data rows.
' ==============================================================================
Public Function GetBodyRange(ByVal DataRange As Range, Optional ByVal SkipRowAmount As Long = 1) As Range
    Dim totalRows As Long
    Dim BodyRows As Long
    
    ' Check if the input range is valid
    If DataRange Is Nothing Then Exit Function
    
    totalRows = DataRange.Rows.Count
    
    ' If the header amount equals or exceeds the total rows, there is no body data
    If SkipRowAmount >= totalRows Then Exit Function
    If SkipRowAmount < 0 Then SkipRowAmount = 0
    
    ' Calculate the remaining rows for the body
    BodyRows = totalRows - SkipRowAmount
    
    ' Offset down past the header rows and resize to the body row count
    Set GetBodyRange = DataRange.Cells(1, 1).Offset(SkipRowAmount, 0).Resize(BodyRows, DataRange.Columns.Count)
End Function

' ==============================================================================
' DESCRIPTION: Finds the last cell by determining the maximum row and column index bound by dynamic text/data rows.
' INPUTS:      FirstCell (Range) - The starting cell boundary.
' RETURNS:     A single-cell Range object acting as the bottom-right anchor.
' ==============================================================================
Public Function GetLastCell(ByVal FirstCell As Range) As Range
    ' Ensure only the first cell is selected
    Set FirstCell = FirstCell.Cells(1, 1)

    Dim WS As Worksheet
    Set WS = FirstCell.Worksheet
    
    ' Find the furthest right column containing data in the starting row
    Dim LastCol As Long
    LastCol = WS.Cells(FirstCell.Row, WS.Columns.Count).End(xlToLeft).Column
    If LastCol < FirstCell.Column Then LastCol = FirstCell.Column
    
    Dim CLastRow As Long
    Dim LastRow As Long
    Dim i As Long ' Declared loop counter
    
    ' Scan through each column to find the absolute lowest data row
    For i = FirstCell.Column To LastCol
        CLastRow = WS.Cells(WS.Rows.Count, i).End(xlUp).Row
        If CLastRow > LastRow Then LastRow = CLastRow
    Next i
    
    ' Fallback to avoid shrinking above the starting row index
    If LastRow < FirstCell.Row Then LastRow = FirstCell.Row
    
    Set GetLastCell = WS.Cells(LastRow, LastCol)
End Function