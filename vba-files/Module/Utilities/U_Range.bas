'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Compares, validates, and extracts worksheet ranges.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Checks whether two ranges refer to the same worksheet cells.
' INPUTS:      R1 (Range) - First range to compare.
'              R2 (Range) - Second range to compare.
' RETURNS:     Boolean - True when both ranges have the same external address.
'==============================================================================
Public Function SameRange(ByVal R1 As Range, ByVal R2 As Range) As Boolean
    ' External:=True captures the Workbook and Worksheet name for absolute accuracy
    SameRange = (R1.Address(External:=True) = R2.Address(External:=True))
End Function

' ==============================================================================
' DESCRIPTION: Expands a starting cell to the detected data boundary.
' INPUTS:      FirstCell (Range) - Top-left cell from which to find data.
' RETURNS:     Range - Range spanning from the starting cell to the last cell.
'==============================================================================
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
' DESCRIPTION: Returns the leading rows of a range as its header.
' INPUTS:      DataRange (Range) - Full range containing the dataset.
'              RowAmount (Long, Optional) - Header row count; defaults to 1.
' RETURNS:     Range - The leading rows selected as the header.
'==============================================================================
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
' DESCRIPTION: Returns the body rows after skipping leading header rows.
' INPUTS:      DataRange (Range) - Full range containing the dataset.
'              SkipRowAmount (Long, Optional) - Number of rows to skip; defaults to 1.
' RETURNS:     Range - Remaining body rows, or Nothing when none remain.
'==============================================================================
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
' DESCRIPTION: Finds the bottom-right data cell relative to a starting cell.
' INPUTS:      FirstCell (Range) - Starting cell defining the search area.
' RETURNS:     Range - Bottom-right cell used as the data boundary.
'==============================================================================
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