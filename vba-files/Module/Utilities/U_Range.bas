'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Compares, validates, And extracts worksheet ranges.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Checks whether two ranges have the same worksheet And address.
' INPUTS:      R1 (Range) - First range To compare.
'              R2 (Range) - Second range To compare.
' RETURNS:     Boolean - True when both ranges have the same worksheet And address;
'              False If either is Nothing.
' ==============================================================================
Public Function SameRange(Byval R1 As Range, Byval R2 As Range) As Boolean
    If R1 Is Nothing Then Exit Function
    If R2 Is Nothing Then Exit Function

    Dim WS1 As Worksheet: Set WS1 = R1.Worksheet
    Dim WS2 As Worksheet: Set WS2 = R2.Worksheet
    If Not WS1 Is WS2 Then Exit Function

    SameRange = (R1.Address = R2.Address)
End Function

' ==============================================================================
' DESCRIPTION: Returns the portion of the current region at Or below And right of the starting cell.
' INPUTS:      FirstCell (Range) - Range whose first cell starts the result.
' RETURNS:     Range - Starting cell through the current region's bottom-right cell.
'              Raises an error If FirstCell is Nothing Or the worksheet is protected.
' ==============================================================================
Public Function GetDataRange(Byval FirstCell As Range) As Range
    If FirstCell Is Nothing Then
    Err.Raise vbObjectError + 605, "U_Range.GetDataRange", "FirstCell must Not be Nothing."
    End If

    ' Ensure only the first cell is selected
    Set FirstCell = FirstCell.Cells(1, 1)

    Dim WS As Worksheet
    Set WS = FirstCell.Worksheet

    ' Determine the extreme bottom-right data coordinate
    Dim LastCell As Range
    Set LastCell = GetLastCell(FirstCell)

    ' Combine the starting point And endpoint into a single total range
    Set GetDataRange = WS.Range(FirstCell, LastCell)
End Function

' ==============================================================================
' DESCRIPTION: Returns the leading rows of a range As its header.
' INPUTS:      DataRange (Range) - Full range containing the dataset.
'              RowAmount (Long, Optional) - Header row count; defaults To 1.
' RETURNS:     Range - The leading rows selected As the header, Or Nothing If DataRange is
'              Nothing Or RowAmount is less than 1. Raises an error For multiple areas.
' ==============================================================================
Public Function GetHeaderRange(Byval DataRange As Range, Optional Byval RowAmount As Long = 1) As Range
    ' Check If the input range is valid
    If DataRange Is Nothing Then Exit Function
    If DataRange.Areas.Count <> 1 Then
    Error.Throw "GetHeaderRange requires a contiguous data range.", "U_Range.GetHeaderRange"
    Exit Function
    End If

    ' Validate row amount To prevent out-of-bounds errors
    If RowAmount < 1 Then Exit Function
    If RowAmount > DataRange.Rows.Count Then RowAmount = DataRange.Rows.Count

    ' Resize the range from the top-left cell To capture the header rows
    Set GetHeaderRange = DataRange.Cells(1, 1).Resize(RowAmount, DataRange.Columns.Count)
End Function

' ==============================================================================
' DESCRIPTION: Returns the body rows after skipping leading header rows.
' INPUTS:      DataRange (Range) - Full range containing the dataset.
'              SkipRowAmount (Long, Optional) - Number of rows To skip; defaults To 1.
' RETURNS:     Range - Remaining body rows, Or Nothing If DataRange is Nothing, SkipRowAmount
'              is invalid, Or no body rows remain. Raises an error For multiple areas.
' ==============================================================================
Public Function GetBodyRange(Byval DataRange As Range, Optional Byval SkipRowAmount As Long = 1) As Range
    ' Check If the input range is valid
    If DataRange Is Nothing Then Exit Function
    If DataRange.Areas.Count <> 1 Then
    Error.Throw "GetBodyRange requires a contiguous data range.", "U_Range.GetBodyRange"
    Exit Function
    End If
    If SkipRowAmount < 0 Then Exit Function

    Dim totalRows As Long
    totalRows = DataRange.Rows.Count

    ' If the header amount equals Or exceeds the total rows, there is no body data
    If SkipRowAmount >= totalRows Then Exit Function

    ' Calculate the remaining rows For the body
    Dim BodyRows As Long
    BodyRows = totalRows - SkipRowAmount

    ' Offset down past the header rows And resize To the body row count
    Set GetBodyRange = DataRange.Cells(1, 1).Offset(SkipRowAmount, 0).Resize(BodyRows, DataRange.Columns.Count)
End Function

' ==============================================================================
' DESCRIPTION: Finds the bottom-right cell of the starting cell's current region.
' INPUTS:      FirstCell (Range) - Range whose first cell identifies the current region.
' RETURNS:     Range - Bottom-right cell of the current region.
'              Raises an error If FirstCell is Nothing Or the worksheet is protected.
' ==============================================================================
Public Function GetLastCell(Byval FirstCell As Range) As Range
    If FirstCell Is Nothing Then
    Err.Raise vbObjectError + 606, "U_Range.GetLastCell", "FirstCell must Not be Nothing."
    End If

    Dim Region As Range
    Set Region = FirstCell.Cells(1, 1).CurrentRegion
    Set GetLastCell = Region.Cells(Region.Rows.Count, Region.Columns.Count)
End Function
