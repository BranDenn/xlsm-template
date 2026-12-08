'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Compares, validates, and extracts worksheet ranges.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Checks whether two ranges have the same worksheet and address.
' INPUTS:      R1 (Range) - First range to compare.
'              R2 (Range) - Second range to compare.
' RETURNS:     Boolean - True when both ranges have the same worksheet and address;
'              False if either is Nothing.
'==============================================================================
Public Function SameRange(ByVal R1 As Range, ByVal R2 As Range) As Boolean
	If R1 Is Nothing Then Exit Function
	If R2 Is Nothing Then Exit Function

	Dim WS1 As Worksheet: Set WS1 = R1.Worksheet
	Dim WS2 As Worksheet: Set WS2 = R2.Worksheet
	If Not WS1 Is WS2 Then Exit Function

	SameRange = (R1.Address = R2.Address)
End Function

' ==============================================================================
' DESCRIPTION: Returns the portion of the current region at or below and right of the starting cell.
' INPUTS:      FirstCell (Range) - Range whose first cell starts the result.
' RETURNS:     Range - Starting cell through the current region's bottom-right cell.
'              Raises an error if FirstCell is Nothing or the worksheet is protected.
'==============================================================================
Public Function GetDataRange(ByVal FirstCell As Range) As Range
	If FirstCell Is Nothing Then
		Err.Raise vbObjectError + 605, "U_Range.GetDataRange", "FirstCell must not be Nothing."
	End If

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
' RETURNS:     Range - The leading rows selected as the header, or Nothing if DataRange is
'              Nothing or RowAmount is less than 1. Raises an error for multiple areas.
'==============================================================================
Public Function GetHeaderRange(ByVal DataRange As Range, Optional ByVal RowAmount As Long = 1) As Range
	' Check if the input range is valid
	If DataRange Is Nothing Then Exit Function
	If DataRange.Areas.Count <> 1 Then
		Error.Throw "GetHeaderRange requires a contiguous data range.", "U_Range.GetHeaderRange"
		Exit Function
	End If

	' Validate row amount to prevent out-of-bounds errors
	If RowAmount < 1 Then Exit Function
	If RowAmount > DataRange.Rows.Count Then RowAmount = DataRange.Rows.Count

	' Resize the range from the top-left cell to capture the header rows
	Set GetHeaderRange = DataRange.Cells(1, 1).Resize(RowAmount, DataRange.Columns.Count)
End Function

' ==============================================================================
' DESCRIPTION: Returns the body rows after skipping leading header rows.
' INPUTS:      DataRange (Range) - Full range containing the dataset.
'              SkipRowAmount (Long, Optional) - Number of rows to skip; defaults to 1.
' RETURNS:     Range - Remaining body rows, or Nothing if DataRange is Nothing, SkipRowAmount
'              is invalid, or no body rows remain. Raises an error for multiple areas.
'==============================================================================
Public Function GetBodyRange(ByVal DataRange As Range, Optional ByVal SkipRowAmount As Long = 1) As Range
	' Check if the input range is valid
	If DataRange Is Nothing Then Exit Function
	If DataRange.Areas.Count <> 1 Then
		Error.Throw "GetBodyRange requires a contiguous data range.", "U_Range.GetBodyRange"
		Exit Function
	End If
	If SkipRowAmount < 0 Then Exit Function

	Dim totalRows As Long
	totalRows = DataRange.Rows.Count

	' If the header amount equals or exceeds the total rows, there is no body data
	If SkipRowAmount >= totalRows Then Exit Function

	' Calculate the remaining rows for the body
	Dim BodyRows As Long
	BodyRows = totalRows - SkipRowAmount

	' Offset down past the header rows and resize to the body row count
	Set GetBodyRange = DataRange.Cells(1, 1).Offset(SkipRowAmount, 0).Resize(BodyRows, DataRange.Columns.Count)
End Function

' ==============================================================================
' DESCRIPTION: Finds the bottom-right cell of the starting cell's current region.
' INPUTS:      FirstCell (Range) - Range whose first cell identifies the current region.
' RETURNS:     Range - Bottom-right cell of the current region.
'              Raises an error if FirstCell is Nothing or the worksheet is protected.
'==============================================================================
Public Function GetLastCell(ByVal FirstCell As Range) As Range
	If FirstCell Is Nothing Then
		Err.Raise vbObjectError + 606, "U_Range.GetLastCell", "FirstCell must not be Nothing."
	End If

	Dim Region As Range
	Set Region = FirstCell.Cells(1, 1).CurrentRegion
	Set GetLastCell = Region.Cells(Region.Rows.Count, Region.Columns.Count)
End Function
