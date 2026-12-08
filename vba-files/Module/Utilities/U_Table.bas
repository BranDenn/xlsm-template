'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Resizes, clears, and converts Excel tables.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Resizes an Excel table and optionally clears former data cells.
' INPUTS:      myTable (ListObject) - Table to resize.
'              targetRows (Long) - Requested positive number of data rows.
'              DeleteOutside (Boolean, Optional) - Clear former data cells outside
'              the resized table; defaults to True.
' RETURNS:     None.
'==============================================================================
Public Sub ResizeTableRows(ByVal myTable As ListObject, ByVal targetRows As Long, Optional ByVal DeleteOutside As Boolean = True)
	If myTable Is Nothing Then Error.Throw "ResizeTableRows: Table reference object does not exist."
	If targetRows <= 0 Then Error.Throw "ResizeTableRows: targetRows must be greater than zero."
	If myTable.HeaderRowRange Is Nothing Then Error.Throw "ResizeTableRows requires visible table headers."

	Dim WS As Worksheet: Set WS = myTable.Parent
	Dim maxRows As Long: maxRows = WS.Rows.Count - myTable.HeaderRowRange.Row
	If myTable.ShowTotals Then maxRows = maxRows - 1
	If targetRows > maxRows Then Error.Throw "ResizeTableRows: targetRows exceeds the available worksheet rows."

	Dim oldRows As Long: oldRows = myTable.ListRows.Count
	Dim oldData As Range
	If oldRows > 0 Then Set oldData = myTable.DataBodyRange

	Dim totalRows As Long: totalRows = targetRows + 1
	If myTable.ShowTotals Then totalRows = totalRows + 1
	Dim newRange As Range
	Set newRange = myTable.HeaderRowRange.Cells(1, 1).Resize(totalRows, myTable.ListColumns.Count)
	myTable.Resize newRange

	If myTable.ListRows.Count <> targetRows Then
		Err.Raise vbObjectError + 600, "U_Table.ResizeTableRows", "Excel could not resize the table to the requested row count."
	End If

	If DeleteOutside And targetRows < oldRows Then
		Dim firstOutsideRow As Long: firstOutsideRow = myTable.Range.Row + myTable.Range.Rows.Count
		Dim lastOldRow As Long: lastOldRow = oldData.Row + oldData.Rows.Count - 1
		If firstOutsideRow <= lastOldRow Then
			WS.Range(WS.Cells(firstOutsideRow, oldData.Column), _
				WS.Cells(lastOldRow, oldData.Column + oldData.Columns.Count - 1)).ClearContents
		End If
	End If
End Sub

' ==============================================================================
' DESCRIPTION: Clears a ListObject table.
' INPUTS:      Table (ListObject) - Table whose data rows to delete.
' RETURNS:     None.
'==============================================================================
Public Sub ClearTable(ByVal Table As ListObject)
	If Table Is Nothing Then Error.Throw "ClearTable: Table reference object does not exist."
	If Table.ListRows.Count > 0 Then Table.DataBodyRange.Delete
End Sub

' ==============================================================================
' DESCRIPTION: Converts selected ListObject columns into a Dictionary.
' INPUTS:      Tbl (ListObject) - Table to read.
'              KeyColNameOrIndex (Variant) - Key column name or index.
'              ValueColNameOrIndex (Variant) - Value column name or index.
' RETURNS:     Dictionary - Key-value pairs read from the table.
'==============================================================================
Public Function TableToDictionary(ByVal Tbl As ListObject, _
									ByVal KeyColNameOrIndex As Variant, _
									ByVal ValueColNameOrIndex As Variant) As Dictionary
	Set TableToDictionary = U_Dict.TableToDictionary(Tbl, KeyColNameOrIndex, ValueColNameOrIndex)
End Function
