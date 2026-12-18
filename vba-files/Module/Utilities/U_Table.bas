Attribute VB_Name = "U_Table"
'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Resizes, clears, And converts Excel tables.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Resizes an Excel table And optionally clears former data cells.
' INPUTS:      myTable (ListObject) - Table To resize.
'              targetRows (Long) - Requested positive number of data rows.
'              DeleteOutside (Boolean, Optional) - Clear former data cells outside
'              the resized table; defaults To True.
' RETURNS:     None.
' ==============================================================================
Public Sub ResizeTableRows(Byval myTable As ListObject, Byval targetRows As Long, Optional Byval DeleteOutside As Boolean = True)
	If myTable Is Nothing Then Err.Raise vbObjectError + 680, "U_Table.ResizeTableRows", "Table reference object does Not exist."
	If targetRows <= 0 Then Err.Raise vbObjectError + 681, "U_Table.ResizeTableRows", "targetRows must be greater than zero."
	If myTable.HeaderRowRange Is Nothing Then Err.Raise vbObjectError + 682, "U_Table.ResizeTableRows", "Visible table headers are required."

	Dim WS As Worksheet: Set WS = myTable.Parent
	Dim maxRows As Long: maxRows = WS.Rows.Count - myTable.HeaderRowRange.Row
	If myTable.ShowTotals Then maxRows = maxRows - 1
	If targetRows > maxRows Then Err.Raise vbObjectError + 683, "U_Table.ResizeTableRows", "targetRows exceeds the available worksheet rows."

	Dim oldRows As Long: oldRows = myTable.ListRows.Count
	Dim oldData As Range
	If oldRows > 0 Then Set oldData = myTable.DataBodyRange

	Dim totalRows As Long: totalRows = targetRows + 1
	If myTable.ShowTotals Then totalRows = totalRows + 1
	Dim newRange As Range
	Set newRange = myTable.HeaderRowRange.Cells(1, 1).Resize(totalRows, myTable.ListColumns.Count)
	myTable.Resize newRange

	If myTable.ListRows.Count <> targetRows Then
		Err.Raise vbObjectError + 600, "U_Table.ResizeTableRows", "Excel could Not resize the table To the requested row count."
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
' INPUTS:      Table (ListObject) - Table whose data rows To delete.
' RETURNS:     None.
' ==============================================================================
Public Sub ClearTable(Byval Table As ListObject)
	If Table Is Nothing Then Err.Raise vbObjectError + 684, "U_Table.ClearTable", "Table reference object does Not exist."
	If Table.ListRows.Count > 0 Then Table.DataBodyRange.Delete
End Sub

' ==============================================================================
' DESCRIPTION: Returns a table column index by its header.
' INPUTS:      Table (ListObject) - Table containing the column.
'              ColumnName (String) - Header text to find.
' RETURNS:     Long - One-based index of the matching table column.
' ==============================================================================
Public Function GetColumnIndex(Byval Table As ListObject, Byval ColumnName As String) As Long
	If Table Is Nothing Then Err.Raise vbObjectError + 685, "U_Table.GetColumnIndex", "Table reference object does Not exist."
	If Len(Trim$(ColumnName)) = 0 Then Err.Raise vbObjectError + 686, "U_Table.GetColumnIndex", "ColumnName must Not be blank."

	Dim TableColumn As ListColumn
	For Each TableColumn In Table.ListColumns
		If StrComp(TableColumn.Name, ColumnName, vbTextCompare) = 0 Then
			GetColumnIndex = TableColumn.Index
			Exit Function
		End If
	Next TableColumn

	Err.Raise vbObjectError + 652, "U_Table.GetColumnIndex", _
		"Column """ & ColumnName & """ was not found in table """ & Table.Name & """."
End Function

' ==============================================================================
' DESCRIPTION: Finds a key in a table And returns a value from the requested column.
' INPUTS:      Table (ListObject) - Table To search.
'              Key (String) - Key To find in the first table column.
'              ReturnColumn (Long) - One-based column index containing the result.
' RETURNS:     Variant - Value from the matching row And requested column.
' ==============================================================================
Public Function GetColumnValue(Byval Table As ListObject, Byval Key As String, Byval ReturnColumn As Long) As Variant
	If Table Is Nothing Then
		Err.Raise vbObjectError + 664, "U_Table.GetColumnValue", "Cannot find key '" & Key & "' because the table reference is Nothing."
		Exit Function
	End If
	If ReturnColumn < 1 Or ReturnColumn > Table.ListColumns.Count Then
		Err.Raise vbObjectError + 665, "U_Table.GetColumnValue", "Column index " & ReturnColumn & " is outside table '" & Table.Name & "'."
		Exit Function
	End If
	If Table.ListRows.Count = 0 Then
		Err.Raise vbObjectError + 666, "U_Table.GetColumnValue", "Key '" & Key & "' was Not found in empty table '" & Table.Name & "'."
		Exit Function
	End If

	Dim FoundTableRow As Variant
	FoundTableRow = Application.Match(Key, Table.DataBodyRange.Columns(1), 0)

	If IsError(FoundTableRow) Then Err.Raise vbObjectError + 667, "U_Table.GetColumnValue", "Key '" & Key & "' was Not found in Table '" & Table.Name & "'."

	Dim ColumnValue As Variant
	ColumnValue = Table.DataBodyRange.Cells(FoundTableRow, ReturnColumn).value

	GetColumnValue = ColumnValue
End Function

' ==============================================================================
' DESCRIPTION: Converts selected ListObject columns into a Dictionary.
' INPUTS:      Tbl (ListObject) - Table To read.
'              KeyColNameOrIndex (Variant) - Key column name Or index.
'              ValueColNameOrIndex (Variant) - Value column name Or index.
' RETURNS:     Dictionary - Key-value pairs read from the table.
' ==============================================================================
Public Function TableToDictionary(Byval Tbl As ListObject, _
	Byval KeyColNameOrIndex As Variant, _
	Byval ValueColNameOrIndex As Variant) As Dictionary
	Set TableToDictionary = U_Dict.TableToDictionary(Tbl, KeyColNameOrIndex, ValueColNameOrIndex)
End Function
