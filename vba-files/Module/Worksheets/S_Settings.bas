'namespace=Modules\Worksheets

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Provides access To Settings worksheet tables And configuration values.
' ==============================================================================

Option Explicit

' ====================
' Worksheet accessor Function
' ====================
' ==============================================================================
' DESCRIPTION: Returns the Settings worksheet.
' INPUTS:      None.
' RETURNS:     Worksheet - Settings worksheet.
' ==============================================================================
Public Function WS() As Worksheet: Set WS = U_Sheet.GetSheet("Settings"): End Function

' ====================
' Range accessor functions
' ====================

' ====================
' Table accessor functions
' ====================

' ==============================================================================
' DESCRIPTION: Returns the development-user table on the Settings worksheet.
' INPUTS:      None.
' RETURNS:     ListObject - DevTable.
' ==============================================================================
Public Function DevTable() As ListObject: Set DevTable = U_Sheet.GetTable(WS, "DevTable"): End Function
' ==============================================================================
' DESCRIPTION: Returns the properties table on the Settings worksheet.
' INPUTS:      None.
' RETURNS:     ListObject - PropsTable.
' ==============================================================================
Public Function PropsTable() As ListObject: Set PropsTable = U_Sheet.GetTable(WS, "PropsTable"): End Function

' ====================
' Subroutines
' ====================


' ====================
' Functions
' ====================


' ==============================================================================
' DESCRIPTION: Finds a key in a table And returns a value from the requested column.
' INPUTS:      Table (ListObject) - Table To search.
'              Key (String) - Key To find in the first table column.
'              ReturnColumn (Long) - One-based column index containing the result.
' RETURNS:     Variant - Value from the matching row And requested column.
' ==============================================================================
Public Function GetColumnValue(Table As ListObject, Key As String, ReturnColumn As Long) As Variant
	If Table Is Nothing Then
		Err.Raise vbObjectError + 664, "S_Settings.GetColumnValue", "Cannot find key '" & Key & "' because the table reference is Nothing."
		Exit Function
	End If
	If ReturnColumn < 1 Or ReturnColumn > Table.ListColumns.Count Then
		Err.Raise vbObjectError + 665, "S_Settings.GetColumnValue", "Column index " & ReturnColumn & " is outside table '" & Table.Name & "'."
		Exit Function
	End If
	If Table.ListRows.Count = 0 Then
		Err.Raise vbObjectError + 666, "S_Settings.GetColumnValue", "Key '" & Key & "' was Not found in empty table '" & Table.Name & "'."
		Exit Function
	End If

	Dim FoundTableRow As Variant
	FoundTableRow = Application.Match(Key, Table.DataBodyRange.Columns(1), 0)

	If IsError(FoundTableRow) Then Err.Raise vbObjectError + 667, "S_Settings.GetColumnValue", "Key '" & Key & "' was Not found in Table '" & Table.Name & "'."

	Dim ColumnValue As Variant
	ColumnValue = Table.DataBodyRange.Cells(FoundTableRow, ReturnColumn).value

	GetColumnValue = ColumnValue
End Function

' ==============================================================================
' DESCRIPTION: Checks whether the current Excel user is listed As a developer.
' INPUTS:      None.
' RETURNS:     Boolean - True when the current user appears in DevTable.
' ==============================================================================
Public Function isDev() As Boolean
	Dim Table As ListObject
	Set Table = Settings.DevTable

	If Table.ListRows.Count < 1 Then Exit Function

	isDev = IsNumeric(Application.Match(Application.UserName, Table.DataBodyRange.Columns(1), 0))
End Function

' ==============================================================================
' DESCRIPTION: Retrieves a Property value from the Settings properties table.
' INPUTS:      Key (String) - Property key To look up.
' RETURNS:     Variant - Value associated With the key, in its stored type.
' ==============================================================================
Public Function GetProp(Key As String) As Variant
	GetProp = GetColumnValue(PropsTable, Key, 2)
End Function




