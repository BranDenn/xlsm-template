'namespace=Modules\Worksheets

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Provides access to Settings worksheet tables and configuration values.
' ==============================================================================

Option Explicit

' ====================
' Worksheet accessor function
' ====================
' ==============================================================================
' DESCRIPTION: Returns the Settings worksheet.
' INPUTS:      None.
' RETURNS:     Worksheet - Settings worksheet.
'==============================================================================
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
'==============================================================================
Public Function DevTable() As ListObject: Set DevTable = U_Sheet.GetTable(WS, "DevTable"): End Function
' ==============================================================================
' DESCRIPTION: Returns the properties table on the Settings worksheet.
' INPUTS:      None.
' RETURNS:     ListObject - PropsTable.
'==============================================================================
Public Function PropsTable() As ListObject: Set PropsTable = U_Sheet.GetTable(WS, "PropsTable"): End Function

' ====================
' Subroutines
' ====================


' ====================
' Functions
' ====================


' ==============================================================================
' DESCRIPTION: Finds a key in a table and returns a value from the requested column.
' INPUTS:      Table (ListObject) - Table to search.
'              Key (String) - Key to find in the first table column.
'              ReturnColumn (Long) - One-based column index containing the result.
' RETURNS:     Variant - Value from the matching row and requested column.
'==============================================================================
Public Function GetColumnValue(Table As ListObject, Key As String, ReturnColumn As Long) As Variant
    If Table Is Nothing Then
        Error.Throw "Cannot find key '" & Key & "' because the table reference is Nothing."
        Exit Function
    End If
    If ReturnColumn < 1 Or ReturnColumn > Table.ListColumns.Count Then
        Error.Throw "Column index " & ReturnColumn & " is outside table '" & Table.Name & "'."
        Exit Function
    End If
    If Table.ListRows.Count = 0 Then
        Error.Throw "Key '" & Key & "' was not found in empty table '" & Table.Name & "'."
        Exit Function
    End If

    Dim FoundTableRow As Variant
    FoundTableRow = Application.Match(Key, Table.DataBodyRange.Columns(1), 0)
    
    If IsError(FoundTableRow) Then Error.Throw "Key '" & Key & "' was not found in Table '" & Table.Name & "'."
    
    Dim ColumnValue As Variant
    ColumnValue = Table.DataBodyRange.Cells(FoundTableRow, ReturnColumn).value
    
    GetColumnValue = ColumnValue
End Function

' ==============================================================================
' DESCRIPTION: Checks whether the current Excel user is listed as a developer.
' INPUTS:      None.
' RETURNS:     Boolean - True when the current user appears in DevTable.
'==============================================================================
Public Function isDev() As Boolean
    Dim Table As ListObject
    Set Table = Settings.DevTable
    
    If Table.ListRows.Count < 1 Then Exit Function
    
    isDev = IsNumeric(Application.Match(Application.UserName, Table.DataBodyRange.Columns(1), 0))
End Function

' ==============================================================================
' DESCRIPTION: Retrieves a property value from the Settings properties table.
' INPUTS:      Key (String) - Property key to look up.
' RETURNS:     String - Value associated with the key.
'==============================================================================
Public Function GetProp(Key As String) As String
    GetProp = GetColumnValue(PropsTable, Key, 2)
End Function




