'namespace=Modules\Worksheets

Option Explicit

' ####################
' Worksheet accessor function
' ####################
Public Function WS() As Worksheet: Set WS = U_Sheet.GetSheet("Settings"): End Function

' ####################
' Range accessor functions
' ####################

' ####################
' Table accessor functions
' ####################

Public Function DevTable() As ListObject: Set DevTable = U_Sheet.GetTable(WS, "DevTable"): End Function
Public Function PropsTable() As ListObject: Set PropsTable = U_Sheet.GetTable(WS, "PropsTable"): End Function

' ####################
' Subroutines
' ####################


' ####################
' Functions
' ####################


Public Function GetColumnValue(Table As ListObject, Key As String, ReturnColumn As Long) As Variant
    Dim FoundTableRow As Variant
    FoundTableRow = Application.Match(Key, Table.DataBodyRange.Columns(1), 0)
    
    If IsError(FoundTableRow) Then Error.Throw "Key '" & Key & "' was not found in Table '" & Table.Name & "'."
    
    Dim ColumnValue As Variant
    ColumnValue = Table.DataBodyRange.Cells(FoundTableRow, ReturnColumn).value
    
    GetColumnValue = ColumnValue
End Function

Public Function isDev() As Boolean
    Dim Table As ListObject
    Set Table = Settings.DevTable
    
    If Table.ListRows.Count < 1 Then Exit Function
    
    isDev = IsNumeric(Application.Match(Application.UserName, Table.DataBodyRange.Columns(1), 0))
End Function

Public Function GetProp(Key As String) As String
    GetProp = GetColumnValue(PropsTable, Key, 2)
End Function




