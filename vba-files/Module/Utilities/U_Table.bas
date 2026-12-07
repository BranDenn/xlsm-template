'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Resizes, clears, and converts Excel tables.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Resizes an Excel table, using a row-add workaround for zero or one.
' INPUTS:      myTable (ListObject) - Table to resize.
'              targetRows (Long) - Requested number of data rows.
' RETURNS:     None.
'==============================================================================
Public Sub ResizeTableRows(ByVal myTable As ListObject, ByVal targetRows As Long)
    ' Guard clause to prevent object runtime crash
    If myTable Is Nothing Then Error.Throw "ResizeTableRows: Table reference object does not exist."
    
    If targetRows > 1 Then
        ' Resize starting from header down to target row count (+1 to accommodate headers)
        Dim newRange As Range
        Set newRange = myTable.HeaderRowRange.Cells(1, 1).Resize(targetRows + 1, myTable.ListColumns.Count)
    
        myTable.Resize newRange
    Else
        ' Adding a ListRow forces Excel to materialize the table body when resizing from zero fails.
        myTable.ListRows.Add
    End If
End Sub

' ==============================================================================
' DESCRIPTION: Clears a ListObject table.
' INPUTS:      Table (ListObject) - Table whose data rows to delete.
' RETURNS:     None.
'==============================================================================
Public Sub ClearTable(ByVal Table As ListObject)
    If Table.ListRows.Count > 0 Then Table.DataBodyRange.Delete
End Sub

' ==============================================================================
' DESCRIPTION: Converts a two-column ListObject (Excel Table) into a Dictionary.
' INPUTS:      Tbl (ListObject) - Table to read.
'              KeyColNameOrIndex (Variant) - Key column name or index.
'              ValueColNameOrIndex (Variant) - Value column name or index.
' RETURNS:     Dictionary - Key-value pairs read from the table.
'==============================================================================
Public Function TableToDictionary(ByVal Tbl As ListObject, _
                                    ByVal KeyColNameOrIndex As Variant, _
                                    ByVal ValueColNameOrIndex As Variant) As Dictionary
    
    Dim Dict As New Dictionary
    Dim RowCount As Long
    Dim i As Long
    Dim KeyData As Variant
    Dim ValueData As Variant
    Dim CurrentKey As Variant
    
    ' Safety check to ensure the table object exists and has data rows
    If Tbl Is Nothing Then Set TableToDictionary = Dict: Exit Function
    If Tbl.ListRows.Count = 0 Then Set TableToDictionary = Dict: Exit Function
    
    ' Extract data columns into memory arrays for rapid processing
    KeyData = Tbl.ListColumns(KeyColNameOrIndex).DataBodyRange.value
    ValueData = Tbl.ListColumns(ValueColNameOrIndex).DataBodyRange.value
    
    RowCount = UBound(KeyData, 1)
    
    ' Loop through the rows to assemble the dictionary pairs
    For i = 1 To RowCount
        CurrentKey = KeyData(i, 1)
        
        ' Ensure the key isn't empty and doesn't already exist to prevent duplicate key errors
        If Not IsEmpty(CurrentKey) And Trim(CStr(CurrentKey)) <> "" Then
            If Not Dict.Exists(CurrentKey) Then
                Dict.Add CurrentKey, ValueData(i, 1)
            End If
        End If
    Next i
    
    Set TableToDictionary = Dict
End Function