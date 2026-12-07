'namespace=Modules\Utilities

Option Explicit

' ==============================================================================
' DESCRIPTION: Resizes an Excel ListObject Table to a specific data row count.
' INPUTS:      myTable (ListObject) - Target table.
'              targetRows (Long) - Desired total number of data rows.
' ==============================================================================
Public Sub ResizeTableRows(ByVal myTable As ListObject, ByVal targetRows As Long)
    ' Guard clause to prevent object runtime crash
    If myTable Is Nothing Then Error.Throw "ResizeTableRows: Table reference object does not exist."
    
    If targetRows > 1 Then
        ' Resize starting from header down to target row count (+1 to accommodate headers)
        Dim newRange As Range
        Set newRange = myTable.HeaderRowRange.Cells(1, 1).Resize(targetRows + 1, myTable.ListColumns.Count)
    
        myTable.Resize newRange
    Else
        myTable.ListRows.Add
    End If
End Sub

' ==============================================================================
' DESCRIPTION: Clears a ListObject table.
' INPUTS:      Table - The table / ListObject.
' ==============================================================================
Public Sub ClearTable(ByVal Table As ListObject)
    If Table.ListRows.Count > 0 Then Table.DataBodyRange.Delete
End Sub

' ==============================================================================
' DESCRIPTION: Converts a two-column ListObject (Excel Table) into a Dictionary.
' INPUTS:      Tbl - The ListObject table to read from.
'              KeyColNameOrIndex - The name (String) or index (Long) of the Key column.
'              ValueColNameOrIndex - The name (String) or index (Long) of the Value column.
' RETURNS:     Dictionary - A Dictionary populated with Key-Value pairs from the table.
' ==============================================================================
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