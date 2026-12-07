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