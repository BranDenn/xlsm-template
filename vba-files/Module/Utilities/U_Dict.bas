'namespace=Modules\Utilities

Option Explicit

' ==============================================================================
' DESCRIPTION: Turns a dictionary into a JSON String.
' INPUTS:      Dictionary - VBA Dictionary of data.
' RETURNS:     String - A string version of the dictionary.
' ==============================================================================
Function DictToJson(ByVal Dict As Dictionary) As String
    Dim Key As Variant, result As String, Val As String, Item As Variant
    result = "{"
    
    For Each Key In Dict.Keys
        ' Add commas between key-value pairs
        If Len(result) > 1 Then result = result & ", "
        
        Item = Dict(Key)
        
        ' Check data type and format correctly
        If TypeName(Item) = "Dictionary" Then
            Val = DictToJson(Item)
        ElseIf VarType(Item) = vbBoolean Then
            Val = IIf(Item, "true", "false")
        ElseIf IsNumeric(Item) Then
            Val = CStr(Item)
        Else
            ' Safely escape quotes and wrap string in quotes
            Val = """" & Replace(CStr(Item), """", "\""") & """"
        End If
        
        ' Build the JSON line
        result = result & """" & Key & """:" & Val
    Next Key
    
    DictToJson = result & "}"
End Function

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