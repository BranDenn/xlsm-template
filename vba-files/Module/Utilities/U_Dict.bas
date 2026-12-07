'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Converts dictionaries and table data to dictionary or JSON forms.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Serializes a dictionary as a JSON object string.
' INPUTS:      Dict (Dictionary) - Dictionary containing the values to serialize.
' RETURNS:     String - JSON representation of the dictionary.
'==============================================================================
Function DictToJson(ByVal Dict As Dictionary) As String
    If Dict Is Nothing Then
        DictToJson = "null"
        Exit Function
    End If

    Dim Key As Variant, result As String, Val As String, Item As Variant
    result = "{"
    Dim ItemCount As Long
    
    For Each Key In Dict.Keys
        If ItemCount > 0 Then result = result & ","
        Item = Dict(Key)
        Val = JsonValue(Item)
        result = result & """" & JsonEscape(CStr(Key)) & """:" & Val
        ItemCount = ItemCount + 1
    Next Key
    
    DictToJson = result & "}"
End Function

' ==============================================================================
' DESCRIPTION: Converts supported Variant values to JSON values.
' INPUTS:      Value (Variant) - Scalar, array, or nested Scripting.Dictionary.
' RETURNS:     String - JSON representation of the value.
'==============================================================================
Private Function JsonValue(ByVal Value As Variant) As String
    If IsObject(Value) Then
        If TypeName(Value) = "Dictionary" Then
            JsonValue = DictToJson(Value)
            Exit Function
        End If

        Err.Raise vbObjectError + 513, "U_Dict.JsonValue", _
                  "Only Scripting.Dictionary objects can be serialized as JSON."
    End If

    If IsArray(Value) Then
        JsonValue = JsonArray(Value)
        Exit Function
    End If

    Select Case VarType(Value)
        Case vbEmpty, vbNull
            JsonValue = "null"
        Case vbString
            JsonValue = """" & JsonEscape(CStr(Value)) & """"
        Case vbBoolean
            If Value Then
                JsonValue = "true"
            Else
                JsonValue = "false"
            End If
        Case vbDate
            JsonValue = """" & Format$(CDate(Value), "yyyy-mm-dd") & "T" & _
                        Format$(CDate(Value), "hh:nn:ss") & """"
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            JsonValue = Trim$(Str$(Value))
        Case vbError
            Err.Raise vbObjectError + 514, "U_Dict.JsonValue", _
                      "VBA error values cannot be serialized as JSON."
        Case Else
            Err.Raise vbObjectError + 515, "U_Dict.JsonValue", _
                      "The supplied value type cannot be serialized as JSON."
    End Select
End Function

' ==============================================================================
' DESCRIPTION: Serializes a one- or two-dimensional Variant array as JSON.
' INPUTS:      Values (Variant) - Array to serialize.
' RETURNS:     String - JSON array representation.
'==============================================================================
Private Function JsonArray(ByVal Values As Variant) As String
    Dim FirstRow As Long
    Dim LastRow As Long
    Dim FirstColumn As Long
    Dim LastColumn As Long
    Dim RowIndex As Long
    Dim ColumnIndex As Long
    Dim IsTwoDimensional As Boolean
    Dim IsThreeDimensional As Boolean
    Dim ThirdDimensionLowerBound As Long
    Dim Result As String

    On Error Resume Next
    FirstRow = LBound(Values, 1)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        JsonArray = "[]"
        Exit Function
    End If

    FirstColumn = LBound(Values, 2)
    IsTwoDimensional = (Err.Number = 0)
    Err.Clear
    If IsTwoDimensional Then
        LastColumn = UBound(Values, 2)
        Err.Clear
        ThirdDimensionLowerBound = LBound(Values, 3)
        IsThreeDimensional = (Err.Number = 0)
        Err.Clear
    End If
    On Error GoTo 0

    If IsThreeDimensional Then
        Err.Raise vbObjectError + 516, "U_Dict.JsonArray", _
                  "Arrays with more than two dimensions cannot be serialized as JSON."
    End If

    LastRow = UBound(Values, 1)
    Result = "["

    If IsTwoDimensional Then
        For RowIndex = FirstRow To LastRow
            If RowIndex > FirstRow Then Result = Result & ","
            Result = Result & "["
            For ColumnIndex = FirstColumn To LastColumn
                If ColumnIndex > FirstColumn Then Result = Result & ","
                Result = Result & JsonValue(Values(RowIndex, ColumnIndex))
            Next ColumnIndex
            Result = Result & "]"
        Next RowIndex
    Else
        For RowIndex = FirstRow To LastRow
            If RowIndex > FirstRow Then Result = Result & ","
            Result = Result & JsonValue(Values(RowIndex))
        Next RowIndex
    End If

    JsonArray = Result & "]"
End Function

' ==============================================================================
' DESCRIPTION: Escapes a string for use as a JSON string or object key.
' INPUTS:      Value (String) - Text to escape.
' RETURNS:     String - JSON-escaped text without surrounding quotes.
'==============================================================================
Private Function JsonEscape(ByVal Value As String) As String
    Dim Character As String
    Dim CharacterCode As Long
    Dim Index As Long
    Dim Result As String

    For Index = 1 To Len(Value)
        Character = Mid$(Value, Index, 1)
        Select Case Character
            Case """"
                Result = Result & Chr$(92) & Chr$(34)
            Case Chr$(92)
                Result = Result & Chr$(92) & Chr$(92)
            Case vbBack
                Result = Result & Chr$(92) & "b"
            Case vbFormFeed
                Result = Result & Chr$(92) & "f"
            Case vbLf
                Result = Result & Chr$(92) & "n"
            Case vbCr
                Result = Result & Chr$(92) & "r"
            Case vbTab
                Result = Result & Chr$(92) & "t"
            Case Else
                CharacterCode = AscW(Character)
                If CharacterCode < 0 Then CharacterCode = CharacterCode + 65536
                If CharacterCode < 32 Then
                    Result = Result & Chr$(92) & "u" & Right$("000" & Hex$(CharacterCode), 4)
                Else
                    Result = Result & Character
                End If
        End Select
    Next Index

    JsonEscape = Result
End Function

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
        
        If Not IsEmpty(CurrentKey) And Not IsNull(CurrentKey) And Not IsError(CurrentKey) Then
            If Trim$(CStr(CurrentKey)) <> "" Then
                If Not Dict.Exists(CurrentKey) Then
                    Dict.Add CurrentKey, ValueData(i, 1)
                End If
            End If
        End If
    Next i
    
    Set TableToDictionary = Dict
End Function